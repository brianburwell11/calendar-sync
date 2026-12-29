# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A Google Apps Script project that mirrors events from multiple Google "org" calendars into
one "main" calendar, keeping copies synced on create/update/delete. The script is
**container-bound to a Google Sheet** that serves as both the configuration UI (`Mappings`
tab) and the status surface (`State`, `Log` tabs). Code is developed locally and pushed to
the cloud project with `clasp`.

## Commands

```bash
npm install            # installs @google/clasp (dev dependency)
npx clasp login        # one-time auth
npx clasp push         # upload src/ + test/ + appsscript.json to the cloud project
npx clasp pull         # pull changes made in the web editor back into the repo
npx clasp open         # open the Apps Script editor
npx clasp logs         # tail execution logs
```

`.clasp.json` (git-ignored) binds the repo to a script id; see `.clasp.json.example` and
the README for first-time project creation (`clasp create --type sheets --parentId <SHEET_ID>`).

### Tests

```bash
npm test               # node --test over test/local/**/*.test.js (offline, no auth)
```

Layer 1 is a local Node suite (`test/local/`) that loads the **real, unmodified**
`src/*.js` into a `vm` context with in-memory fakes for `Calendar`, `SpreadsheetApp`,
`PropertiesService`, and `ScriptApp` — see `test/local/harness/{load,fakes}.js`. This is
possible only because Apps Script files share one global scope and use no import/require, so
the engine's real logic (sync-token deltas, upsert-by-stamp, deletes, echo guard, filters)
is exercised without Google's runtime. **No production code is modified for tests.** The
Calendar fake models incremental sync tokens (a per-calendar version cursor),
cancelled tombstones, `privateExtendedProperty` filtering, pagination, and one-shot 410
expiry. When adding behavior, add a case here.

`test/manual.js` is separate — it's pushed to Apps Script (`.claspignore` keeps
`test/local/` out) and holds editor-run helpers: `dryRunMapping("<id>")`,
`inspectMapping("<id>")`, `listMyCalendars()`. A future Layer 2 would add an in-GAS smoke
test against a throwaway calendar for real-API confidence.

## Runtime model (important, non-obvious)

- **No modules.** Apps Script concatenates every `.js` file into one global scope. There is
  no `import`/`require`; all functions and `var` constants are globally visible. Push order
  is set in `.clasp.json` / `.clasp.json.example` but load order does not matter for
  function definitions.
- **V8 runtime**, but the code is written in conservative ES5-ish style (`var`, `function`)
  to match Apps Script idioms.
- **Trailing-underscore functions** (`pageThrough_`, `findCopy_`, …) are the convention for
  "private" helpers not meant to be invoked as entry points.
- The **Advanced Calendar Service** (`Calendar.Events.*`, API v3) is used instead of the
  built-in `CalendarApp`, because only it exposes sync tokens, `status: "cancelled"` for
  deletes, and `privateExtendedProperty` filtering. It is enabled via `appsscript.json`.

## Architecture (the big picture)

Data flows Sheet → engine → destination calendar, once per trigger tick (default every 5
min) or when **Run now** is clicked:

1. **`Config.js`** reads the `Mappings` tab into mapping objects and defines the shared
   constants: `CS_PROP` (the private-property keys), `SHEET` tab names, `DIRECTION`,
   `COPY_MODE`, `SYNC_WINDOW`, `TRIGGER_EVERY_MINUTES`. It also has `refreshCalendarIds()`,
   which rebuilds the `CalendarIds` lookup tab (name → id) from
   `Calendar.CalendarList.list`. On `Mappings`, `Source`/`Destination` are name pickers and
   `sourceCalId`/`destCalId` are `VLOOKUP` formulas resolving them against `CalendarIds`;
   `getMappings()` is header-keyed and reads the resolved ids, so it is indifferent to
   whether ids were typed or looked up — and to column order. `EVENT_COLORS` /
   `colorIdFor_()` resolve the optional `color` column (a name like `Tomato` or a numeric
   `colorId` `1`–`11`) to a Calendar `colorId`; blank/unknown leaves it unset (default color).
2. **`Sync.js`** is the engine. `syncAll()` iterates enabled mappings (isolating per-mapping
   errors). `syncMapping()` lists source changes incrementally and applies them. It skips
   any mapping whose Source and Destination resolve to the **same calendar** (a
   misconfiguration: copy modes would duplicate onto the same calendar and invite mode
   would run a calendar against itself, e.g. `primary -> primary`).
3. **`State.js`** persists, per mapping, the Calendar API **sync token** plus last-run
   metadata in `ScriptProperties`, mirrored to the `State` tab.
4. **`EventCopy.js`** builds the destination event payload and holds the source-event
   predicates: `qualifies()` (combines the `filter`, `busyOnly`, `excludeCreators`,
   `acceptedOnly`, and `syncUntil` mapping options), `isBusy_`, `creatorExcluded_`, `passesAcceptedGate_`
   (skips invitations the source calendar's `self` attendee hasn't `accepted`), and the
   `isOwnMirror` echo guard. An
   event that fails `qualifies()` is treated like a deletion (`applyDelete_`), so editing an
   event out of the qualifying set removes its existing copy on the next run.
   - **`syncUntil`** (inclusive `yyyy-MM-dd`, compared to the event's local start date) also
     has to bound recurring series, whose master starts before the limit: copy modes end the
     copied RRULE there (`limitRecurrence_`), and invite modes check each expanded instance.
     Direct invite only withdraws guests from later events carrying its own `INVITED_BY`
     stamp. `State.js` stores the value the token was made under; a mismatch forces a full
     sync. An unparseable value skips the mapping instead of syncing without a limit.
   - **`copyMode: "invite"`** is the exception to "build a copy": instead of writing a
     destination event, `Sync.js`'s `inviteUpsert_`/`inviteRemove_` **patch the source
     event** to add (or remove) the destination calendar as an attendee, so the event
     surfaces on the destination without a mirror. It reuses `qualifies()` and the
     attendee list itself is the state — no `findCopy_`. When it adds the guest it also
     stamps the source event with `CS_PROP.INVITED_BY = <mapping id>` (a private prop that
     does *not* trip `isOwnMirror`, which keys on `csSourceEventId`). `"primary"` is
     resolved to the account email (`inviteeEmail_` → `Calendar.Calendars.get`). It needs
     write access to the source calendar and still passes `sendUpdates: "none"`.
     - **Recurring events** are invited per-instance, not per-master: adding the guest to a
       recurring master only surfaces one occurrence on the invitee's calendar, so
       `inviteTargets_` expands a master (`src.recurrence` present) into its instances over
       `SYNC_WINDOW` via `Calendar.Events.instances` and `inviteUpsert_`/`inviteRemove_`
       invite/clean up each one individually (`inviteUpsertOne_`/`inviteRemoveOne_`). A
       non-recurring event — and a materialized exception, which arrives in the delta as a
       standalone event with no `recurrence` — falls through the single-event path, so
       re-processing is idempotent.
     - **`inviteVia` (proxy invite)** is the variant for sources you **can't write to**.
       Invite mode normally patches the source event, which needs write access. When the
       optional `inviteViaCalId` is set (a calendar you own), `Sync.js` instead
       (`proxyInviteUpsert_`/`proxyInviteRemove_`) **mirrors the source onto `inviteVia`**
       (a stamped copy, via `buildCopyResource` + `findCopy_`, like a normal copy) and adds
       the destination as a `needsAction` attendee on that copy, so it lands on the
       destination as a **pending invitation to accept/decline**. One mapping owns the copy,
       so nothing competes over its attendee list: updates `patch` content only (never
       attendees), so the destination's RSVP survives. Recurring masters are still expanded
       per-instance; each instance copy is stamped `CS_PROP.MASTER = <masterId>` so a
       master cancel/disqualify cleans up every instance copy with one
       `privateExtendedProperty` query (`removeProxyCopiesByMaster_`). A shortened or split
       series drops occurrences without reporting them, so every run also compares all of the
       mapping's copies in `SYNC_WINDOW` with the live source occurrences and removes the
       rest (`removeOrphanProxyCopies_`). `syncMapping` skips
       the mapping if `inviteVia` equals the destination (you'd invite the destination to
       its own event) or the source. **Caveat:** whether the invitation lands as
       *needsAction* or is auto-accepted depends on Google's runtime when organizer
       (inviteVia) and invitee (destination) are the **same account** — verify against a
       real calendar.
   - **Invite coloring** (`applyInviteColor_`, and `healProxyInviteColors_` for `inviteVia`):
     if a `color` is set and `canEditCalendar_`
     allows, it patches `colorId` on the destination's *own* copy of the event (per-calendar,
     so organizer/other guests are unaffected). In the direct path it is scoped to events
     carrying this mapping's `INVITED_BY` stamp (never events the destination merely already
     attended); the `inviteVia` path colors by the proxy copy's id (the invitation shares
     it), which is implicitly scoped since we only pass ids we created copies for. The
     destination copy may not have propagated on the first invite. The direct path
     self-heals because its source patch puts the event back in the next delta; the
     `inviteVia` path doesn't touch the source, so `healProxyInviteColors_` runs at the end
     of **every** sync over all of the mapping's copies in `SYNC_WINDOW` (two list calls,
     then a patch only where the destination's `colorId` differs).
5. **`Log.js`** appends run rows to the `Log` tab.
6. **`Menu.js`** (`onOpen`) is the in-Sheet control surface; **`Triggers.js`** installs/
   removes the time-driven trigger.

### The three mechanisms that make sync correct

- **Incremental sync via tokens.** `listSourceChanges_` calls `Calendar.Events.list` with
  the stored `syncToken` to get only what changed; the new `nextSyncToken` is saved only on
  the final page (`pageThrough_`). No token (first run) or a `410`/expired token triggers a
  bounded **full sync** over `SYNC_WINDOW` and re-saves a fresh token. When a sync token is
  present the API forbids other filters, so `baseListOpts_` sends *only* the token.
- **Linking copies to sources via private properties.** Every copy is stamped with
  `csSourceEventId` + `csMapping` + `csSource` in `extendedProperties.private`. To update or
  delete, `findCopy_` queries the destination by `privateExtendedProperty`. This is why
  there is **no separate ID-map store** and why a full re-sync never duplicates: existing
  copies are re-discovered by these stamps.
- **Echo guard.** `isOwnMirror` skips any source event that itself carries our stamp, so the
  engine never mirrors a mirror. This is what will keep Phase 2 (write-back to org
  calendars) from feeding on its own output.

### Conventions that protect users

- Mirrored events **never copy attendees** and always pass `sendUpdates: "none"`, so syncing
  cannot email org members. `copyMode: "busy"` copies only an opaque "Busy" block.
  `copyMode: "invite"` adds exactly one attendee — the destination calendar — to the source
  event, but likewise with `sendUpdates: "none"`, so the org's other guests are never emailed.
- `dryRun` paths must never write events **and never persist a sync token** — preserve this
  when editing `syncMapping`/`pageThrough_`, or previews would silently consume changes.

## Not built yet (designed for)

Phase 2: `direction: "dest_to_source"` to conditionally write unavailability blocks back
onto an org's availability calendar. `syncMapping` currently skips any direction other than
`source_to_dest`. Reuse the existing private-property stamping and echo guard when adding it.
