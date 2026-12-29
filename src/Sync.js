/**
 * Sync.js — the engine. Mirrors source-calendar changes into the destination
 * calendar using Calendar API incremental sync tokens.
 *
 * Entry points:
 *   syncAll()              — run every enabled mapping (used by the trigger & menu)
 *   syncMapping(m, dryRun) — run one mapping; dryRun=true previews without writing
 */

/** Run all enabled mappings, isolating errors so one bad mapping can't halt the rest. */
function syncAll() {
  var mappings = getMappings();
  if (!mappings.length) {
    logWarn('', 'No mappings found. Add rows to the "' + SHEET.MAPPINGS + '" tab.');
    return;
  }
  mappings.forEach(function (m) {
    if (!m.enabled) return;
    try {
      var result = syncMapping(m, false);
      recordRun(m.id, result);
      logInfo(m.id, 'Synced: +' + result.created + ' ~' + result.updated +
        ' -' + result.deleted + (result.errors ? ' (errors: ' + result.errors + ')' : ''));
    } catch (e) {
      logError(m.id, String(e && e.stack ? e.stack : e));
      recordRun(m.id, { created: 0, updated: 0, deleted: 0, errors: 1, note: String(e) });
    }
  });
}

/**
 * Sync a single mapping.
 * @param {Object} mapping
 * @param {boolean} dryRun  if true, computes counts but writes nothing and does
 *                          not persist a sync token.
 * @return {{created:number, updated:number, deleted:number, errors:number, note:string}}
 */
function syncMapping(mapping, dryRun) {
  var result = { created: 0, updated: 0, deleted: 0, errors: 0, note: '' };

  if (mapping.direction !== DIRECTION.SOURCE_TO_DEST) {
    result.note = 'Skipped: direction "' + mapping.direction + '" not yet implemented';
    return result;
  }

  // Source == Destination is always a misconfiguration: copy modes would
  // duplicate events onto the same calendar, and invite mode would process the
  // calendar's entire event set against itself (e.g. primary -> primary). Skip.
  if (mapping.sourceCalId && mapping.sourceCalId === mapping.destCalId) {
    result.note = 'Skipped: source and destination are the same calendar (' + mapping.sourceCalId + ')';
    return result;
  }

  if (mapping.syncUntil && !isIsoDate_(mapping.syncUntil)) {
    result.note = 'Skipped: syncUntil "' + mapping.syncUntil + '" is not a valid date (try M/D/YYYY or YYYY-MM-DD)';
    return result;
  }

  // Invite mode can color the destination's copy of events it invites, but only
  // when a color is set and we can edit the destination. Resolve both once per
  // run (a single CalendarList.get) rather than per event.
  if (mapping.copyMode === COPY_MODE.INVITE) {
    mapping._inviteColorId = colorIdFor_(mapping.color);
    mapping._destWritable = mapping._inviteColorId ? canEditCalendar_(mapping.destCalId) : false;

    // "Invite via" proxy: when the source can't be written to, the invitation is
    // originated from a calendar you own (inviteVia). That calendar must differ
    // from both the destination (else you'd invite the destination to its own
    // event) and the source (writing the source is the case proxying avoids).
    if (mapping.inviteViaCalId) {
      if (mapping.inviteViaCalId === mapping.destCalId) {
        result.note = 'Skipped: inviteVia equals the destination (would invite the destination to its own event)';
        return result;
      }
      if (mapping.inviteViaCalId === mapping.sourceCalId) {
        result.note = 'Skipped: inviteVia equals the source calendar';
        return result;
      }
    }
  }

  mapping._removedCopies = {}; // proxy copy ids already removed (or counted) this run
  var events = listSourceChanges_(mapping, dryRun, result);

  events.forEach(function (src) {
    try {
      if (isOwnMirror(src)) return; // echo guard: never mirror a mirror

      // Deleted at the source, OR no longer qualifies for this mapping (its
      // title/busy status/creator changed): ensure no stale copy remains.
      if (src.status === 'cancelled' || !qualifies(src, mapping)) {
        applyDelete_(mapping, src, dryRun, result);
        return;
      }

      applyUpsert_(mapping, src, dryRun, result);
    } catch (e) {
      result.errors++;
      logError(mapping.id, 'event ' + src.id + ': ' + (e && e.message ? e.message : e));
    }
  });

  // Proxy invites: drop copies whose source occurrence no longer exists. Must
  // precede coloring, and is skipped if the source or copies can't be listed.
  if (mapping.copyMode === COPY_MODE.INVITE && mapping.inviteViaCalId) {
    try {
      removeOrphanProxyCopies_(mapping, dryRun, result);
    } catch (e) {
      result.errors++;
      logError(mapping.id, 'orphan cleanup: ' + (e && e.message ? e.message : e));
    }
  }

  // Proxy invites: color every invitation on the Destination, not just those in
  // this run's delta. The invitation often hasn't propagated when its copy is
  // first created, and the source event won't reappear in a later delta unless
  // the source itself changes, so per-event coloring alone never self-heals.
  if (mapping.copyMode === COPY_MODE.INVITE && mapping.inviteViaCalId) {
    try {
      healProxyInviteColors_(mapping, dryRun, result);
    } catch (e) {
      result.errors++;
      logError(mapping.id, 'invite coloring: ' + (e && e.message ? e.message : e));
    }
  }

  return result;
}

/**
 * List the source events to process. Uses the stored sync token for an
 * incremental delta; on first run (no token) or an expired token (410), does a
 * bounded full sync. Persists the new nextSyncToken unless dryRun. A changed
 * syncUntil also forces a full sync, since the delta omits unchanged events that
 * now need removing (date moved earlier) or adding (moved later or cleared).
 * @return {Array<Object>}
 */
function listSourceChanges_(mapping, dryRun, result) {
  var token = getSyncToken(mapping.id);
  if (token && getSyncedUntil(mapping.id) !== (mapping.syncUntil || '')) {
    token = null;
    result.note = 'syncUntil changed -> full resync';
  }
  try {
    return pageThrough_(mapping, token, dryRun);
  } catch (e) {
    if (isExpiredTokenError_(e)) {
      logWarn(mapping.id, 'Sync token expired; performing full re-sync.');
      if (!dryRun) resetSyncToken(mapping.id);
      result.note = 'token expired -> full resync';
      return pageThrough_(mapping, null, dryRun);
    }
    throw e;
  }
}

/**
 * Page through Calendar.Events.list, accumulating events and (on the final
 * page) persisting nextSyncToken.
 * @return {Array<Object>}
 */
function pageThrough_(mapping, token, dryRun) {
  var collected = [];
  var pageToken = null;

  do {
    var opts = baseListOpts_(token);
    if (pageToken) opts.pageToken = pageToken;

    var resp = Calendar.Events.list(mapping.sourceCalId, opts);
    if (resp.items) collected = collected.concat(resp.items);

    pageToken = resp.nextPageToken || null;

    if (!pageToken && resp.nextSyncToken && !dryRun) {
      setSyncToken(mapping.id, resp.nextSyncToken);
      setSyncedUntil(mapping.id, mapping.syncUntil);
    }
  } while (pageToken);

  return collected;
}

/**
 * List options. With a sync token the API forbids most other filters, so only
 * the token (and pageToken) may be sent. Without one, do a bounded full sync.
 * singleEvents is false so recurring masters flow through with their rules.
 */
function baseListOpts_(token) {
  if (token) {
    return { syncToken: token, maxResults: 250 };
  }
  var w = syncWindow_();
  return {
    timeMin: w.timeMin,
    timeMax: w.timeMax,
    singleEvents: false,
    showDeleted: false,
    maxResults: 250,
  };
}

/** The bounded sync window as ISO strings, shared by full sync and instance expansion. */
function syncWindow_() {
  var now = new Date();
  return {
    timeMin: new Date(now.getTime() - SYNC_WINDOW.PAST_DAYS * 86400000).toISOString(),
    timeMax: new Date(now.getTime() + SYNC_WINDOW.FUTURE_DAYS * 86400000).toISOString(),
  };
}

/** Create or update the destination copy for a source event. */
function applyUpsert_(mapping, src, dryRun, result) {
  if (mapping.copyMode === COPY_MODE.INVITE) {
    if (mapping.inviteViaCalId) proxyInviteUpsert_(mapping, src, dryRun, result);
    else inviteUpsert_(mapping, src, dryRun, result);
    return;
  }

  var existing = findCopy_(mapping.destCalId, src.id, mapping.id);
  var resource = buildCopyResource(src, mapping);
  if (resource.recurrence) resource.recurrence = limitRecurrence_(mapping, src);

  if (existing) {
    if (!dryRun) {
      Calendar.Events.update(resource, mapping.destCalId, existing.id, { sendUpdates: 'none' });
    }
    result.updated++;
  } else {
    if (!dryRun) {
      Calendar.Events.insert(resource, mapping.destCalId, { sendUpdates: 'none' });
    }
    result.created++;
  }
}

/**
 * A recurring source's rules, ended at mapping.syncUntil so the copied series
 * stops there. Rules that already end sooner are kept. RRULE can't hold both
 * COUNT and UNTIL, so COUNT is replaced only when the series really runs past
 * the limit. (RDATE lines pass through untouched.)
 * @return {Array<string>}
 */
function limitRecurrence_(mapping, src) {
  if (!mapping.syncUntil) return src.recurrence;

  // End of the last day, in the series' own timezone. All-day series need a
  // date-only UNTIL; timed series need a UTC timestamp.
  var end = Utilities.parseDate(mapping.syncUntil + ' 23:59:59',
    src.start.timeZone || 'UTC', 'yyyy-MM-dd HH:mm:ss');
  var until = src.start.date
    ? mapping.syncUntil.replace(/-/g, '')
    : end.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');

  return src.recurrence.map(function (line) {
    if (!/^RRULE:/i.test(line)) return line;
    var current = /;?UNTIL=([^;]+)/i.exec(line);
    if (current && current[1] <= until) return line;
    if (/COUNT=/i.test(line) && !runsPastSyncUntil_(mapping, src, end)) return line;
    var parts = line.slice('RRULE:'.length).split(';').filter(function (p) {
      return p && !/^(UNTIL|COUNT)=/i.test(p);
    });
    return 'RRULE:' + parts.concat(['UNTIL=' + until]).join(';');
  });
}

/** @return {boolean} whether a recurring source has any occurrence after syncUntil. */
function runsPastSyncUntil_(mapping, src, end) {
  var resp = Calendar.Events.instances(mapping.sourceCalId, src.id, {
    timeMin: end.toISOString(), showDeleted: true, maxResults: 250,
  });
  return (resp.items || []).some(function (ev) {
    return startsAfterSyncUntil_(ev.originalStartTime || ev.start, mapping);
  });
}

/** Delete the destination copy for a cancelled source event, if present. */
function applyDelete_(mapping, src, dryRun, result) {
  if (mapping.copyMode === COPY_MODE.INVITE) {
    if (mapping.inviteViaCalId) proxyInviteRemove_(mapping, src, dryRun, result);
    else inviteRemove_(mapping, src, dryRun, result);
    return;
  }

  var existing = findCopy_(mapping.destCalId, src.id, mapping.id);
  if (!existing) return;
  if (!dryRun) {
    Calendar.Events.remove(mapping.destCalId, existing.id, { sendUpdates: 'none' });
  }
  result.deleted++;
}

/**
 * Invite mode: ensure the destination calendar is an attendee on the SOURCE
 * event(s). A non-recurring event is invited directly; a recurring master is
 * expanded into its individual instances and each one is invited separately, so
 * the destination gets the whole series rather than only the first occurrence.
 * (Adding the guest to a recurring master surfaces just one event on the
 * invitee's calendar; per-instance invites are what make every occurrence show.)
 */
function inviteUpsert_(mapping, src, dryRun, result) {
  forEachInviteTarget_(mapping, src, result, function (ev) {
    if (startsAfterSyncUntil_(ev.start, mapping)) inviteRemoveOne_(mapping, ev, dryRun, result);
    else inviteUpsertOne_(mapping, ev, dryRun, result);
  });
}

/**
 * Add the destination calendar as an attendee on a single concrete event (an
 * instance or a non-recurring event). When we add the guest we also stamp the
 * event with this mapping's id (CS_PROP.INVITED_BY) so coloring can be scoped to
 * only the events this mapping invited. Always passes sendUpdates:'none', so
 * adding the attendee never emails the org's other guests.
 */
function inviteUpsertOne_(mapping, src, dryRun, result) {
  var email = inviteeEmail_(mapping.destCalId);
  var attendees = src.attendees || [];
  var added = false;

  if (!hasAttendee_(attendees, email)) {
    var priv = withInviteStamp_(src, mapping.id);
    if (!dryRun) {
      Calendar.Events.patch(
        { attendees: attendees.concat([{ email: email }]), extendedProperties: { private: priv } },
        mapping.sourceCalId, src.id, { sendUpdates: 'none' });
    }
    // Reflect the stamp locally so applyInviteColor_ recognizes the event this run.
    src.extendedProperties = src.extendedProperties || {};
    src.extendedProperties.private = priv;
    added = true;
  }

  var colored = applyInviteColor_(mapping, src, dryRun);

  if (added) result.created++;
  else if (colored) result.updated++; // color-only change on a later run
}

/** Merge this mapping's INVITED_BY stamp into a copy of the source event's private props. */
function withInviteStamp_(src, mappingId) {
  var priv = (src.extendedProperties && src.extendedProperties.private) || {};
  var merged = {};
  Object.keys(priv).forEach(function (k) { merged[k] = priv[k]; });
  merged[CS_PROP.INVITED_BY] = mappingId;
  return merged;
}

/**
 * Color the destination calendar's own copy of an event THIS mapping invited.
 * colorId is per-calendar, so patching it on the destination (sendUpdates:'none')
 * colors only the destination's view — organizer and other guests are untouched.
 * Scoped two ways: only runs when a color is set AND we can edit the destination
 * (precomputed), and only for events carrying this mapping's INVITED_BY stamp, so
 * it never recolors events the destination merely already attended. The dest copy
 * may not have propagated on the first invite; coloring self-heals on the next
 * sync (the attendee/stamp patch makes the event reappear in the delta).
 * @return {boolean} whether the color was (or, in dryRun, would be) changed.
 */
function applyInviteColor_(mapping, src, dryRun) {
  var desired = mapping._inviteColorId;
  if (!desired || !mapping._destWritable) return false;
  var priv = (src.extendedProperties && src.extendedProperties.private) || {};
  if (priv[CS_PROP.INVITED_BY] !== mapping.id) return false; // only events this mapping invited
  var copy = getEvent_(mapping.destCalId, src.id);
  if (!copy || copy.colorId === desired) return false;
  if (!dryRun) {
    Calendar.Events.patch({ colorId: desired }, mapping.destCalId, src.id, { sendUpdates: 'none' });
  }
  return true;
}

/**
 * @return {boolean} whether the account can edit the calendar (accessRole owner
 * or writer). False on any error (calendar not visible/listable).
 */
function canEditCalendar_(calId) {
  try {
    var role = Calendar.CalendarList.get(calId).accessRole;
    return role === 'owner' || role === 'writer';
  } catch (e) {
    return false;
  }
}

/**
 * Read an event, returning null instead of throwing when it isn't found or
 * accessible (e.g. an invited copy that hasn't propagated to the destination yet).
 * @return {Object|null}
 */
function getEvent_(calId, eventId) {
  try {
    return Calendar.Events.get(calId, eventId);
  } catch (e) {
    return null;
  }
}

/**
 * Invite-mode counterpart to the copy delete: drop the destination calendar
 * from the source event's attendees when the event no longer qualifies. A
 * cancelled source event needs no cleanup — it (and its attendee list) is gone.
 * A recurring master is expanded so the guest is removed from every instance.
 */
function inviteRemove_(mapping, src, dryRun, result) {
  if (src.status === 'cancelled') return;
  forEachInviteTarget_(mapping, src, result, function (ev) {
    inviteRemoveOne_(mapping, ev, dryRun, result);
  });
}

/** Remove the destination calendar from a single concrete event's attendees. */
function inviteRemoveOne_(mapping, src, dryRun, result) {
  if (src.status === 'cancelled') return;
  // Past syncUntil, only withdraw invitations this mapping added: the
  // destination may be a genuine guest of later events.
  if (startsAfterSyncUntil_(src.start, mapping)) {
    var priv = (src.extendedProperties && src.extendedProperties.private) || {};
    if (priv[CS_PROP.INVITED_BY] !== mapping.id) return;
  }
  var email = inviteeEmail_(mapping.destCalId);
  var attendees = src.attendees || [];
  if (!hasAttendee_(attendees, email)) return;
  if (!dryRun) {
    var remaining = attendees.filter(function (a) { return !sameEmail_(a.email, email); });
    Calendar.Events.patch({ attendees: remaining },
      mapping.sourceCalId, src.id, { sendUpdates: 'none' });
  }
  result.deleted++;
}

/**
 * Invite mode, proxy variant (mapping.inviteViaCalId set). Used when you can't
 * write to the Source: instead of patching the source event, mirror it onto a
 * calendar you DO own (inviteVia) and add the Destination as a guest on that
 * copy, so the event lands on the Destination as a pending invitation to
 * accept/decline. A single mapping owns the copy, so nothing competes over its
 * attendee list and the Destination's RSVP survives across syncs.
 *
 * Recurring masters are expanded per-instance (same reason as direct invite:
 * inviting a recurring master surfaces only one occurrence for the guest).
 */
function proxyInviteUpsert_(mapping, src, dryRun, result) {
  forEachInviteTarget_(mapping, src, result, function (ev) {
    // Copies past syncUntil are removed by removeOrphanProxyCopies_.
    if (!startsAfterSyncUntil_(ev.start, mapping)) proxyInviteUpsertOne_(mapping, ev, dryRun, result);
  });
}

/**
 * Create or refresh the inviteVia copy of one concrete event and ensure the
 * Destination is invited to it. On create, the Destination is added as a
 * needsAction guest (a pending invitation). On update, only the content fields
 * are patched — never attendees — so the Destination's accept/decline is
 * preserved. Always sendUpdates:'none', so no one is emailed.
 */
function proxyInviteUpsertOne_(mapping, ev, dryRun, result) {
  var via = mapping.inviteViaCalId;
  var existing = findCopy_(via, ev.id, mapping.id);
  var resource = buildCopyResource(ev, mapping);
  // Stamp instances with their master id so a master delete/disqualify can find
  // and clean up every instance copy by one query.
  if (ev.recurringEventId) resource.extendedProperties.private[CS_PROP.MASTER] = ev.recurringEventId;

  var copyId = existing ? existing.id : null;
  if (existing) {
    if (!dryRun) {
      resource.start = timeForPatch_(resource.start);
      resource.end = timeForPatch_(resource.end);
      // Patch content only; omitting attendees leaves the Destination's RSVP intact.
      Calendar.Events.patch(resource, via, existing.id, { sendUpdates: 'none' });
    }
    result.updated++;
  } else {
    resource.attendees = [{ email: inviteeEmail_(mapping.destCalId), responseStatus: 'needsAction' }];
    if (!dryRun) {
      copyId = Calendar.Events.insert(resource, via, { sendUpdates: 'none' }).id;
    }
    result.created++;
  }

}

/**
 * An event time safe to PATCH. Patch merges nested fields, so switching between
 * all-day and timed must null out the other kind, or the API sees both `date`
 * and `dateTime` and rejects the event ("Invalid start time").
 */
function timeForPatch_(time) {
  return {
    date: time.date || null,
    dateTime: time.dateTime || null,
    timeZone: time.timeZone || null,
  };
}

/**
 * Remove this mapping's inviteVia copies that no longer correspond to a live,
 * qualifying source occurrence. The delta can't reveal these: when a series is
 * shortened or split, the dropped occurrences simply stop existing, and
 * expanding the master returns only the ones that remain. Matches on the
 * occurrence id, not the master id, because splitting a series moves surviving
 * occurrences to a new master.
 */
function removeOrphanProxyCopies_(mapping, dryRun, result) {
  var w = syncWindow_();
  var copies = listAll_(mapping.inviteViaCalId, {
    privateExtendedProperty: CS_PROP.MAPPING + '=' + mapping.id,
    timeMin: w.timeMin, timeMax: w.timeMax, showDeleted: false,
  });
  if (!copies.length) return;

  var wanted = {};
  listAll_(mapping.sourceCalId, {
    timeMin: w.timeMin, timeMax: w.timeMax, singleEvents: true, showDeleted: false,
  }).forEach(function (src) {
    if (src.status !== 'cancelled' && !isOwnMirror(src) && qualifies(src, mapping)) wanted[src.id] = true;
  });

  copies.forEach(function (copy) {
    if (wanted[copy.extendedProperties.private[CS_PROP.SOURCE_EVENT]]) return;
    try {
      removeProxyEvent_(mapping, copy.id, dryRun, result);
    } catch (e) {
      result.errors++;
      logError(mapping.id, 'orphan copy ' + copy.id + ': ' + (e && e.message ? e.message : e));
    }
  });
}

/** Delete one inviteVia copy, counting it once per run (a dry run leaves it listed). */
function removeProxyEvent_(mapping, copyId, dryRun, result) {
  if (mapping._removedCopies[copyId]) return;
  if (!dryRun) Calendar.Events.remove(mapping.inviteViaCalId, copyId, { sendUpdates: 'none' });
  mapping._removedCopies[copyId] = true;
  result.deleted++;
}

/**
 * Color the Destination's copy of every proxy invitation this mapping owns.
 * The invitation shares the inviteVia copy's event id, so we list this mapping's
 * copies (by the csMapping stamp) and the Destination's events over the sync
 * window, then patch colorId where the Destination's copy differs. colorId is
 * per-calendar, so only the Destination's view is affected; scoped to ids we
 * created copies for. Runs every sync, so an invitation that hadn't propagated
 * yet (or a changed mapping color) is picked up on the next run. Two list
 * queries per run, plus one patch per event that actually needs recoloring.
 */
function healProxyInviteColors_(mapping, dryRun, result) {
  var desired = mapping._inviteColorId;
  if (!desired || !mapping._destWritable) return;

  var w = syncWindow_();
  var ours = {};
  listAll_(mapping.inviteViaCalId, {
    privateExtendedProperty: CS_PROP.MAPPING + '=' + mapping.id,
    timeMin: w.timeMin, timeMax: w.timeMax, showDeleted: false,
  }).forEach(function (c) { ours[c.id] = true; });
  if (!Object.keys(ours).length) return;

  listAll_(mapping.destCalId, {
    timeMin: w.timeMin, timeMax: w.timeMax, showDeleted: false,
  }).forEach(function (ev) {
    if (!ours[ev.id] || ev.status === 'cancelled' || ev.colorId === desired) return;
    if (!dryRun) {
      Calendar.Events.patch({ colorId: desired }, mapping.destCalId, ev.id, { sendUpdates: 'none' });
    }
    result.updated++;
  });
}

/** Events.list paged to completion (no sync token). @return {Array<Object>} */
function listAll_(calId, opts) {
  var collected = [];
  var pageToken = null;
  do {
    var o = { maxResults: 250 };
    Object.keys(opts).forEach(function (k) { o[k] = opts[k]; });
    if (pageToken) o.pageToken = pageToken;
    var resp = Calendar.Events.list(calId, o);
    if (resp.items) collected = collected.concat(resp.items);
    pageToken = resp.nextPageToken || null;
  } while (pageToken);
  return collected;
}

/**
 * Proxy counterpart to the copy delete: remove the inviteVia copy when the
 * source event is cancelled or no longer qualifies, which drops the invitation
 * from the Destination. Removes the copy stamped with this exact source id; if
 * none exists, the id is treated as a recurring master and every instance copy
 * stamped with it (CS_PROP.MASTER) is removed.
 */
function proxyInviteRemove_(mapping, src, dryRun, result) {
  if (removeProxyCopy_(mapping, src.id, dryRun, result)) return;
  removeProxyCopiesByMaster_(mapping, src.id, dryRun, result);
}

/** Remove one inviteVia copy by its source event id. @return {boolean} found. */
function removeProxyCopy_(mapping, sourceEventId, dryRun, result) {
  var existing = findCopy_(mapping.inviteViaCalId, sourceEventId, mapping.id);
  if (!existing) return false;
  removeProxyEvent_(mapping, existing.id, dryRun, result);
  return true;
}

/** Remove every inviteVia copy stamped as an instance of the given master id. */
function removeProxyCopiesByMaster_(mapping, masterId, dryRun, result) {
  var resp = Calendar.Events.list(mapping.inviteViaCalId, {
    privateExtendedProperty: [
      CS_PROP.MASTER + '=' + masterId,
      CS_PROP.MAPPING + '=' + mapping.id,
    ],
    showDeleted: false,
    maxResults: 250,
  });
  (resp.items || []).forEach(function (copy) {
    removeProxyEvent_(mapping, copy.id, dryRun, result);
  });
}

/**
 * The concrete event(s) an invite/remove should act on. A non-recurring event
 * is returned as-is; a recurring master is expanded into its instances within
 * the sync window so each occurrence is invited (or cleaned up) individually.
 * Already-materialized exceptions arrive in the delta as standalone events with
 * no `recurrence`, so they fall through to the single-event path — idempotent.
 * @return {Array<Object>}
 */
function inviteTargets_(mapping, src) {
  if (!src.recurrence || !src.recurrence.length) return [src];
  return expandInstances_(mapping.sourceCalId, src.id);
}

/**
 * Run fn on each invite target, isolating errors so one bad occurrence can't
 * abandon the rest of its series.
 */
function forEachInviteTarget_(mapping, src, result, fn) {
  inviteTargets_(mapping, src).forEach(function (ev) {
    try {
      fn(ev);
    } catch (e) {
      result.errors++;
      logError(mapping.id, 'event ' + ev.id + ': ' + (e && e.message ? e.message : e));
    }
  });
}

/**
 * Expand a recurring master into its instances over the sync window, paging
 * through results. Returns live (non-cancelled) instances.
 * @return {Array<Object>}
 */
function expandInstances_(calId, masterId) {
  var w = syncWindow_();
  var collected = [];
  var pageToken = null;
  do {
    var opts = { timeMin: w.timeMin, timeMax: w.timeMax, showDeleted: false, maxResults: 250 };
    if (pageToken) opts.pageToken = pageToken;
    var resp = Calendar.Events.instances(calId, masterId, opts);
    if (resp.items) {
      collected = collected.concat(resp.items.filter(function (ev) { return ev.status !== 'cancelled'; }));
    }
    pageToken = resp.nextPageToken || null;
  } while (pageToken);
  return collected;
}

/**
 * Resolve a destination calendar id to the email used as an attendee. The
 * "primary" alias is not a real address, so it's resolved to the account's
 * actual primary-calendar id (its email) via the Calendar API.
 * @return {string}
 */
function inviteeEmail_(destCalId) {
  if (String(destCalId).toLowerCase() === 'primary') {
    return Calendar.Calendars.get('primary').id;
  }
  return destCalId;
}

/** @return {boolean} whether `email` is already in the attendee list. */
function hasAttendee_(attendees, email) {
  return (attendees || []).some(function (a) { return sameEmail_(a.email, email); });
}

/** Case-insensitive email comparison. @return {boolean} */
function sameEmail_(a, b) {
  return String(a || '').toLowerCase() === String(b || '').toLowerCase();
}

/**
 * Find an existing mirror copy on the destination by its stamped private
 * properties. Returns the event resource or null.
 * @return {Object|null}
 */
function findCopy_(destCalId, sourceEventId, mappingId) {
  var resp = Calendar.Events.list(destCalId, {
    privateExtendedProperty: [
      CS_PROP.SOURCE_EVENT + '=' + sourceEventId,
      CS_PROP.MAPPING + '=' + mappingId,
    ],
    showDeleted: false,
    maxResults: 5,
  });
  if (resp.items && resp.items.length) return resp.items[0];
  return null;
}

/** Detect the Calendar API "410 Gone / sync token no longer valid" condition. */
function isExpiredTokenError_(e) {
  var msg = String(e && e.message ? e.message : e);
  return msg.indexOf('410') !== -1 ||
    msg.toLowerCase().indexOf('sync token') !== -1 ||
    msg.toLowerCase().indexOf('fullsyncrequired') !== -1;
}
