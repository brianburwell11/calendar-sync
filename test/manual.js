/**
 * manual.js — functions to run by hand from the Apps Script editor for
 * debugging. None of these are wired to triggers or the menu.
 */

/**
 * Preview what a single mapping would do WITHOUT writing anything and WITHOUT
 * consuming/persisting its sync token. Pick a mapping id from the Mappings tab.
 * Results print to the execution log (View > Logs).
 *
 * @param {string} mappingId
 */
function dryRunMapping(mappingId) {
  var mapping = findMapping_(mappingId);
  if (!mapping) {
    console.log('No mapping with id "' + mappingId + '". Available: ' +
      getMappings().map(function (m) { return m.id; }).join(', '));
    return;
  }
  var result = syncMapping(mapping, true /* dryRun */);
  console.log('DRY RUN [' + mappingId + '] would: create=' + result.created +
    ' update=' + result.updated + ' delete=' + result.deleted +
    ' errors=' + result.errors + (result.note ? ' note=' + result.note : ''));
}

/**
 * Diagnose filtering for a mapping. Lists upcoming source events and prints,
 * for each, the creator/organizer emails, busy status, and whether it would be
 * mirrored or skipped (and why). Use this to find the exact email string to put
 * in the excludeCreators column. Reads only — writes nothing, touches no token.
 *
 * @param {string} mappingId
 */
function inspectMapping(mappingId) {
  var mapping = findMapping_(mappingId);
  if (!mapping) {
    console.log('No mapping with id "' + mappingId + '".');
    return;
  }
  console.log('Mapping "' + mapping.id + '" parsed filters:');
  console.log('  filter="' + mapping.filter + '"  busyOnly=' + mapping.busyOnly +
    '  acceptedOnly=' + mapping.acceptedOnly +
    '  syncUntil=' + (mapping.syncUntil || '(none)') +
    '  excludeCreators=' + JSON.stringify(mapping.excludeCreators));
  if (!mapping.excludeCreators.length) {
    console.log('  NOTE: excludeCreators is empty. Check that the Mappings tab has a ' +
      'header spelled exactly "excludeCreators" with comma-separated emails.');
  }

  var now = new Date();
  var resp = Calendar.Events.list(mapping.sourceCalId, {
    timeMin: now.toISOString(),
    timeMax: new Date(now.getTime() + 30 * 86400000).toISOString(),
    singleEvents: true,
    orderBy: 'startTime',
    showDeleted: false,
    maxResults: 50,
  });
  var items = resp.items || [];
  console.log('--- ' + items.length + ' upcoming event(s) ---');
  items.forEach(function (src) {
    var creator = (src.creator && src.creator.email) || '(none)';
    var organizer = (src.organizer && src.organizer.email) || '(none)';
    var reasons = [];
    if (isOwnMirror(src)) reasons.push('ownMirror');
    if (!passesTitleFilter_(src, mapping)) reasons.push('title');
    if (mapping.busyOnly && !isBusy_(src)) reasons.push('free');
    if (creatorExcluded_(src, mapping)) reasons.push('excludedCreator');
    if (!passesAcceptedGate_(src, mapping)) reasons.push('notAccepted');
    if (startsAfterSyncUntil_(src.start, mapping)) reasons.push('afterSyncUntil');
    var verdict = reasons.length ? 'SKIP' : 'MIRROR';
    console.log(verdict + ' | "' + (src.summary || '(no title)') + '"' +
      ' | creator=' + creator + ' organizer=' + organizer +
      ' | transp=' + (src.transparency || 'opaque') +
      (reasons.length ? ' | skip=' + reasons.join(',') : ''));
  });
}

/** Dry-run every enabled mapping. */
function dryRunAll() {
  getMappings().forEach(function (m) {
    if (m.enabled) dryRunMapping(m.id);
  });
}

/**
 * One-time cleanup: reset event colors back to the calendar default over the
 * sync window. Optionally limit to a single colorId (e.g. "11" to undo only a
 * Banana mishap, leaving other colors intact). Patches colorId to null, which
 * the Calendar API treats as "use the calendar's default color". Writes nothing
 * for events that already have no color. Run from the editor.
 *
 * Examples:
 *   resetEventColors_("primary", "11")  // undo only Banana on your primary
 *   resetEventColors_("primary")        // clear every event color on primary
 *
 * @param {string} calId            calendar id ("primary" or an address)
 * @param {string=} onlyColorId     if set, only reset events with this colorId
 */
function resetEventColors_(calId, onlyColorId) {
  var now = new Date();
  var timeMin = new Date(now.getTime() - SYNC_WINDOW.PAST_DAYS * 86400000).toISOString();
  var timeMax = new Date(now.getTime() + SYNC_WINDOW.FUTURE_DAYS * 86400000).toISOString();
  var scanned = 0, cleared = 0, pageToken = null;

  do {
    var opts = {
      timeMin: timeMin, timeMax: timeMax, singleEvents: true,
      showDeleted: false, maxResults: 250,
    };
    if (pageToken) opts.pageToken = pageToken;
    var resp = Calendar.Events.list(calId, opts);
    (resp.items || []).forEach(function (ev) {
      scanned++;
      if (!ev.colorId) return;
      if (onlyColorId && String(ev.colorId) !== String(onlyColorId)) return;
      Calendar.Events.patch({ colorId: null }, calId, ev.id, { sendUpdates: 'none' });
      cleared++;
    });
    pageToken = resp.nextPageToken || null;
  } while (pageToken);

  console.log('resetEventColors_(' + calId + (onlyColorId ? ', ' + onlyColorId : '') +
    '): scanned ' + scanned + ', cleared ' + cleared + '.');
}

/**
 * Diagnose invite-mode coloring for a mapping. Replicates applyInviteColor_'s
 * exact guards and prints, for each upcoming source event, which condition would
 * stop it from being colored (or that it would be colored). Reads only — writes
 * nothing, touches no token. Use when an invited event shows the default color.
 *
 *   inspectInviteColor_("<mappingId>")
 *
 * @param {string} mappingId
 */
function inspectInviteColor_(mappingId) {
  var mapping = findMapping_(mappingId);
  if (!mapping) {
    console.log('No mapping with id "' + mappingId + '".');
    return;
  }
  if (mapping.copyMode !== COPY_MODE.INVITE) {
    console.log('Mapping "' + mappingId + '" copyMode is "' + mapping.copyMode +
      '", not "invite". This helper only applies to invite mode.');
    return;
  }

  var desired = colorIdFor_(mapping.color);
  console.log('color column="' + mapping.color + '" -> colorId=' +
    (desired || '(none — coloring disabled)'));

  var role = '(threw — calendar not in CalendarList?)';
  try { role = Calendar.CalendarList.get(mapping.destCalId).accessRole; } catch (e) {}
  var writable = role === 'owner' || role === 'writer';
  console.log('destCalId="' + mapping.destCalId + '" accessRole=' + role +
    ' -> destWritable=' + writable);

  if (!desired) { console.log('STOP: no color set, so applyInviteColor_ returns early.'); return; }
  if (!writable) { console.log('STOP: destination not writable, so applyInviteColor_ returns early.'); return; }

  var now = new Date();
  var resp = Calendar.Events.list(mapping.sourceCalId, {
    timeMin: now.toISOString(),
    timeMax: new Date(now.getTime() + 30 * 86400000).toISOString(),
    singleEvents: true, orderBy: 'startTime', showDeleted: false, maxResults: 50,
  });
  var items = resp.items || [];
  console.log('--- ' + items.length + ' upcoming source event(s); mapping.id="' + mapping.id + '" ---');
  items.forEach(function (src) {
    var title = '"' + (src.summary || '(no title)') + '"';
    var priv = (src.extendedProperties && src.extendedProperties.private) || {};
    var stamp = priv[CS_PROP.INVITED_BY];
    if (stamp !== mapping.id) {
      console.log('SKIP ' + title + ' | INVITED_BY=' + (stamp || '(unstamped)') +
        ' != mapping.id (not invited by this mapping yet)');
      return;
    }
    var copy = getEvent_(mapping.destCalId, src.id);
    if (!copy) {
      console.log('SKIP ' + title + ' | getEvent_(dest, ' + src.id +
        ') -> NOT FOUND (invite not propagated to destination, or id mismatch)');
      return;
    }
    if (copy.colorId === desired) {
      console.log('OK   ' + title + ' | already colorId=' + desired);
      return;
    }
    console.log('WOULD COLOR ' + title + ' | dest copy colorId=' +
      (copy.colorId || '(default)') + ' -> ' + desired);
  });
}

/**
 * Diagnose event colors on a mapping's Destination against Google's custom
 * labels (API change of 2026-07-07: `eventLabelId` supersedes `colorId`).
 * Prints the legacy palette entry the mapping's `color` resolves to, the labels
 * defined on the Destination calendar, and, for each upcoming Destination event,
 * its `colorId` and `eventLabelId`, marking the ones this mapping produced.
 * (SYNCED marking relies on private stamps, which only full/busy copies carry on
 * the Destination; in invite mode, pick out the invited events by title.)
 * Compare a synced event with one you colored by hand in the UI: if the
 * hand-colored one carries an `eventLabelId`, the UI now colors via labels.
 * Reads only — writes nothing, touches no token.
 *
 *   inspectColors("<mappingId>")
 *
 * @param {string} mappingId
 */
function inspectColors(mappingId) {
  var mapping = findMapping_(mappingId);
  if (!mapping) {
    console.log('No mapping with id "' + mappingId + '". Available: ' +
      getMappings().map(function (m) { return m.id; }).join(', '));
    return;
  }

  var desired = colorIdFor_(mapping.color);
  console.log('color column="' + mapping.color + '" -> colorId=' + (desired || '(none)'));

  // Legacy palette: what Google currently says each colorId looks like.
  var palette = {};
  try { palette = Calendar.Colors.get().event || {}; } catch (e) {
    console.log('Colors.get failed: ' + e);
  }
  Object.keys(palette).forEach(function (id) {
    console.log('palette colorId=' + id + ' bg=' + palette[id].background +
      (id === desired ? '   <- this mapping' : ''));
  });
  if (desired && !palette[desired]) {
    console.log('WARNING: colorId ' + desired + ' is missing from the legacy palette.');
  }

  // Custom labels defined on the Destination calendar.
  var labels = [];
  try {
    var cal = Calendar.Calendars.get(mapping.destCalId);
    labels = (cal.labelProperties && cal.labelProperties.eventLabels) || [];
  } catch (e) {
    console.log('Calendars.get(' + mapping.destCalId + ') failed: ' + e);
  }
  var labelById = {};
  console.log('--- ' + labels.length + ' label(s) on destination "' + mapping.destCalId + '" ---');
  labels.forEach(function (l) {
    labelById[l.id] = l;
    console.log('label id=' + l.id + ' name="' + (l.name || '') + '" bg=' + l.backgroundColor);
  });

  // Upcoming Destination events: synced ones vs. everything else.
  var now = new Date();
  var resp = Calendar.Events.list(mapping.destCalId, {
    timeMin: now.toISOString(),
    timeMax: new Date(now.getTime() + 30 * 86400000).toISOString(),
    singleEvents: true, orderBy: 'startTime', showDeleted: false, maxResults: 50,
  });
  var items = resp.items || [];
  console.log('--- ' + items.length + ' upcoming destination event(s) ---');
  items.forEach(function (ev) {
    var priv = (ev.extendedProperties && ev.extendedProperties.private) || {};
    var ours = priv[CS_PROP.MAPPING] === mapping.id || priv[CS_PROP.INVITED_BY] === mapping.id;
    var label = ev.eventLabelId ? labelById[ev.eventLabelId] : null;
    console.log((ours ? 'SYNCED ' : 'OTHER  ') + '"' + (ev.summary || '(no title)') + '"' +
      ' | colorId=' + (ev.colorId || '(none)') +
      ' | eventLabelId=' + (ev.eventLabelId || '(none)') +
      (label ? ' ("' + (label.name || '') + '" ' + label.backgroundColor + ')' : ''));
  });
}

/** List the calendars the authorized account can see, with ids (for filling Mappings). */
function listMyCalendars() {
  var cals = Calendar.CalendarList.list({ maxResults: 250 }).items || [];
  cals.forEach(function (c) {
    console.log(c.accessRole + '\t' + c.id + '\t' + c.summary);
  });
}

function findMapping_(mappingId) {
  var matches = getMappings().filter(function (m) { return m.id === mappingId; });
  return matches.length ? matches[0] : null;
}
