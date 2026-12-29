const test = require('node:test');
const assert = require('node:assert');
const { loadGas } = require('./harness/load');
const { makeEnv, mapping, timedEvent } = require('./harness/fakes');

const SRC = 'src@cal';
const DST = 'dst@cal';

function setup(over) {
  const env = makeEnv();
  const g = loadGas(env.globals);
  const m = mapping(Object.assign({ sourceCalId: SRC, destCalId: DST, copyMode: 'invite' }, over || {}));
  return { env, g, m };
}

/** The current (live) source event resource for an id. */
function srcEvent(env, id) {
  return env.cal.all(SRC).find(function (e) { return e.id === id; });
}

test('invite: a qualifying source event gets the destination added as an attendee', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, false);
  assert.equal(r.created, 1);
  // No copy is written to the destination.
  assert.equal(env.cal.live(DST).length, 0);
  // The source event now carries the destination as an attendee.
  const ev = srcEvent(env, 'e1');
  assert.deepEqual(ev.attendees, [{ email: DST }]);
});

test('invite: existing source attendees are preserved and no one is notified', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1', attendees: [{ email: 'colleague@example.com' }] }));

  // Spy on patch to assert sendUpdates:'none'.
  let patchOpts = null;
  const realPatch = env.globals.Calendar.Events.patch;
  env.globals.Calendar.Events.patch = function (resource, calId, eventId, opts) {
    patchOpts = opts;
    return realPatch(resource, calId, eventId, opts);
  };

  g.syncMapping(m, false);
  const ev = srcEvent(env, 'e1');
  const emails = ev.attendees.map(function (a) { return a.email; }).sort();
  assert.deepEqual(emails, ['colleague@example.com', DST]);
  assert.deepEqual(patchOpts, { sendUpdates: 'none' });
});

test('invite idempotency: a second run does nothing when already invited', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  // Re-seed (same id) to force the event back through the incremental delta.
  env.cal.seed(SRC, timedEvent({ id: 'e1', attendees: [{ email: DST }] }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
  assert.equal(srcEvent(env, 'e1').attendees.length, 1);
});

test('invite stale cleanup: an event edited out of the qualifying set loses the attendee', () => {
  const { env, g, m } = setup({ busyOnly: true });
  env.cal.seed(SRC, timedEvent({ id: 'e1', transparency: 'opaque' }));
  g.syncMapping(m, false);
  assert.deepEqual(srcEvent(env, 'e1').attendees, [{ email: DST }]);

  env.cal.seed(SRC, timedEvent({ id: 'e1', transparency: 'transparent', attendees: [{ email: DST }] }));
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 1);
  assert.deepEqual(srcEvent(env, 'e1').attendees, []);
});

test('invite: a cancelled source event needs no cleanup', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  env.cal.cancel(SRC, 'e1');
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 0);
  assert.equal(r.errors, 0);
});

test('invite dryRun: counts but does not modify the source event or persist a token', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, true);
  assert.equal(r.created, 1);
  assert.equal(srcEvent(env, 'e1').attendees, undefined); // untouched
  assert.equal(g.getSyncToken(m.id), null);
});

test('invite: "primary" destination resolves to the account email as the attendee', () => {
  const { env, g, m } = setup({ destCalId: 'primary' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  assert.deepEqual(srcEvent(env, 'e1').attendees, [{ email: 'me@primary.example' }]);
});

test('invite: adding the guest stamps the source event with the mapping id', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  assert.equal(srcEvent(env, 'e1').extendedProperties.private.csInvitedBy, m.id);
});

// --- recurring events: a recurring master is expanded into its instances and
// each one is invited (and stamped) individually, so the destination receives
// the whole series rather than only the first occurrence.

/** The materialized instances of a recurring master, by convention masterId_N. */
function instancesOf(env, masterId) {
  return env.cal.all(SRC).filter(function (e) { return e.recurringEventId === masterId; });
}

test('invite recurring: every instance of a repeating event gets the destination as an attendee', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  const r = g.syncMapping(m, false);

  const insts = instancesOf(env, 'r1');
  assert.equal(insts.length, 3);
  insts.forEach(function (inst) {
    assert.deepEqual(inst.attendees, [{ email: DST }]);
    assert.equal(inst.extendedProperties.private.csInvitedBy, m.id);
  });
  assert.equal(r.created, 3);              // one invite per occurrence
  assert.equal(env.cal.live(DST).length, 0); // still no mirrored copy
});

test('invite recurring idempotency: a second run re-processing the master does nothing', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  g.syncMapping(m, false);
  // Re-seed the master to force it back through the incremental delta.
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
  instancesOf(env, 'r1').forEach(function (inst) {
    assert.equal(inst.attendees.length, 1);
  });
});

test('invite recurring stale cleanup: a series edited out of the qualifying set loses the attendee on every instance', () => {
  const { env, g, m } = setup({ busyOnly: true });
  env.cal.seed(SRC, timedEvent({ id: 'r1', transparency: 'opaque', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  g.syncMapping(m, false);
  assert.equal(instancesOf(env, 'r1').length, 3);

  // Master goes transparent -> no longer qualifies under busyOnly.
  env.cal.seed(SRC, timedEvent({ id: 'r1', transparency: 'transparent', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 3);
  instancesOf(env, 'r1').forEach(function (inst) {
    assert.deepEqual(inst.attendees, []);
  });
});

test('invite recurring dryRun: counts every occurrence but writes nothing', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  const r = g.syncMapping(m, true);
  assert.equal(r.created, 3);
  instancesOf(env, 'r1').forEach(function (inst) {
    assert.equal(inst.attendees, undefined); // untouched
  });
  assert.equal(g.getSyncToken(m.id), null);
});

// --- invite + color: color the destination's own copy, scoped to events THIS
// mapping invited. The fake doesn't model invitation propagation, so tests seed
// a destination event with the same id to stand in for the propagated copy, and
// stamp the source event (csInvitedBy) to stand in for "this mapping invited it".

function dstEvent(env, id) {
  return env.cal.all(DST).find(function (e) { return e.id === id; });
}
function invited(over, mappingId) { // a source event this mapping already invited
  return timedEvent(Object.assign({
    attendees: [{ email: DST }],
    extendedProperties: { private: { csInvitedBy: mappingId } },
  }, over || {}));
}

test('invite color: colors the destination copy on the first invite', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' })); // not yet invited
  env.cal.seed(DST, timedEvent({ id: 'e1' }));  // propagated copy already present
  const r = g.syncMapping(m, false);
  assert.equal(r.created, 1);
  assert.equal(dstEvent(env, 'e1').colorId, '11');
  assert.equal(srcEvent(env, 'e1').colorId, undefined); // source/organizer untouched
});

test('invite color: colors a previously-invited (stamped) event on a later run', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, false);
  assert.equal(r.updated, 1);
  assert.equal(dstEvent(env, 'e1').colorId, '11');
});

test('invite color SCOPING: an event the destination already attends but THIS mapping did not invite is not colored', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  // Destination is already an attendee, but there is no csInvitedBy stamp.
  env.cal.seed(SRC, timedEvent({ id: 'e1', attendees: [{ email: DST }] }));
  env.cal.seed(DST, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
  assert.equal(dstEvent(env, 'e1').colorId, undefined); // left alone
});

test('invite color: changing the mapping color re-patches the destination copy', () => {
  const { env, g, m } = setup({ color: 'Sage' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1', colorId: '11' })); // was Tomato
  const r = g.syncMapping(m, false);
  assert.equal(r.updated, 1);
  assert.equal(dstEvent(env, 'e1').colorId, '2'); // Sage
});

test('invite color: already-correct color is a no-op (no count)', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1', colorId: '11' }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
});

test('invite color: no edit access on the destination -> not applied', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.setAccessRole(DST, 'reader');
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, false);
  assert.equal(r.updated, 0);
  assert.equal(dstEvent(env, 'e1').colorId, undefined);
});

test('invite color: blank color leaves the destination copy untouched', () => {
  const { env, g, m } = setup({ color: '' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1', colorId: '11' }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
  assert.equal(dstEvent(env, 'e1').colorId, '11'); // not reset
});

test('invite color: a not-yet-propagated destination copy is skipped without error', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id)); // no DST copy seeded
  const r = g.syncMapping(m, false);
  assert.equal(r.errors, 0);
  assert.equal(r.updated, 0);
});

test('invite color dryRun: counts the would-be change but writes nothing', () => {
  const { env, g, m } = setup({ color: 'Tomato' });
  env.cal.seed(SRC, invited({ id: 'e1' }, m.id));
  env.cal.seed(DST, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, true);
  assert.equal(r.updated, 1);
  assert.equal(dstEvent(env, 'e1').colorId, undefined); // no write
});

// --- invite via a proxy calendar (inviteViaCalId set). For sources you can't
// write to: the event is mirrored onto a calendar you own (VIA) and the
// destination is invited to that copy, so it lands on the destination as a
// pending invitation. The source is never touched.

const VIA = 'via@cal';

test('invite proxy: mirrors the source onto inviteVia and invites the destination, leaving the source untouched', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1', summary: 'Standup' }));
  const r = g.syncMapping(m, false);

  assert.equal(r.created, 1);
  assert.equal(srcEvent(env, 'e1').attendees, undefined); // source not modified

  const copies = env.cal.live(VIA);
  assert.equal(copies.length, 1);
  assert.equal(copies[0].summary, 'Standup');
  assert.deepEqual(copies[0].attendees, [{ email: DST, responseStatus: 'needsAction' }]);
  assert.equal(copies[0].extendedProperties.private.csSourceEventId, 'e1');
  assert.equal(copies[0].extendedProperties.private.csMapping, m.id);
});

test('invite proxy: "primary" destination is invited by its resolved email', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, destCalId: 'primary' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  assert.equal(env.cal.live(VIA)[0].attendees[0].email, 'me@primary.example');
});

test('invite proxy: a source change updates the copy without disturbing the invitee (RSVP preserved)', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1', summary: 'Standup' }));
  g.syncMapping(m, false);
  env.cal.seed(SRC, timedEvent({ id: 'e1', summary: 'Standup (moved)' })); // source edited
  const r = g.syncMapping(m, false);

  assert.equal(r.updated, 1);
  const copy = env.cal.live(VIA)[0];
  assert.equal(copy.summary, 'Standup (moved)');
  // The patch never sends attendees, so the invitee survives the content update.
  assert.deepEqual(copy.attendees, [{ email: DST, responseStatus: 'needsAction' }]);
});

test('invite proxy stale cleanup: an event edited out of the qualifying set removes the copy', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, busyOnly: true });
  env.cal.seed(SRC, timedEvent({ id: 'e1', transparency: 'opaque' }));
  g.syncMapping(m, false);
  assert.equal(env.cal.live(VIA).length, 1);

  env.cal.seed(SRC, timedEvent({ id: 'e1', transparency: 'transparent' }));
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 1);
  assert.equal(env.cal.live(VIA).length, 0);
});

test('invite proxy: a cancelled source event removes the copy', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  env.cal.cancel(SRC, 'e1');
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 1);
  assert.equal(env.cal.live(VIA).length, 0);
});

test('invite proxy dryRun: counts but writes nothing and persists no token', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, true);
  assert.equal(r.created, 1);
  assert.equal(env.cal.live(VIA).length, 0);
  assert.equal(g.getSyncToken(m.id), null);
});

test('invite proxy guard: inviteVia equal to the destination is skipped', () => {
  const { env, g, m } = setup({ inviteViaCalId: DST }); // VIA == destination
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.updated, r.deleted], [0, 0, 0]);
  assert.match(r.note, /inviteVia equals the destination/);
});

test('invite proxy recurring: every instance is mirrored onto inviteVia and the destination invited', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  const r = g.syncMapping(m, false);

  assert.equal(r.created, 3);
  const copies = env.cal.live(VIA);
  assert.equal(copies.length, 3);
  copies.forEach(function (c) {
    assert.deepEqual(c.attendees, [{ email: DST, responseStatus: 'needsAction' }]);
    assert.equal(c.extendedProperties.private.csMaster, 'r1');
  });
});

test('invite proxy recurring cleanup: cancelling the master removes every instance copy', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  g.syncMapping(m, false);
  assert.equal(env.cal.live(VIA).length, 3);

  env.cal.cancel(SRC, 'r1'); // the master is cancelled; instance copies must be cleaned up
  const r = g.syncMapping(m, false);
  assert.equal(r.deleted, 3);
  assert.equal(env.cal.live(VIA).length, 0);
});

test('invite proxy color: colors the destination\'s copy of the invitation on a later run', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tomato' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false); // creates the VIA copy; destination copy not yet propagated
  const copyId = env.cal.live(VIA)[0].id;
  // Stand in for the invitation having propagated to the destination.
  env.cal.seed(DST, timedEvent({ id: copyId }));
  env.cal.seed(SRC, timedEvent({ id: 'e1' })); // re-process via the delta
  g.syncMapping(m, false);

  assert.equal(dstEvent(env, copyId).colorId, '11');
});

// --- proxy invite coloring: the Destination's copy of an invitation shares the
// inviteVia copy's id. It often isn't there yet when the copy is created, and the
// source won't reappear in a later delta, so coloring must heal on every run.

/** Simulate the invitation landing on the destination (same id as the via copy). */
function deliverInvites(env) {
  env.cal.live(VIA).forEach(function (c) {
    if (!env.cal.all(DST).some(function (e) { return e.id === c.id; })) {
      env.cal.seed(DST, timedEvent({ id: c.id, summary: c.summary }));
    }
  });
}

test('invite proxy color: an invitation that propagates AFTER the first run is colored on a later run with no source change', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tangerine' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);                 // copy created; invitation not on DST yet
  deliverInvites(env);                     // ...now it arrives
  const r = g.syncMapping(m, false);       // empty delta from the source
  const copyId = env.cal.live(VIA)[0].id;
  assert.equal(dstEvent(env, copyId).colorId, '6');
  assert.equal(r.updated, 1);
});

test('invite proxy color: every instance of a recurring event is colored', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tangerine' });
  env.cal.seed(SRC, timedEvent({ id: 'r1', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=3'] }));
  g.syncMapping(m, false);
  deliverInvites(env);
  g.syncMapping(m, false);
  env.cal.live(VIA).forEach(function (c) { assert.equal(dstEvent(env, c.id).colorId, '6'); });
});

test('invite proxy color: changing the mapping color recolors existing invitations', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tangerine' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  deliverInvites(env);
  g.syncMapping(m, false);
  m.color = 'Basil';
  g.syncMapping(m, false);
  assert.equal(dstEvent(env, env.cal.live(VIA)[0].id).colorId, '10');
});

test('invite proxy color: already-correct and unrelated destination events are left alone', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tangerine' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  env.cal.seed(DST, timedEvent({ id: 'mine', colorId: '1' }));
  g.syncMapping(m, false);
  deliverInvites(env);
  g.syncMapping(m, false);
  const r = g.syncMapping(m, false);
  assert.equal(r.updated, 0);                          // nothing left to recolor
  assert.equal(dstEvent(env, 'mine').colorId, '1');    // not ours: untouched
});

test('invite proxy color dryRun: counts but does not recolor', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA, color: 'Tangerine' });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  deliverInvites(env);
  const r = g.syncMapping(m, true);
  assert.equal(r.updated, 1);
  assert.equal(dstEvent(env, env.cal.live(VIA)[0].id).colorId, undefined);
});

// --- keeping proxy copies in step with series that change shape ---

/** Seed a weekly series of `n` occurrences and drop any stored ones past the end. */
function seedSeries(env, n) {
  env.cal.seed(SRC, timedEvent({ id: 'rec', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=' + n] }));
  const events = env.cal.cals.get(SRC).events;
  for (let i = n; i < 10; i++) events.delete('rec_' + i);
}
const copyIds = (env) => env.cal.live(VIA)
  .map((e) => e.extendedProperties.private.csSourceEventId).sort();

test('invite proxy: shortening a series removes the copies of the dropped occurrences', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  seedSeries(env, 3);
  g.syncMapping(m, false);
  assert.deepEqual(copyIds(env), ['rec_0', 'rec_1', 'rec_2']);
  const kept = env.cal.live(VIA)[0].id;

  seedSeries(env, 1);
  assert.equal(g.syncMapping(m, true).deleted, 2); // preview counts, removes nothing
  assert.equal(env.cal.live(VIA).length, 3);
  assert.equal(g.syncMapping(m, false).deleted, 2);
  assert.deepEqual(env.cal.live(VIA).map((e) => e.id), [kept]);
});

test('invite proxy: leftovers from an earlier run are cleaned up without a source change', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  const stamps = (mapping) => ({ private: { csSourceEventId: 'gone', csMapping: mapping } });
  env.cal.seed(VIA, timedEvent({ id: 'orphan', extendedProperties: stamps(m.id) }));
  env.cal.seed(VIA, timedEvent({ id: 'other', extendedProperties: stamps('another-mapping') }));
  env.cal.seed(VIA, timedEvent({ id: 'mine' }));
  assert.equal(g.syncMapping(m, false).deleted, 1);
  assert.deepEqual(env.cal.live(VIA).map((e) => e.id).filter((id) => !/^gen/.test(id)), ['other', 'mine']);
});

test('invite proxy dryRun: a disqualified event is counted once', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  env.cal.cancel(SRC, 'e1');
  assert.equal(g.syncMapping(m, true).deleted, 1);
});

test('invite proxy: nothing is removed when the source cannot be listed', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  env.cal.failList(SRC);
  const r = { created: 0, updated: 0, deleted: 0, errors: 0 };
  assert.throws(() => g.removeOrphanProxyCopies_(m, false, r));
  assert.equal(env.cal.live(VIA).length, 1);
});

test('invite proxy: a timed event that becomes all-day updates its copy', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  env.cal.seed(SRC, timedEvent({ id: 'e1' }));
  g.syncMapping(m, false);
  env.cal.seed(SRC, timedEvent({ id: 'e1', start: { date: '2026-07-01' }, end: { date: '2026-07-02' } }));
  assert.equal(g.syncMapping(m, false).errors, 0);
  assert.deepEqual(env.cal.live(VIA)[0].start, { date: '2026-07-01' });
});

test('invite proxy: one failing occurrence does not stop the rest of the series', () => {
  const { env, g, m } = setup({ inviteViaCalId: VIA });
  seedSeries(env, 3);
  const insert = env.globals.Calendar.Events.insert;
  env.globals.Calendar.Events.insert = (res, ...rest) => {
    if (res.extendedProperties.private.csSourceEventId === 'rec_1') throw new Error('boom');
    return insert(res, ...rest);
  };
  const r = g.syncMapping(m, false);
  assert.deepEqual([r.created, r.errors], [2, 1]);
  assert.deepEqual(copyIds(env), ['rec_0', 'rec_2']);
});
