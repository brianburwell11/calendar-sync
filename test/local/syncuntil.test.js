const test = require('node:test');
const assert = require('node:assert');
const { loadGas } = require('./harness/load');
const { makeEnv, mapping, timedEvent, sheetWith } = require('./harness/fakes');

const SRC = 'src@cal';
const DST = 'dst@cal';
const VIA = 'via@cal';
const TZ = 'America/New_York';

function setup(over) {
  const env = makeEnv();
  const g = loadGas(env.globals);
  const m = mapping(Object.assign({ sourceCalId: SRC, destCalId: DST }, over || {}));
  return { env, g, m };
}

/** Timed event at `time` on `day`, in New York (EDT). */
function on(day, over, time) {
  return timedEvent(Object.assign({
    start: { dateTime: day + 'T' + (time || '10:00:00') + '-04:00', timeZone: TZ },
    end: { dateTime: day + 'T23:59:00-04:00', timeZone: TZ },
  }, over));
}

/** Seed a 2-occurrence series: rec_0 on Jul 1, rec_1 on Jul 8. */
function seedSeries(env, over) {
  env.cal.seed(SRC, on('2026-07-01', Object.assign({ id: 'rec', recurrence: ['RRULE:FREQ=WEEKLY;COUNT=2'] }, over)));
  env.cal.seed(SRC, on('2026-07-08', Object.assign({ id: 'rec_1', recurringEventId: 'rec' }, over)));
}

const sourceIds = (env, cal) => env.cal.live(cal)
  .map((e) => e.extendedProperties.private.csSourceEventId).sort();

test('getMappings normalizes syncUntil from a date cell, text, or blank', () => {
  const env = makeEnv({ sheets: [sheetWith('Mappings', [
    ['id', 'sourceCalId', 'destCalId', 'syncUntil'],
    ['a', SRC, DST, new Date('2026-07-05T04:00:00Z')], // midnight in New York
    ['b', SRC, DST, ' 2026-07-05 '],
    ['c', SRC, DST, ''],
  ])] });
  const g = loadGas(env.globals);
  assert.deepEqual(Array.from(g.getMappings(), (m) => m.syncUntil), ['2026-07-05', '2026-07-05', '']);
});

test('typed dates are accepted in common forms, month first', () => {
  const { g } = setup();
  ['3/31/2027', '03/31/2027', '3/31/27', '3-31-2027', '3.31.2027', '2027/3/31', '2027-3-31',
    'Mar 31, 2027', 'March 31 2027', 'march 31st, 2027', '31 March 2027', '31-Mar-2027',
    'Wed, Mar. 31, 2027', 'Wednesday, March 31, 2027'].forEach((text) => {
    assert.equal(g.parseSyncUntil_(text), '2027-03-31', text);
  });
  assert.equal(g.parseSyncUntil_('3/4/2027'), '2027-03-04');
  ['31/3/2027', '2/30/2027', '3/31', '3/31/202', 'soon 5', 'Smarch 3, 2027'].forEach((text) => {
    assert.equal(g.isIsoDate_(g.parseSyncUntil_(text)), false, text);
  });
});

test('the limit is inclusive and uses the local date, for timed and all-day events', () => {
  const { env, g, m } = setup({ syncUntil: '2026-07-05' });
  env.cal.seed(SRC, on('2026-07-05', { id: 'late' }, '23:30:00')); // already Jul 6 in UTC
  env.cal.seed(SRC, on('2026-07-06', { id: 'after' }, '00:00:00'));
  env.cal.seed(SRC, timedEvent({ id: 'day', start: { date: '2026-07-05' }, end: { date: '2026-07-06' } }));
  env.cal.seed(SRC, timedEvent({ id: 'dayAfter', start: { date: '2026-07-06' }, end: { date: '2026-07-07' } }));
  g.syncMapping(m, false);
  assert.deepEqual(sourceIds(env, DST), ['day', 'late']);
});

test('an invalid date skips the mapping', () => {
  ['soon', '2026-02-31'].forEach((syncUntil) => {
    const { env, g, m } = setup({ syncUntil });
    env.cal.seed(SRC, on('2026-07-01', { id: 'e1' }));
    assert.match(g.syncMapping(m, false).note, /not a valid date/);
    assert.equal(env.cal.live(DST).length, 0);
  });
});

test('setting, then clearing the date reconciles unchanged events', () => {
  const { env, g, m } = setup();
  env.cal.seed(SRC, on('2026-07-01', { id: 'a' }));
  env.cal.seed(SRC, on('2026-07-08', { id: 'b' }));
  g.syncMapping(m, false);

  m.syncUntil = '2026-07-05';
  assert.equal(g.syncMapping(m, true).deleted, 1); // dry run must not consume the change
  assert.equal(g.syncMapping(m, false).deleted, 1);
  assert.deepEqual(sourceIds(env, DST), ['a']);
  const idle = g.syncMapping(m, false); // back to incremental
  assert.deepEqual([idle.created, idle.updated, idle.deleted, idle.note], [0, 0, 0, '']);

  m.syncUntil = '';
  assert.equal(g.syncMapping(m, false).created, 1);
  assert.deepEqual(sourceIds(env, DST), ['a', 'b']);
});

test('limitRecurrence_ ends open-ended rules at the limit and keeps earlier ends', () => {
  const { g, m } = setup({ syncUntil: '2026-07-05' });
  const limit = (rule, over) => g.limitRecurrence_(m, on('2026-07-01', Object.assign({ id: 'x', recurrence: [rule] }, over)))[0];
  assert.equal(limit('RRULE:FREQ=DAILY'), 'RRULE:FREQ=DAILY;UNTIL=20260706T035959Z');
  assert.equal(limit('RRULE:FREQ=DAILY;UNTIL=20270101T000000Z;INTERVAL=2'), 'RRULE:FREQ=DAILY;INTERVAL=2;UNTIL=20260706T035959Z');
  assert.equal(limit('RRULE:FREQ=DAILY;UNTIL=20260703T000000Z'), 'RRULE:FREQ=DAILY;UNTIL=20260703T000000Z');
  assert.equal(limit('RRULE:FREQ=DAILY', { start: { date: '2026-07-01' } }), 'RRULE:FREQ=DAILY;UNTIL=20260705');
  assert.equal(limit('EXDATE;TZID=America/New_York:20260702T100000'), 'EXDATE;TZID=America/New_York:20260702T100000');
});

test('COUNT is replaced only when the series runs past the limit', () => {
  const past = setup({ syncUntil: '2026-07-05' });
  seedSeries(past.env);
  past.g.syncMapping(past.m, false);
  assert.deepEqual(past.env.cal.live(DST).map((e) => e.recurrence), [['RRULE:FREQ=WEEKLY;UNTIL=20260706T035959Z']]);

  const within = setup({ syncUntil: '2026-07-31' });
  seedSeries(within.env);
  within.g.syncMapping(within.m, false);
  const copy = within.env.cal.live(DST).find((e) => e.recurrence);
  assert.deepEqual(copy.recurrence, ['RRULE:FREQ=WEEKLY;COUNT=2']);
});

test('invite: later instances are not invited, and are withdrawn when the date is added', () => {
  const { env, g, m } = setup({ copyMode: 'invite' });
  seedSeries(env);
  const guests = (id) => (env.cal.all(SRC).find((e) => e.id === id).attendees || []).map((a) => a.email);
  g.syncMapping(m, false);
  assert.deepEqual(guests('rec_1'), [DST]);
  m.syncUntil = '2026-07-05';
  g.syncMapping(m, false);
  assert.deepEqual(guests('rec_0'), [DST]);
  assert.deepEqual(guests('rec_1'), []);
});

test('invite: a guest this mapping did not add stays on later events', () => {
  const { env, g, m } = setup({ copyMode: 'invite', syncUntil: '2026-07-05' });
  env.cal.seed(SRC, on('2026-07-08', { id: 'e1', attendees: [{ email: DST }] }));
  assert.equal(g.syncMapping(m, false).deleted, 0);
  assert.equal(env.cal.live(SRC)[0].attendees.length, 1);
});

test('inviteVia: later instance copies are removed when the date is added', () => {
  const { env, g, m } = setup({ copyMode: 'invite', inviteViaCalId: VIA });
  seedSeries(env);
  g.syncMapping(m, false);
  assert.deepEqual(sourceIds(env, VIA), ['rec_0', 'rec_1']);
  m.syncUntil = '2026-07-05';
  g.syncMapping(m, false);
  assert.deepEqual(sourceIds(env, VIA), ['rec_0']);
});

test('menuSetup puts a date picker on the syncUntil column', () => {
  const env = makeEnv();
  const g = loadGas(env.globals);
  g.menuSetup();
  const rule = env.ss.ss.getSheetByName('Mappings')._validations[g.MAPPING_HEADERS.indexOf('syncUntil') + 1];
  assert.equal(rule.date, true);
});
