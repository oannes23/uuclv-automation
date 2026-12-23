'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const Q = gs.get('Q_');
const KIND = gs.get('KIND_ANSWERS_');
const FREQ = gs.get('FREQ_ANSWERS_');
const AUD = gs.get('AUDIENCE_ANSWERS_');
const MULTI = gs.get('MULTIDAY_ANSWERS_');
const LENGTH = gs.get('REPEAT_LENGTH_ANSWERS_');
const ROOMS = [{ name: 'Worship Hall', email: 'wh@resource' }, { name: 'Social Hall', email: 'sh@resource' }];
const TODAY = '2026-12-05';
const noFormat = function () { throw new Error('no Date values in these tests'); };

/** A request from answers keyed by Q_ key, with sensible defaults for the common page. */
function request(answers) {
  const a = Object.assign({
    name: 'Potluck', description: 'Bring a dish', email: 'someone@example.org',
    rooms: 'Social Hall', setupTime: 'No', audience: AUD.member, graphic: 'No',
  }, answers);
  return gs.requestFromAnswers_(function (k) { return a[k]; }, noFormat, ROOMS, TODAY);
}

test('intakeColumns_ finds every header by text, wherever it is', function () {
  const headers = gs.intakeHeaders_();
  const row = Object.keys(headers).map(function (k) { return headers[k]; }).reverse();
  const cols = gs.intakeColumns_(['', ' ' + row[0] + ' '].concat(row.slice(1)));
  assert.deepEqual(arr(cols.missing), []);
  assert.equal(cols.index.approval, row.indexOf('Approval') + 1);
  assert.equal(cols.index.name, row.indexOf(Q.name) + 1);
  assert.deepEqual(arr(gs.intakeColumns_(['Timestamp']).missing).length, Object.keys(headers).length - 1);
});

test('header keys from the form, the script and Google never collide', function () {
  const keys = [].concat(Object.keys(Q), Object.keys(gs.get('COL_')), Object.keys(gs.get('FORM_COL_')));
  assert.equal(new Set(keys).size, keys.length);
});

test('a single event reads cleanly', function () {
  const r = request({ kind: KIND.single, date: '1/15/2027', start: '7:00 PM', end: '9:00 PM' });
  assert.deepEqual(arr(r.errors), []);
  assert.deepEqual(arr(r.warnings), []);
  assert.deepEqual(arr(r.schedule), { kind: 'single', date: '2027-01-15', start: '19:00', end: '21:00' });
  assert.deepEqual(arr(r.rooms), [ROOMS[1]]);
  assert.equal(r.audience, 'member');
});

test('an all-day event with no last day is one day long', function () {
  const r = request({ kind: KIND.allday, firstDay: '2027-02-06' });
  assert.deepEqual(arr(r.schedule), { kind: 'allday', first: '2027-02-06', last: '2027-02-06' });
  assert.deepEqual(arr(r.errors), []);
});

test('a last date is ignored, with a warning, when the choice before it says there is none', function () {
  const oneDay = request({ kind: KIND.allday, firstDay: '2027-02-06', multiDay: MULTI.no, lastDay: '2027-02-08' });
  assert.equal(oneDay.schedule.last, '2027-02-06');
  assert.match(oneDay.warnings[0], /says one day/);
  const year = request({ kind: KIND.repeating, days: 'Tuesday', freq: FREQ.weekly, firstMeeting: '2027-01-05',
    meetingStart: '19:00', meetingEnd: '20:00', repeatLength: LENGTH.year, lastMeeting: '2027-02-01' });
  assert.equal(year.schedule.until, '2028-01-04');
  assert.match(year.warnings[0], /says one year/);
});

test('a very long all-day event gets a warning', function () {
  const r = request({ kind: KIND.allday, firstDay: '2027-02-06', multiDay: MULTI.yes, lastDay: '2028-02-06' });
  assert.match(r.warnings.join(' '), /lasts 366 days/);
});

test('a monthly repeat reads weeks; weekly repeats ignore a stray weeks answer', function () {
  const monthly = request({ kind: KIND.repeating, days: 'Sunday', freq: FREQ.monthly, weeks: 'First, Third',
    firstMeeting: '2027-01-03', meetingStart: '10:00', meetingEnd: '11:30', repeatLength: LENGTH.until, lastMeeting: '2027-06-30' });
  assert.deepEqual(arr(monthly.errors), []);
  assert.deepEqual(arr(monthly.schedule), { kind: 'repeating', freq: 'monthly', days: [0], weeks: [1, 3],
    first: '2027-01-03', until: '2027-06-30', capped: false, start: '10:00', end: '11:30' });

  const weekly = request({ kind: KIND.repeating, days: 'Tuesday', freq: FREQ.weekly, weeks: 'First',
    firstMeeting: '2027-01-05', meetingStart: '19:00', meetingEnd: '20:00' });
  assert.deepEqual(arr(weekly.schedule.weeks), []);
  assert.equal(weekly.schedule.until, '2028-01-04', 'blank last date means twelve months');
});

test('unreadable dates and times are reported, not silently dropped', function () {
  const r = request({ kind: KIND.single, date: 'next Tuesday', start: '7', end: '9:00 PM' });
  assert.ok(r.errors.indexOf('Could not read "' + Q.date + '": next Tuesday') !== -1);
  assert.ok(r.errors.indexOf('Could not read "' + Q.start + '": 7') !== -1);
});

test('missing kind, name, audience and unknown rooms are errors', function () {
  const r = request({ kind: '', name: '', audience: '', rooms: 'Gym, Worship Hall' });
  assert.deepEqual(arr(r.errors), [
    'The kind of event (single, all-day, or repeating) is missing.',
    'The event name is missing.',
    '"Gym" is not a room on the Rooms tab.',
    'Who the event is for is missing or not recognized.',
  ]);
  assert.deepEqual(arr(r.rooms), [ROOMS[0]]);
});

test('room answers: none, none plus a room, and hand-edited spacing', function () {
  const none = gs.get('NO_ROOM_ANSWER_');
  const base = { kind: KIND.single, date: '2027-01-15', start: '19:00', end: '20:00' };
  assert.deepEqual(arr(request(Object.assign({ rooms: none }, base)).warnings), []);
  assert.match(request(Object.assign({ rooms: 'Worship Hall, ' + none }, base)).warnings[0], /room will be booked/);
  assert.deepEqual(arr(request(Object.assign({ rooms: 'worship hall,Social Hall' }, base)).rooms), ROOMS);
});

test('private events drop advertising tags, with a warning', function () {
  const base = { kind: KIND.single, date: '2027-01-15', start: '19:00', end: '20:00',
    advertise: 'Friday Flash (email newsletter), Social media (Facebook and Instagram)' };
  assert.deepEqual(arr(request(base).tags), ['flash', 'social']);
  const priv = request(Object.assign({ audience: AUD.private }, base));
  assert.deepEqual(arr(priv.tags), []);
  assert.match(priv.warnings[0], /Private events are not advertised/);
});

test('setup time and graphic answers become booleans', function () {
  const r = request({ kind: KIND.allday, firstDay: '2027-02-06', setupTime: 'Yes', graphic: 'Yes',
    support: 'A key holder to open and lock the building, Help with the audio and video equipment' });
  assert.equal(r.setupTime, true);
  assert.equal(r.graphic, true);
  assert.equal(r.support.length, 2);
});

// Fake local time: hours since 2027-01-01 local midnight, so tests don't depend on the machine's timezone.
const toMs = function (ymd, hm) {
  const h = hm.split(':').map(Number);
  return gs.ymdToMs_(ymd) + h[0] * 3600000 + h[1] * 60000;
};

test('occurrenceIntervals_: timed and all-day', function () {
  const timed = gs.occurrenceIntervals_({ kind: 'single', date: '2027-01-15', start: '19:00', end: '20:30' }, toMs);
  assert.deepEqual(arr(timed), [{ date: '2027-01-15', start: toMs('2027-01-15', '19:00'), end: toMs('2027-01-15', '20:30') }]);
  const allday = gs.occurrenceIntervals_({ kind: 'allday', first: '2027-01-30', last: '2027-01-31' }, toMs);
  assert.equal(allday.length, 2);
  assert.equal(allday[1].end, toMs('2027-02-01', '00:00'));
});

test('roomConflicts_: overlap counts, touching ends do not', function () {
  const s = { kind: 'repeating', freq: 'weekly', days: [2], weeks: [], first: '2027-01-05', until: '2027-01-26',
    start: '19:00', end: '20:00' };
  const iv = gs.occurrenceIntervals_(s, toMs);
  const busy = {
    'Worship Hall': [
      { start: toMs('2027-01-12', '18:00'), end: toMs('2027-01-12', '19:00') }, // ends as ours starts
      { start: toMs('2027-01-19', '19:30'), end: toMs('2027-01-19', '22:00') }, // overlaps
    ],
    'Social Hall': [],
  };
  assert.deepEqual(arr(gs.roomConflicts_(iv, busy)), [{ room: 'Worship Hall', dates: ['2027-01-19'], total: 4 }]);
});

test('timeWindows_ covers the range in windows', function () {
  const day = 86400000;
  assert.deepEqual(arr(gs.timeWindows_(0, 130 * day, 56)), [[0, 56 * day], [56 * day, 112 * day], [112 * day, 130 * day]]);
  assert.deepEqual(arr(gs.timeWindows_(0, day, 56)), [[0, day]]);
});

test('roomOutcome_ follows Google\'s room rule', function () {
  assert.match(gs.roomOutcome_(1, 1), /turn it down/);
  assert.match(gs.roomOutcome_(1, 10), /that date only/);
  assert.match(gs.roomOutcome_(3, 10), /those dates only/);
  assert.match(gs.roomOutcome_(6, 10), /whole series/);
  assert.match(gs.roomOutcome_(9, 52), /whole series/);
});

test('previewText_: problems first, then schedule, dates, conflicts and flags', function () {
  const r = request({ kind: KIND.repeating, days: 'Sunday', freq: FREQ.monthly, weeks: 'First, Third',
    firstMeeting: '2027-01-03', meetingStart: '10:00', meetingEnd: '11:30', repeatLength: LENGTH.until, lastMeeting: '2027-03-31', setupTime: 'Yes' });
  const text = gs.previewText_(r, [{ room: 'Social Hall', dates: ['2027-02-07'], total: 6 }], []);
  assert.equal(text, [
    'The first and third Sunday of each month, 10:00 AM - 11:30 AM',
    '6 dates: Sun, Jan 3, Sun, Jan 17, Sun, Feb 7, Sun, Feb 21, Sun, Mar 7, Sun, Mar 21',
    '⚠ Social Hall is already booked on Sun, Feb 7. If approved, the room will turn down that date only.',
    '⚠ Asked for extra time to set up or clean up. Contact them to arrange it.',
  ].join('\n'));

  const bad = request({ kind: KIND.single, date: '2027-01-15', start: '20:00', end: '19:00' });
  assert.equal(gs.previewText_(bad, [], ['Social Hall']),
    '✖ The end time is not after the start time.\n⚠ Could not check whether Social Hall is free.');
});

test('previewText_: an all-day event spanning a booked day is one booking', function () {
  const r = request({ kind: KIND.allday, firstDay: '2027-02-06', multiDay: MULTI.yes, lastDay: '2027-02-07' });
  const text = gs.previewText_(r, [{ room: 'Social Hall', dates: ['2027-02-07'], total: 2 }], []);
  assert.match(text, /^All day, Sat, Feb 6, 2027 through Sun, Feb 7, 2027\n/);
  assert.match(text, /the room will turn it down\.$/);
});

test('submissionId_ is short and dated', function () {
  assert.equal(gs.submissionId_('2026-12-05', '3f9a1c2e-aaaa-bbbb'), 'R261205-3F9A');
});

test('readIntakeRows_ takes dates and times as shown, so the spreadsheet timezone cannot shift them', function () {
  // 7:00 PM on 2/19/2027 as a spreadsheet working in GMT returns it.
  const row = [new Date('2026-12-22T23:32:59Z'), new Date('2027-02-19T00:00:00Z'), new Date('1899-12-30T19:00:00Z'), 'Music', new Date('2027-02-19T00:00:00Z')];
  const shown = ['12/22/2026 23:32:59', '2/19/2027', '7:00:00 PM', 'Music', 'Friday'];
  const range = { getValues: function () { return [row]; }, getDisplayValues: function () { return [shown]; } };
  const ctx = { width: 5, col: { timestamp: 0 }, sheet: { getRange: function () { return range; } } };
  const out = gs.readIntakeRows_(ctx, 2, 1)[0];
  assert.equal(out[0], row[0]);
  assert.equal(gs.parseDateValue_(out[1], noFormat), '2027-02-19');
  assert.equal(gs.parseTimeValue_(out[2], noFormat), '19:00');
  assert.equal(out[3], 'Music');
  assert.equal(out[4], row[4]); // shown in a form we can't read: keep the value
});

test('an announcement needs dates, channels and a title, but no room or audience', function () {
  const base = { kind: KIND.announcement, name: 'Volunteers needed', announceFirst: '1/2/2027', announceLast: '1/31/2027',
    announceWhere: 'Friday Flash (email newsletter), Sunday service announcements', rooms: '', audience: '', setupTime: '' };
  const r = request(base);
  assert.deepEqual(arr(r.errors), []);
  assert.deepEqual(arr(r.warnings), []);
  assert.equal(r.audience, 'announcement');
  assert.deepEqual(arr(r.tags), ['flash', 'sunday']);
  assert.equal(gs.previewText_(r, [], []), 'Announcement only, no event. Runs Sat, Jan 2, 2027 through Sun, Jan 31, 2027' +
    ' in: Friday Flash (email newsletter), Sunday service announcements');
  const bad = request(Object.assign({}, base, { announceLast: '1/1/2027', announceWhere: '' }));
  assert.match(bad.errors.join(' '), /before the first day.*Where to announce/);
  assert.match(request(Object.assign({}, base, { announceLast: '' })).errors.join(' '), /Missing the last day/);
});
