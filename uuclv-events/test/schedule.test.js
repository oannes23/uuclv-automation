'use strict';
// Expected dates below were checked against `cal 2027`, not derived from the code.
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); }; // copy out of the vm realm

function repeating(over) {
  return Object.assign({ kind: 'repeating', freq: 'weekly', days: [], weeks: [],
    first: '2027-01-04', until: '2027-01-31', start: '19:00', end: '20:30' }, over);
}

test('date arithmetic: addDays_ across month and year ends, weekdayOf_', function () {
  assert.equal(gs.addDays_('2026-12-31', 1), '2027-01-01');
  assert.equal(gs.addDays_('2027-03-01', -1), '2027-02-28');
  assert.equal(gs.weekdayOf_('2027-01-03'), 0); // Sunday
  assert.equal(gs.weekdayOf_('2027-01-01'), 5); // Friday
});

test('addMonths_ clamps to month length, including leap years', function () {
  assert.equal(gs.addMonths_('2027-01-31', 1), '2027-02-28');
  assert.equal(gs.addMonths_('2028-02-29', 12), '2029-02-28');
  assert.equal(gs.addMonths_('2027-11-15', 3), '2028-02-15');
});

test('nthWeekdayOfMonth_: first, third, fifth and last', function () {
  assert.equal(gs.nthWeekdayOfMonth_(2027, 2, 0, 1), '2027-02-07');
  assert.equal(gs.nthWeekdayOfMonth_(2027, 2, 0, 3), '2027-02-21');
  assert.equal(gs.nthWeekdayOfMonth_(2027, 2, 0, -1), '2027-02-28');
  assert.equal(gs.nthWeekdayOfMonth_(2027, 2, 0, 5), null);
  assert.equal(gs.nthWeekdayOfMonth_(2027, 5, 0, 5), '2027-05-30');
  assert.equal(gs.nthWeekdayOfMonth_(2027, 1, 5, 1), '2027-01-01'); // month starting on the weekday
});

test('weekly: every Monday and Wednesday in January 2027', function () {
  assert.deepEqual(arr(gs.scheduleDates_(repeating({ days: [1, 3] }))),
    ['2027-01-04', '2027-01-06', '2027-01-11', '2027-01-13', '2027-01-18', '2027-01-20', '2027-01-25', '2027-01-27']);
});

test('biweekly: anchored on the week of the first matching date, weeks starting Sunday', function () {
  assert.deepEqual(arr(gs.scheduleDates_(repeating({ freq: 'biweekly', days: [1, 3] }))),
    ['2027-01-04', '2027-01-06', '2027-01-18', '2027-01-20']);
  // Starting mid-week: Wed Jan 6 anchors the week of Sun Jan 3, so Mon Jan 4 is excluded.
  assert.deepEqual(arr(gs.scheduleDates_(repeating({ freq: 'biweekly', days: [1, 3], first: '2027-01-06', until: '2027-02-05' }))),
    ['2027-01-06', '2027-01-18', '2027-01-20', '2027-02-01', '2027-02-03']);
});

test('monthly: first and third Sunday, January to March 2027', function () {
  assert.deepEqual(arr(gs.scheduleDates_(repeating({ freq: 'monthly', days: [0], weeks: [1, 3], first: '2027-01-01', until: '2027-03-31' }))),
    ['2027-01-03', '2027-01-17', '2027-02-07', '2027-02-21', '2027-03-07', '2027-03-21']);
});

test('monthly: fifth and last coincide without duplicates; months lacking a fifth are skipped', function () {
  assert.deepEqual(arr(gs.scheduleDates_(repeating({ freq: 'monthly', days: [0], weeks: [5, -1], first: '2027-02-01', until: '2027-05-31' }))),
    ['2027-02-28', '2027-03-28', '2027-04-25', '2027-05-30']);
});

test('monthly: dates before the first date are excluded', function () {
  const dates = gs.scheduleDates_(repeating({ freq: 'monthly', days: [0], weeks: [1, 3], first: '2027-01-10', until: '2027-02-28' }));
  assert.deepEqual(arr(dates), ['2027-01-17', '2027-02-07', '2027-02-21']);
});

test('single and all-day dates', function () {
  assert.deepEqual(arr(gs.scheduleDates_({ kind: 'single', date: '2027-01-04' })), ['2027-01-04']);
  assert.deepEqual(arr(gs.scheduleDates_({ kind: 'allday', first: '2027-01-29', last: '2027-02-01' })),
    ['2027-01-29', '2027-01-30', '2027-01-31', '2027-02-01']);
});

test('capUntil_: blank means 12 months less a day; later dates are shortened', function () {
  assert.deepEqual(arr(gs.capUntil_('2027-01-04', '')), { until: '2028-01-03', capped: false });
  assert.deepEqual(arr(gs.capUntil_('2027-01-04', '2027-06-30')), { until: '2027-06-30', capped: false });
  assert.deepEqual(arr(gs.capUntil_('2027-01-04', '2029-01-01')), { until: '2028-01-03', capped: true });
});

test('rruleFor_: weekly, biweekly and monthly rules', function () {
  assert.equal(gs.rruleFor_(repeating({ days: [1, 3] })),
    'RRULE:FREQ=WEEKLY;WKST=SU;BYDAY=MO,WE;UNTIL=20270201T065959Z');
  assert.equal(gs.rruleFor_(repeating({ freq: 'biweekly', days: [2] })),
    'RRULE:FREQ=WEEKLY;INTERVAL=2;WKST=SU;BYDAY=TU;UNTIL=20270201T065959Z');
  assert.equal(gs.rruleFor_(repeating({ freq: 'monthly', days: [0], weeks: [1, 3], until: '2027-12-31' })),
    'RRULE:FREQ=MONTHLY;WKST=SU;BYDAY=1SU,3SU;UNTIL=20280101T065959Z');
  assert.equal(gs.rruleFor_(repeating({ freq: 'monthly', days: [4], weeks: [-1] })),
    'RRULE:FREQ=MONTHLY;WKST=SU;BYDAY=-1TH;UNTIL=20270201T065959Z');
  assert.equal(gs.rruleFor_({ kind: 'single', date: '2027-01-04' }), null);
});

test('parseTimeValue_ accepts typed times and common written forms', function () {
  const fmt = function (d, pattern) { assert.equal(pattern, 'HH:mm'); return '19:05'; };
  assert.equal(gs.parseTimeValue_(new Date(), fmt), '19:05');
  const cases = { '7:00 PM': '19:00', '7pm': '19:00', '7:30 p.m.': '19:30', '12:00 AM': '00:00',
    '12:15 pm': '12:15', '19:00': '19:00', '19:00:00': '19:00', '09:45': '09:45' };
  Object.keys(cases).forEach(function (k) { assert.equal(gs.parseTimeValue_(k, fmt), cases[k], k); });
  ['7', '13 pm', '25:00', '7:75 pm', 'noon', ''].forEach(function (k) {
    assert.equal(gs.parseTimeValue_(k, fmt), null, k);
  });
});

test('parseDateValue_ accepts typed dates, ISO and US formats, rejects impossible dates', function () {
  const fmt = function (d, pattern) { assert.equal(pattern, 'yyyy-MM-dd'); return '2027-01-04'; };
  assert.equal(gs.parseDateValue_(new Date(), fmt), '2027-01-04');
  assert.equal(gs.parseDateValue_('2027-1-4', fmt), '2027-01-04');
  assert.equal(gs.parseDateValue_('12/14/2026', fmt), '2026-12-14');
  assert.equal(gs.parseDateValue_('2027-02-30', fmt), null);
  assert.equal(gs.parseDateValue_('', fmt), null);
  assert.equal(gs.parseDateValue_(null, fmt), null);
});

test('parseDays_ and parseWeeks_ read checkbox answers', function () {
  assert.deepEqual(arr(gs.parseDays_('Monday, Wednesday')), [1, 3]);
  assert.deepEqual(arr(gs.parseDays_('Sunday')), [0]);
  assert.deepEqual(arr(gs.parseWeeks_('First, Third, Last')), [1, 3, -1]);
  assert.deepEqual(arr(gs.parseWeeks_('')), []);
});

test('validateSchedule_: single event errors and warnings', function () {
  const ok = gs.validateSchedule_({ kind: 'single', date: '2027-01-04', start: '19:00', end: '20:00' }, '2026-12-05');
  assert.deepEqual(arr(ok), { errors: [], warnings: [] });
  const bad = gs.validateSchedule_({ kind: 'single', date: '2026-11-01', start: '20:00', end: '19:00' }, '2026-12-05');
  assert.deepEqual(arr(bad.errors), ['The end time is not after the start time.']);
  assert.deepEqual(arr(bad.warnings), ['This date has already passed.']);
  const missing = gs.validateSchedule_({ kind: 'single', date: null, start: null, end: null }, '2026-12-05');
  assert.equal(missing.errors.length, 3);
});

test('validateSchedule_: all-day and repeating errors', function () {
  assert.deepEqual(arr(gs.validateSchedule_({ kind: 'allday', first: '2027-01-10', last: '2027-01-08' }, '2026-12-05').errors),
    ['The last day is before the first day.']);
  const noDays = gs.validateSchedule_(repeating({ freq: 'monthly', days: [], weeks: [] }), '2026-12-05');
  assert.deepEqual(arr(noDays.errors), ['No day of the week was chosen.', 'No week of the month was chosen.']);
  const capped = gs.validateSchedule_(repeating({ days: [1], capped: true }), '2026-12-05');
  assert.equal(capped.errors.length, 0);
  assert.match(capped.warnings[0], /shortened to Sun, Jan 31, 2027\./);
  const noMatch = gs.validateSchedule_(repeating({ days: [1], first: '2027-01-05', until: '2027-01-10' }), '2026-12-05');
  assert.deepEqual(arr(noMatch.errors), ['No dates match this pattern between the first and last date.']);
});

test('describeSchedule_ reads naturally', function () {
  assert.equal(gs.describeSchedule_(repeating({ freq: 'monthly', days: [0], weeks: [1, 3], start: '10:00', end: '11:30' })),
    'The first and third Sunday of each month, 10:00 AM - 11:30 AM');
  assert.equal(gs.describeSchedule_(repeating({ freq: 'biweekly', days: [1, 3] })),
    'Every other week on Monday and Wednesday, 7:00 PM - 8:30 PM');
  assert.equal(gs.describeSchedule_({ kind: 'single', date: '2027-01-04', start: '12:00', end: '13:00' }),
    'Mon, Jan 4, 2027, 12:00 PM - 1:00 PM');
  assert.equal(gs.describeSchedule_({ kind: 'allday', first: '2027-01-29', last: '2027-01-31' }),
    'All day, Fri, Jan 29, 2027 through Sun, Jan 31, 2027');
  assert.equal(gs.describeSchedule_({ kind: 'allday', first: '2027-01-29', last: null }),
    'All day, Fri, Jan 29, 2027');
});

test('previewDates_ shows the first few dates and how many more', function () {
  const dates = gs.scheduleDates_(repeating({ days: [1, 3] }));
  assert.equal(gs.previewDates_(dates, 3), 'Mon, Jan 4, Wed, Jan 6, Mon, Jan 11 (+5 more, through Wed, Jan 27, 2027)');
  assert.equal(gs.previewDates_(['2027-01-04']), 'Mon, Jan 4');
});
