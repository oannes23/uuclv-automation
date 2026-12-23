'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const WH = { name: 'Worship Hall', email: 'wh@resource' };
const SH = { name: 'Social Hall', email: 'sh@resource' };

function req(over) {
  return Object.assign({
    name: 'Potluck', description: 'Bring a dish.', email: 'member@example.org',
    schedule: { kind: 'single', date: '2027-01-15', start: '18:00', end: '20:00' },
    rooms: [SH], audience: 'member', tags: ['flash'], setupTime: false, support: [], graphic: false,
    errors: [], warnings: [],
  }, over);
}
const META = { id: 'R261205-ABCD', approver: 'admin@uuclv.org' };

test('approverList_ splits on commas, spaces and semicolons, lowercased', function () {
  assert.deepEqual(arr(gs.approverList_('Admin@uuclv.org, james@uuclv.org;automation@uuclv.org ')),
    ['admin@uuclv.org', 'james@uuclv.org', 'automation@uuclv.org']);
  assert.deepEqual(arr(gs.approverList_('')), []);
});

test('eventResource_: single event with rooms, tags and metadata', function () {
  const ev = arr(gs.eventResource_(req(), META));
  assert.deepEqual(ev.start, { dateTime: '2027-01-15T18:00:00', timeZone: 'America/Los_Angeles' });
  assert.deepEqual(ev.end, { dateTime: '2027-01-15T20:00:00', timeZone: 'America/Los_Angeles' });
  assert.equal(ev.description, 'Bring a dish.\n\n#flash');
  assert.deepEqual(ev.attendees, [{ email: 'sh@resource', resource: true }]);
  assert.deepEqual(ev.extendedProperties.private, {
    uuclvSubmissionId: 'R261205-ABCD', uuclvApprovedBy: 'admin@uuclv.org',
    uuclvRequester: 'member@example.org', uuclvSetupTime: 'no',
  });
  assert.equal(ev.recurrence, undefined);
});

test('eventResource_: all-day end date is exclusive', function () {
  const ev = arr(gs.eventResource_(req({ schedule: { kind: 'allday', first: '2027-01-30', last: '2027-02-01' }, rooms: [] }), META));
  assert.deepEqual(ev.start, { date: '2027-01-30' });
  assert.deepEqual(ev.end, { date: '2027-02-02' });
  assert.deepEqual(ev.attendees, []);
});

test('eventResource_: a series starts on its first matching date, not the first date typed', function () {
  // First meeting typed as Fri Jan 1 2027, but the rule is the third Friday: Jan 15.
  const s = { kind: 'repeating', freq: 'monthly', days: [5], weeks: [3], first: '2027-01-01', until: '2027-06-30',
    start: '18:00', end: '22:00' };
  const ev = arr(gs.eventResource_(req({ schedule: s }), META));
  assert.equal(ev.start.dateTime, '2027-01-15T18:00:00');
  assert.deepEqual(ev.recurrence, ['RRULE:FREQ=MONTHLY;WKST=SU;BYDAY=3FR;UNTIL=20270701T065959Z']);
});

test('roomsStillDeciding_ only looks at rooms', function () {
  const rooms = [SH];
  assert.equal(gs.roomsStillDeciding_([{ email: 'SH@resource', responseStatus: 'needsAction' }], rooms), true);
  assert.equal(gs.roomsStillDeciding_([{ email: 'sh@resource', responseStatus: 'accepted' },
    { email: 'person@x', responseStatus: 'needsAction' }], rooms), false);
  assert.equal(gs.roomsStillDeciding_(undefined, rooms), false);
});

test('roomOutcomes_ tallies answers per room across occurrences, in date order', function () {
  const occ = [
    { date: '2027-02-19', attendees: [{ email: 'sh@resource', responseStatus: 'accepted' }, { email: 'wh@resource', responseStatus: 'declined' }] },
    { date: '2027-01-15', attendees: [{ email: 'sh@resource', responseStatus: 'declined' }, { email: 'wh@resource', responseStatus: 'declined' }] },
    { date: '2027-03-19', attendees: [{ email: 'sh@resource', responseStatus: 'needsAction' }] }, // WH removed by hand
  ];
  assert.deepEqual(arr(gs.roomOutcomes_(occ, [SH, WH])), [
    { room: 'Social Hall', declined: ['2027-01-15'], waiting: ['2027-03-19'], total: 3 },
    { room: 'Worship Hall', declined: ['2027-01-15', '2027-02-19'], waiting: [], total: 2 },
  ]);
});

test('roomOutcomeNotes_ covers booked, partly declined, fully declined and waiting', function () {
  const notes = arr(gs.roomOutcomeNotes_([
    { room: 'A', declined: [], waiting: [], total: 3 },
    { room: 'B', declined: ['2027-01-15'], waiting: [], total: 3 },
    { room: 'C', declined: ['2027-01-15'], waiting: [], total: 1 },
    { room: 'D', declined: [], waiting: ['2027-01-15'], total: 1 },
  ]));
  assert.deepEqual(notes, [
    'Booked A.',
    '⚠ B turned down Fri, Jan 15 (already booked). Its other dates are booked.',
    '⚠ C turned this down (already booked). The event is on the calendar without that room.',
    'D had not answered yet. Check the event in Google Calendar.',
  ]);
});

test('approvalEmail_: plain summary, declined dates and setup time explained', function () {
  const s = { kind: 'repeating', freq: 'monthly', days: [5], weeks: [3], first: '2027-01-01', until: '2027-03-31',
    start: '18:00', end: '22:00' };
  const mail = gs.approvalEmail_(req({ schedule: s, setupTime: true }),
    [{ room: 'Social Hall', declined: ['2027-01-15'], waiting: [], total: 3 }]);
  assert.equal(mail.subject, 'Approved: Potluck');
  assert.equal(mail.body, [
    'Hello,', '', 'Your event request has been approved and is on the church calendar:', '',
    'Potluck', 'The third Friday of each month, 6:00 PM - 10:00 PM',
    '3 dates: Fri, Jan 15, Fri, Feb 19, Fri, Mar 19',
    'Room: Social Hall', '',
    'Please note: the Social Hall is already booked on Fri, Jan 15.',
    'The church office will contact you about this.', '',
    'You asked for extra time to set up or clean up. The church office will contact you to arrange it.', '',
    'To change or cancel your event, or to skip a date, reply to this email or write to admin@uuclv.org.', '',
    'UUCLV Church Office',
  ].join('\n'));
});

test('approvalEmail_: off-site single event is short', function () {
  const body = gs.approvalEmail_(req({ rooms: [] }), []).body;
  assert.match(body, /Fri, Jan 15, 2027, 6:00 PM - 8:00 PM\nRoom: none \(off-site or online\)\n\nTo change/);
});

test('the shipped TRIGGER_SPECS_ include the intake and approval handlers', function () {
  const handlers = gs.get('TRIGGER_SPECS_').map(function (t) { return t.handler + ':' + t.type; });
  assert.ok(handlers.indexOf('onIntakeSubmit:formSubmit') !== -1);
  assert.ok(handlers.indexOf('onSpreadsheetEdit:edit') !== -1);
  assert.ok(handlers.indexOf('rebuildEventCache:everyMinutes') !== -1);
});

test('an approved announcement: free all-day item with tags, and its own email', function () {
  const r = req({ isAnnouncement: true, audience: 'announcement', rooms: [], tags: ['sunday'],
    schedule: { kind: 'allday', first: '2027-01-02', last: '2027-01-31' } });
  const ev = arr(gs.eventResource_(r, META));
  assert.equal(ev.transparency, 'transparent');
  assert.deepEqual(ev.end, { date: '2027-02-01' });
  assert.match(ev.description, /#sunday$/);
  const mail = gs.approvalEmail_(r, []);
  assert.match(mail.body, /Your announcement has been approved/);
  assert.doesNotMatch(mail.body, /Room|event request/);
});
