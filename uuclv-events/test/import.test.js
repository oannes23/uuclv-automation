'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');
const P = require('../scripts/import-plan');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const NOW = Date.parse('2026-12-22T12:00:00-08:00');
const ev = function (id, summary, date, over) {
  return Object.assign({ id: id, summary: summary, status: 'confirmed', updated: 'u-' + id, location: 'Social Hall',
    start: { dateTime: date + 'T18:00:00-08:00' }, end: { dateTime: date + 'T20:00:00-08:00' } }, over);
};
const plan = function (cals, answers, overrides) {
  return P.makePlan(Object.assign({ public: [], member: [], building: [] }, cals), answers || [], overrides || {}, NOW);
};

test('roomsFromLocation maps old names, and separates text that is not a room', function () {
  assert.deepEqual(P.roomsFromLocation('Library, Multigenerational Area'), { rooms: ['Library', 'Multigen Area'], other: [] });
  assert.deepEqual(P.roomsFromLocation('Desert Park'), { rooms: [], other: ['Desert Park'] });
  assert.deepEqual(P.roomsFromLocation(undefined), { rooms: [], other: [] });
});

test('isUpcoming: past, ended, cancelled and per-date items are left out', function () {
  assert.equal(P.isUpcoming(ev('a', 'x', '2026-12-21'), NOW), false);
  assert.equal(P.isUpcoming(ev('a', 'x', '2026-12-24'), NOW), true);
  assert.equal(P.isUpcoming(ev('a', 'x', '2026-01-02', { recurrence: ['RRULE:FREQ=WEEKLY'] }), NOW), true);
  assert.equal(P.isUpcoming(ev('a', 'x', '2026-01-02', { recurrence: ['RRULE:FREQ=WEEKLY;UNTIL=20260801T065959Z'] }), NOW), false);
  assert.equal(P.isUpcoming(ev('a', 'x', '2027-02-05', { recurringEventId: 'm' }), NOW), false);
  assert.equal(P.isUpcoming(ev('a', 'x', '2027-02-05', { status: 'cancelled' }), NOW), false);
});

test('makePlan: tags by event ID, then by name; series before one-offs; deletions last', function () {
  const r = plan({
    public: [ev('end', 'END', '2027-05-23'), ev('one', 'Show', '2026-12-30')],
    member: [ev('split', 'Game Night', '2026-08-21', { recurrence: ['RRULE:FREQ=MONTHLY;BYDAY=3FR'] })],
  }, [
    { name: 'Show', advertise: 'Social Media', websiteId: 'other@google.com' },
    { name: 'Renamed', advertise: 'Friday Flash, Sunday Worship Announcements', websiteId: 'one@google.com' },
    { name: 'game night ', advertise: 'Friday Flash', websiteId: 'old@google.com' },
  ], { remove: ['END'] });
  assert.deepEqual(r.steps.map(function (s) { return [s.op, s.eventId, s.tags]; }), [
    ['update', 'split', ['flash']], ['update', 'one', ['flash', 'sunday']], ['remove', 'end', undefined]]);
  assert.equal(r.notes.length, 1);
});

test('makePlan: building-only events become private, with overrides; listed ones are not copied', function () {
  const r = plan({
    public: [ev('p', 'Show', '2027-01-02')],
    building: [ev('b1', 'Show ', '2027-01-02'), ev('b2', 'Troop', '2026-01-04', { recurrence: ['RRULE:old'] }), ev('b3', 'Skip me', '2027-01-03')],
  }, [], { skip: ['Skip me'], replace: { Troop: { recurrence: ['RRULE:new'] } } });
  const creates = r.steps.filter(function (s) { return s.op === 'create'; });
  assert.equal(creates.length, 1);
  assert.deepEqual([creates[0].calendar, creates[0].rooms, creates[0].resource.recurrence], ['private', ['Social Hall'], ['RRULE:new']]);
});

test('importPatch_ keeps guests and text, adds only what is missing', function () {
  const p = arr(gs.importPatch_(
    { summary: 'x', description: 'Hi<br>#flash', attendees: [{ email: 'SH@r', resource: true }], extendedProperties: { private: { a: '1' } } },
    { key: 'k', tags: ['flash', 'social'] }, [{ name: 'Social Hall', email: 'sh@r' }, { name: 'Library', email: 'lib@r' }]));
  assert.equal(p.description, 'Hi<br>#flash\n\n#social');
  assert.deepEqual(p.attendees.map(function (a) { return a.email; }), ['SH@r', 'lib@r']);
  assert.deepEqual(p.extendedProperties.private, { a: '1', uuclvImportKey: 'k' });
});

test('importRooms_ refuses a room the Rooms tab does not have', function () {
  assert.throws(function () { gs.importRooms_(['Attic'], [{ name: 'Library', email: 'l' }]); }, /Attic/);
});
