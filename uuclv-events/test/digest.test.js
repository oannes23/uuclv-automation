'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const TUE = '2027-01-05';
const ROOMS = ['Social Hall', 'Library'];
const names = function (list) { return arr(list).map(function (x) { return x.name; }); };

function entry(name, ymd, over) {
  return Object.assign({
    id: name + ymd, seriesId: '', calendar: 'member', name: name, description: 'About ' + name, tags: [], allDay: false,
    start: { ymd: ymd, hm: '18:00', ms: gs.ymdToMs_(ymd) }, end: { ymd: ymd, hm: '20:00', ms: gs.ymdToMs_(ymd) + 1 },
    where: '', rooms: [],
  }, over);
}
const booked = { where: 'Social Hall', rooms: [{ name: 'Social Hall', status: 'accepted' }] };
const model = function (entries, today, seen, pending) { return gs.digestModel_(entries, ROOMS, pending || [], today || TUE, seen || null); };

test('digestEnd_: Tuesday to Tuesday; Thursday ends at the same Tuesday', function () {
  assert.equal(gs.digestEnd_('2027-01-05'), '2027-01-12');
  assert.equal(gs.digestEnd_('2027-01-07'), '2027-01-12');
  assert.equal(gs.digestEnd_('2027-01-11'), '2027-01-12');
});

test('digestModel_: the week splits into in the building and not; later events are left out', function () {
  const m = model([entry('Potluck', TUE, booked), entry('BOT Meeting', '2027-01-06'), entry('Edge', '2027-01-12', booked),
    entry('Too late', '2027-01-13', booked), entry('Retreat', '2027-01-03', { allDay: true, end: { ymd: '2027-01-05' } })]);
  assert.deepEqual(names(m.inside), ['Potluck', 'Edge']);
  assert.deepEqual(names(m.outside), ['Retreat', 'BOT Meeting']);
  assert.equal(m.outside[0].day, TUE, 'an event under way is listed under today');
});

test('digestModel_: room trouble stays in the building list and is spelled out', function () {
  const m = model([entry('A', TUE, { rooms: [{ name: 'Library', status: 'declined' }] }), entry('B', TUE, { where: 'the library' })]);
  assert.match(m.inside[0].where, /Library \(⚠ said no/);
  assert.match(m.inside[1].where, /no room booked/);
});

test('digestModel_: announcements once per name, split at four weeks, never private', function () {
  const flash = { tags: ['flash', 'social'] };
  const m = model([entry('Choir', '2027-01-10', flash), entry('Choir', '2027-01-24', flash), entry('Far', '2027-03-01', flash),
    entry('Untagged', '2027-01-10'), entry('Secret', '2027-01-10', { tags: ['flash'], calendar: 'private' })]);
  assert.deepEqual(names(m.announcements), ['Choir']);
  assert.deepEqual(arr(m.announcements[0].channels), ['Flash', 'Social']);
  assert.deepEqual(names(m.later), ['Far']);
});

test('digestModel_: Thursday marks new, changed and removed, but not what simply passed', function () {
  const weekly = function (ymd) { return entry('Yoga', ymd, { seriesId: 'S', tags: ['flash'] }); };
  const seen = arr(model([entry('Past', '2027-01-06'), entry('Same', '2027-01-08'), entry('Moved', '2027-01-08'),
    entry('Gone', '2027-01-09'), weekly('2027-01-06'), weekly('2027-01-13')]).snapshot);
  const m = model([entry('Same', '2027-01-08'), entry('Moved', '2027-01-08', { where: 'Zoom' }), entry('Fresh', '2027-01-09'),
    weekly('2027-01-13')], '2027-01-07', seen);
  const marks = {};
  arr(m.outside).forEach(function (x) { marks[x.name] = x.mark; });
  assert.deepEqual(marks, { Same: '', Moved: 'CHANGED', Fresh: 'NEW' });
  assert.equal(m.announcements[0].mark, '', 'a series moving to its next date is not a change');
  assert.deepEqual(arr(m.removed), ['Gone']);
});

test('digestEmail_: escapes text, labels private events, lists pending requests', function () {
  const m = model([entry('<b>Bold</b>', TUE, Object.assign({ calendar: 'private' }, booked))], TUE, null, [{ name: 'Bake Sale', received: 'Mon, Jan 4' }]);
  const mail = gs.digestEmail_(m, 'UUCLV Events', 'http://sheet');
  assert.equal(mail.subject, 'UUCLV events and announcements, Tue, Jan 5 to Tue, Jan 12');
  assert.match(mail.html, /&lt;b&gt;Bold/);
  assert.match(mail.html, /private, do not announce/);
  assert.match(mail.html, /Bake Sale/);
  assert.doesNotMatch(mail.html, /Reminder|since Tuesday/);
  const again = gs.digestEmail_(model([], '2027-01-07', {}), 'STAGING – x', 'u');
  assert.match(again.subject, /^STAGING – Reminder/);
  assert.match(again.html, /Nothing has changed/);
});

test('digestProblems_: silent before the first digest, alerts after 6 days', function () {
  const now = Date.now();
  const days = function (n) { return arr(gs.digestProblems_(now - n * 86400000, now)).length; };
  assert.equal(arr(gs.digestProblems_(0, now)).length, 0);
  assert.equal(days(5), 0);
  assert.equal(days(7), 1);
});

test('digestModel_: announcements with no event come first, outside the week lists, until they end', function () {
  const ann = function (name, first, last, tags) {
    return entry(name, first, { calendar: 'announcement', tags: tags, allDay: true, end: { ymd: last } });
  };
  const all = [entry('Food Pantry', '2027-01-06', { tags: ['flash'] }), ann('Food Pantry', '2027-01-01', '2027-01-20', ['flash']),
    ann('Untagged', '2027-01-08', '2027-01-09', []), ann('Over', '2026-12-01', '2027-01-04', ['flash'])];
  const m = model(all);
  assert.deepEqual(names(m.outside), ['Food Pantry']);
  assert.deepEqual(names(m.announcements), ['Food Pantry', 'Untagged', 'Food Pantry']);
  assert.equal(m.announcements[0].when, 'No event. Run it through Wed, Jan 20.');
  assert.match(m.announcements[1].when, /from Fri, Jan 8 through Sat, Jan 9/);
  assert.match(m.announcements[1].channels[0], /no #flash/);
  const later = model(all.slice(0, 1), '2027-01-07', arr(m.snapshot));
  assert.ok(arr(later.removed).indexOf('Untagged') !== -1, 'a stopped announcement is reported');
});

test('the website never reads the announcements or private calendars', function () {
  assert.deepEqual(arr(gs.get('WEBSITE_CALENDARS_')).map(function (c) { return c.key; }), ['member', 'public']);
});
