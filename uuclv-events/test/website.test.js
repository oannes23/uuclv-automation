'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const MEMBER = { key: 'member', audience: 'Members and Friends' };
const PUBLIC = { key: 'public', audience: 'General Public' };
const ROOMS = { 'sh@resource': 'Social Hall', 'wh@resource': 'Worship Hall' };
const toMs = function (ymd, hm) { const h = hm.split(':').map(Number); return gs.ymdToMs_(ymd) + h[0] * 3600000 + h[1] * 60000; };

function timed(over) {
  return Object.assign({
    id: 'e1', status: 'confirmed', summary: 'Potluck', description: 'Bring a dish.\n\n#flash #social',
    start: { dateTime: '2027-01-15T18:00:00-08:00' }, end: { dateTime: '2027-01-15T20:00:00-08:00' },
    attendees: [{ email: 'sh@resource', resource: true, responseStatus: 'accepted' }],
  }, over);
}
const entry = function (ev, cal) { return gs.cacheEntry_(ev, cal || MEMBER, ROOMS, toMs); };

test('htmlToText_: plain text untouched; Calendar HTML becomes text', function () {
  assert.equal(gs.htmlToText_('Line one\nLine two & more'), 'Line one\nLine two & more');
  assert.equal(gs.htmlToText_('Join us!<br>Bring <b>food</b> &amp; drinks.<br><br><br>More: <a href="https://uuclv.org">our site</a>'),
    'Join us!\nBring food & drinks.\n\nMore: our site (https://uuclv.org)');
  assert.equal(gs.htmlToText_('<a href="https://x.org/a?b=1&amp;c=2">https://x.org/a?b=1&amp;c=2</a>'), 'https://x.org/a?b=1&c=2');
  assert.equal(gs.htmlToText_('<ul><li>One</li><li>Two</li></ul>'), '• One\n• Two');
});

test('cacheEntry_: a timed event with tags and an accepted room', function () {
  const e = arr(entry(timed()));
  assert.equal(e.name, 'Potluck');
  assert.equal(e.description, 'Bring a dish.');
  assert.deepEqual(e.tags, ['flash', 'social']);
  assert.deepEqual(e.start, { ymd: '2027-01-15', hm: '18:00', ms: Date.parse('2027-01-15T18:00:00-08:00') });
  assert.equal(e.where, 'Social Hall');
  assert.equal(e.audience, 'Members and Friends');
  assert.equal(e.allDay, false);
});

test('cacheEntry_: all-day end is the last day, not Google\'s exclusive end', function () {
  const e = arr(entry(timed({ start: { date: '2027-01-30' }, end: { date: '2027-02-02' }, attendees: [] })));
  assert.equal(e.allDay, true);
  assert.equal(e.start.ymd, '2027-01-30');
  assert.equal(e.end.ymd, '2027-02-01');
  assert.equal(e.start.hm, null);
});

test('cacheEntry_: rooms count only where they accepted; no rooms falls back to Location', function () {
  const declined = arr(entry(timed({ attendees: [
    { email: 'sh@resource', resource: true, responseStatus: 'declined' },
    { email: 'wh@resource', resource: true, responseStatus: 'accepted' },
    { email: 'person@x.org', responseStatus: 'accepted' },
  ] })));
  assert.equal(declined.where, 'Worship Hall');
  assert.deepEqual(declined.declinedRooms, ['Social Hall']);
  const offsite = arr(entry(timed({ attendees: undefined, location: 'Springs Preserve' })));
  assert.equal(offsite.where, 'Springs Preserve');
  const unknownRoom = arr(entry(timed({ attendees: [{ email: 'gym@resource', displayName: 'Gym', resource: true, responseStatus: 'accepted' }] })));
  assert.equal(unknownRoom.where, 'Gym');
});

test('cacheEntry_: cancelled occurrences are dropped; unknown tags reported', function () {
  assert.equal(entry(timed({ status: 'cancelled' })), null);
  assert.deepEqual(arr(entry(timed({ description: 'Hi #flsh' })).unknownTags), ['#flsh']);
});

function series(id, seriesId, ymd, cal, tags) {
  return entry(timed({ id: id, recurringEventId: seriesId, summary: id, description: (tags || []).map(function (t) { return '#' + t; }).join(' '),
    start: { dateTime: ymd + 'T18:00:00-08:00' }, end: { dateTime: ymd + 'T19:00:00-08:00' } }), cal);
}

test('viewEntries_: sorted, one entry per series (its next date), filtered and capped', function () {
  const entries = [
    series('weekly-3', 'weekly', '2027-01-19'),
    series('weekly-1', 'weekly', '2027-01-05'),
    series('oneoff', '', '2027-01-10', PUBLIC, ['flash']),
    series('weekly-2', 'weekly', '2027-01-12', MEMBER, ['flash']),
    series('monthly-1', 'monthly', '2027-01-07'),
  ];
  const ids = function (list) { return list.map(function (e) { return e.id; }); };
  assert.deepEqual(ids(gs.viewEntries_(entries, { limit: 20 })), ['weekly-1', 'monthly-1', 'oneoff']);
  assert.deepEqual(ids(gs.viewEntries_(entries, { calendar: 'public', limit: 20 })), ['oneoff']);
  // The series' next *tagged* date counts: weekly-2 is the first weekly meeting tagged #flash.
  assert.deepEqual(ids(gs.viewEntries_(entries, { tag: 'flash', limit: 20 })), ['oneoff', 'weekly-2']);
  assert.deepEqual(ids(gs.viewEntries_(entries, { limit: 2 })), ['weekly-1', 'monthly-1']);
});

test('feedRow_ fills only the columns the website uses, in events.js order', function () {
  const row = arr(gs.feedRow_(entry(timed())));
  const header = gs.get('FEED_HEADER_');
  assert.equal(row.length, header.length);
  assert.equal(row[header.indexOf('Event Name')], 'Potluck');
  assert.equal(row[header.indexOf('Description')], 'Bring a dish.');
  assert.equal(row[header.indexOf('Start')].hm, '18:00');
  assert.equal(row[header.indexOf('Building Spaces')], 'Social Hall');
  assert.equal(row[header.indexOf('Advertise Where')], 'Friday Flash (email newsletter), Social media (Facebook and Instagram)');
  assert.equal(row[header.indexOf('Approver')], '', 'no staff emails in the public feed');
});

test('events.js reads the columns the feed puts its data in', function () {
  const header = gs.get('FEED_HEADER_');
  // events.js: cellValue(r, 1) name, 2 description, 3 start, 4 end, 6 building spaces.
  assert.deepEqual([1, 2, 3, 4, 6].map(function (i) { return header[i]; }),
    ['Event Name', 'Description', 'Start', 'End', 'Building Spaces']);
});

test('websiteProblems_: unknown tags once per series, declined rooms per date', function () {
  const a = entry(timed({ id: 'a1', recurringEventId: 's', description: '#flsh' }));
  const b = entry(timed({ id: 'a2', recurringEventId: 's', description: '#flsh',
    start: { dateTime: '2027-01-22T18:00:00-08:00' }, end: { dateTime: '2027-01-22T20:00:00-08:00' },
    attendees: [{ email: 'sh@resource', resource: true, responseStatus: 'declined' }] }));
  assert.deepEqual(arr(gs.websiteProblems_([a, b])), [
    '"Potluck" (Fri, Jan 15, 2027 and later): #flsh is not a known tag. Use #flash, #sunday or #social.',
    '"Potluck" (Fri, Jan 22, 2027): Social Hall said no (already booked), so no room is shown for that date.',
  ]);
});

test('every view spec names a real calendar or tag', function () {
  const tags = gs.get('ADVERTISE_TAGS_').map(function (t) { return t.tag; });
  gs.get('VIEW_SPECS_').forEach(function (v) {
    if (v.calendar) assert.ok(['member', 'public'].indexOf(v.calendar) !== -1, v.tab);
    if (v.tag) assert.ok(tags.indexOf(v.tag) !== -1, v.tab);
    assert.ok(v.limit > 0, v.tab);
  });
});

test('withoutOldSystemLines_ drops what the old script added, and nothing else', function () {
  const f = gs.withoutOldSystemLines_;
  assert.equal(f('Description:\nMusic\n\nContact email: a@b.c\n\nTarget audience: General Public\n\nRepeats: Every Friday\n\nApproved by: x@y.z'), 'Music');
  assert.equal(f('Description:\nHi\nContact email: me@b.c is mine\nBring food\n\nContact email: a@b.c\n\nApproved by:\u00a0x@y.z'),
    'Hi\nContact email: me@b.c is mine\nBring food');
  assert.equal(f('Come along\n\nContact email: me@b.c'), 'Come along\n\nContact email: me@b.c');
  assert.equal(f(''), '');
});
