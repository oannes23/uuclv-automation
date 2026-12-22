'use strict';
// Pure planning for scripts/import-events.js: backups + old answers -> steps.

const ROOM_NAMES = {
  'worship hall': 'Worship Hall', 'social hall': 'Social Hall', 'library': 'Library',
  'multigenerational area': 'Multigen Area', 'multigen area': 'Multigen Area', 'parking lot': 'Parking Lot',
};
const TAGS = [['friday flash', 'flash'], ['sunday', 'sunday'], ['social', 'social']];

const norm = function (s) { return String(s || '').toLowerCase().replace(/\s+/g, ' ').trim(); };
const bareId = function (id) { return String(id || '').replace(/@google\.com$/, ''); };
const when = function (p) { return (p && (p.dateTime || p.date)) || ''; };

function roomsFromLocation(location) {
  const rooms = [];
  const other = [];
  String(location || '').split(',').map(function (x) { return x.trim(); }).filter(Boolean).forEach(function (x) {
    const r = ROOM_NAMES[norm(x)];
    if (r) rooms.push(r); else other.push(x);
  });
  return { rooms: rooms, other: other };
}

function tagsFromAnswer(answer) {
  const s = norm(answer);
  return TAGS.filter(function (t) { return s.includes(t[0]); }).map(function (t) { return t[1]; });
}

/** Masters and one-offs with something still to come. Changed dates of a series follow their master. */
function isUpcoming(ev, now) {
  if (ev.status === 'cancelled' || ev.recurringEventId) return false;
  if (!ev.recurrence) return Date.parse(when(ev.end)) > now;
  const m = /UNTIL=(\d{4})(\d\d)(\d\d)/.exec(ev.recurrence.join(';'));
  return !m || Date.parse(m[1] + '-' + m[2] + '-' + m[3] + 'T23:59:59-08:00') > now;
}

/**
 * cals: { public, member, building } event lists. answers: [{ websiteId, buildingId, name, advertise }].
 * overrides: { skip: [name], remove: [name], replace: { name: { start, end, recurrence, location } } }.
 * Returns { steps, notes }. Series come first, so they keep their rooms when a one-off overlaps.
 */
function makePlan(cals, answers, overrides, now) {
  const steps = [];
  const notes = [];
  const listed = {};
  const inList = function (list, name) { return (list || []).some(function (x) { return norm(x) === norm(name); }); };

  ['public', 'member'].forEach(function (calendar) {
    cals[calendar].filter(function (ev) { return isUpcoming(ev, now); }).forEach(function (ev) {
      listed[norm(ev.summary)] = true;
      const base = { key: calendar + '-' + ev.id, calendar: calendar, eventId: ev.id, expectUpdated: ev.updated,
        name: ev.summary, start: when(ev.start), series: !!ev.recurrence };
      if (inList(overrides.remove, ev.summary)) { steps.push(Object.assign(base, { op: 'remove' })); return; }
      const loc = roomsFromLocation(ev.location);
      if (loc.rooms.length && loc.other.length) notes.push(ev.summary + ': part of the location is not a room: ' + loc.other.join(', '));
      let match = answers.filter(function (a) { return bareId(a.websiteId) === ev.id; });
      if (!match.length) {
        match = answers.filter(function (a) { return norm(a.name) === norm(ev.summary); });
        notes.push(ev.summary + ' (' + when(ev.start).slice(0, 10) + '): no exact form response; ' +
          (match.length ? 'advertising taken from the response with the same name.' : 'no advertising tags.'));
      }
      const tags = match.length ? tagsFromAnswer(match[match.length - 1].advertise) : [];
      if (!loc.rooms.length && !tags.length) return;
      steps.push(Object.assign(base, { op: 'update', rooms: loc.rooms, tags: tags }));
    });
  });

  cals.building.filter(function (ev) { return isUpcoming(ev, now); }).forEach(function (ev) {
    if (listed[norm(ev.summary)] || inList(overrides.skip, ev.summary)) return;
    const o = Object.assign({}, ev, (overrides.replace || {})[ev.summary]);
    const loc = roomsFromLocation(o.location);
    if (!loc.rooms.length) notes.push(ev.summary + ': no room recognized in "' + (o.location || '') + '".');
    const resource = { summary: o.summary, description: o.description || '', location: o.location || '', start: o.start, end: o.end };
    if (o.recurrence) resource.recurrence = o.recurrence;
    steps.push({ key: 'private-' + ev.id, op: 'create', calendar: 'private', name: o.summary, start: when(o.start),
      series: !!o.recurrence, resource: resource, rooms: loc.rooms, tags: [] });
  });

  const rank = function (s) { return s.op === 'remove' ? 2 : s.series ? 0 : 1; };
  steps.sort(function (a, b) { return rank(a) - rank(b) || (a.start < b.start ? -1 : a.start > b.start ? 1 : 0); });
  return { steps: steps, notes: notes };
}

function describeStep(s) {
  const verb = { update: 'UPDATE', create: 'CREATE', remove: 'DELETE' }[s.op];
  const rule = s.resource && s.resource.recurrence ? ' ' + s.resource.recurrence.join(' ') : '';
  return [verb, s.calendar.padEnd(7), (s.series ? 'series from ' : '') + s.start.slice(0, 16), s.name.trim() + rule,
    (s.rooms || []).join(' + ') || '-', (s.tags || []).map(function (t) { return '#' + t; }).join(' ') || '-'].join(' | ');
}

module.exports = { makePlan: makePlan, describeStep: describeStep, roomsFromLocation: roomsFromLocation, tagsFromAnswer: tagsFromAnswer, isUpcoming: isUpcoming };
