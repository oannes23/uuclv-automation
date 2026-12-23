'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const ROOMS = ['Worship Hall', 'Social Hall', 'Library', 'Multigen Area', 'Parking Lot'];

test('the shipped form spec is structurally valid', function () {
  assert.deepEqual(arr(gs.validateFormSpec_(gs.formSpec_(ROOMS))), []);
});

test('every question title in Q_ appears exactly once in the form', function () {
  const titles = [];
  gs.formSpec_(ROOMS).pages.forEach(function (p) { p.items.forEach(function (i) { titles.push(i.title); }); });
  const q = gs.get('Q_');
  Object.keys(q).forEach(function (k) {
    assert.equal(titles.filter(function (t) { return t === q[k]; }).length, 1, k);
  });
  assert.equal(titles.length, Object.keys(q).length, 'every form question has a Q_ key');
});

test('kind answers branch to the right pages, and each branch ends at the common page', function () {
  const spec = gs.formSpec_(ROOMS);
  const byId = {};
  spec.pages.forEach(function (p) { byId[p.id] = p; });
  const kind = byId.main.items.filter(function (i) { return i.title === gs.get('Q_').kind; })[0];
  assert.deepEqual(arr(kind.choices.map(function (c) { return c.goTo; })), ['single', 'allday', 'repeat', 'announcement']);
  const goTos = function (page) {
    return arr([].concat.apply([], page.items.map(function (i) {
      return (i.choices || []).map(function (c) { return c.goTo; }).filter(Boolean);
    })));
  };
  assert.equal(byId.single.next, 'common');
  assert.deepEqual(goTos(byId.allday), ['alldayLast', 'common']);
  assert.equal(byId.alldayLast.next, 'common');
  assert.deepEqual(goTos(byId.times), ['common', 'repeatUntil']);
  // repeat -> (times | monthly -> times) -> (common | repeatUntil -> common), by page order
  const order = spec.pages.map(function (p) { return p.id; });
  assert.deepEqual(arr(order), ['main', 'single', 'allday', 'alldayLast', 'repeat', 'monthly', 'times', 'repeatUntil', 'common', 'announcement']);
  assert.equal(byId.common.next, 'submit', 'events never reach the announcement page');
});

test('answers the form produces are understood by the schedule and tag parsers', function () {
  const spec = gs.formSpec_(ROOMS);
  const item = function (title) {
    let found;
    spec.pages.forEach(function (p) { p.items.forEach(function (i) { if (i.title === title) found = i; }); });
    return found;
  };
  const q = gs.get('Q_');
  assert.deepEqual(arr(gs.parseDays_(item(q.days).options.join(', '))), [0, 1, 2, 3, 4, 5, 6]);
  assert.deepEqual(arr(gs.parseWeeks_(item(q.weeks).options.join(', '))), [1, 2, 3, 4, 5, -1]);
  assert.deepEqual(arr(gs.tagsFromAdvertiseAnswer_(item(q.advertise).options.join(', '))), ['flash', 'sunday', 'social']);
});

test('room names come from the Rooms tab, plus a no-room option', function () {
  const spec = gs.formSpec_(['STAGING Worship Hall']);
  const rooms = spec.pages.filter(function (p) { return p.id === 'common'; })[0].items[0];
  assert.deepEqual(arr(rooms.options), ['STAGING Worship Hall', gs.get('NO_ROOM_ANSWER_')]);
});

test('validateFormSpec_ catches broken specs', function () {
  const spec = gs.formSpec_(['Hall, East']);
  spec.pages[1].next = 'nowhere';
  spec.pages[0].items.push({ type: 'text', title: 'Event name' });
  spec.pages[0].items.push({ type: 'text', title: 'Approval' });
  const errors = arr(gs.validateFormSpec_(spec));
  assert.ok(errors.some(function (e) { return /next page "nowhere"/.test(e); }));
  assert.ok(errors.some(function (e) { return /Duplicate question title: "Event name"/.test(e); }));
  assert.ok(errors.some(function (e) { return /"Hall, East" contains a comma/.test(e); }));
  assert.ok(errors.some(function (e) { return /collides with a script-owned Intake column/.test(e); }));
});

test('no date question is optional (Safari shows today in an empty date box)', function () {
  gs.formSpec_(ROOMS).pages.forEach(function (p) {
    p.items.forEach(function (i) { if (i.type === 'date') assert.equal(i.required, true, i.title); });
  });
});

/** The spec as a live form's item list, leaving out some page. */
function liveItems(spec, without) {
  const out = [];
  spec.pages.forEach(function (p, i) {
    if (p.id === without) return;
    if (i > 0) out.push({ title: p.title, isPage: true });
    p.items.forEach(function (it) { out.push({ title: it.title, isPage: false }); });
  });
  return out;
}

test('formUpdatePlan_: adds the announcement page to the old form; nothing to add twice', function () {
  const spec = gs.formSpec_(ROOMS);
  assert.deepEqual(arr(gs.formUpdatePlan_(spec, liveItems(spec, 'announcement'))), { newPages: ['announcement'], errors: [] });
  assert.deepEqual(arr(gs.formUpdatePlan_(spec, liveItems(spec))), { newPages: [], errors: [] });
});

test('formUpdatePlan_: refuses a form that differs in any other way', function () {
  const spec = gs.formSpec_(ROOMS);
  const renamed = liveItems(spec, 'announcement');
  renamed[0].title = 'Title';
  assert.equal(gs.formUpdatePlan_(spec, renamed).errors.length, 2);
  assert.ok(gs.formUpdatePlan_(spec, liveItems(spec, 'common')).errors.length, 'a new page in the middle');
});
