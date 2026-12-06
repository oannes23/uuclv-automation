'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();

test('missingSettingRows_ adds only labels not already present, ignoring case and spacing', function () {
  const defaults = [['Approvers', 'a@x', ''], ['Admin email', 'b@x', ''], ['Member calendar ID', '', '']];
  const missing = gs.missingSettingRows_([[' approvers '], ['Something else']], defaults);
  assert.deepEqual([...missing].map(function (r) { return r[0]; }), ['Admin email', 'Member calendar ID']);
});

test('missingSettingRows_ never re-adds an existing setting, so operator values survive', function () {
  const defaults = gs.get('CONFIG_DEFAULTS_');
  const all = defaults.map(function (d) { return [d[0]]; });
  assert.equal(gs.missingSettingRows_(all, defaults).length, 0);
});

test('settingsFromRows_ keys by trimmed lowercase label and trims string values', function () {
  const s = gs.settingsFromRows_([[' Approvers ', ' a@x, b@x '], ['', 'ignored'], ['Count', 3]]);
  assert.equal(s.approvers, 'a@x, b@x');
  assert.equal(s.count, 3);
  assert.equal(Object.keys(s).length, 2);
});

test('roomsFromRows_ skips blank and half-filled rows', function () {
  const rooms = gs.roomsFromRows_([
    ['Worship Hall', 'c_1@resource.calendar.google.com'],
    ['', ''],
    ['Library', ''],
    [' Social Hall ', ' c_2@resource.calendar.google.com '],
  ]);
  assert.deepEqual(JSON.parse(JSON.stringify(rooms)), [
    { name: 'Worship Hall', email: 'c_1@resource.calendar.google.com' },
    { name: 'Social Hall', email: 'c_2@resource.calendar.google.com' },
  ]);
});

test('every shipped config default has a label, a value slot, and a note', function () {
  gs.get('CONFIG_DEFAULTS_').forEach(function (d) {
    assert.equal(d.length, 3);
    assert.ok(d[0] && d[2], 'label and note required: ' + d[0]);
  });
});
