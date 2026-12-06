'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();

test('staging spreadsheets get STAGING-prefixed calendar names', function () {
  assert.equal(gs.calendarDisplayName_('UUCLV Public Events', 'STAGING – UUCLV Events'),
    'STAGING – UUCLV Public Events');
  assert.equal(gs.calendarDisplayName_('UUCLV Public Events', '  staging copy'),
    'STAGING – UUCLV Public Events');
});

test('production spreadsheets get plain calendar names', function () {
  assert.equal(gs.calendarDisplayName_('UUCLV Public Events', 'UUCLV Events'), 'UUCLV Public Events');
  assert.equal(gs.calendarDisplayName_('UUCLV Public Events', 'Stagingish Events'), 'UUCLV Public Events');
});

test('every calendar setting matches a Config default label', function () {
  const labels = gs.get('CONFIG_DEFAULTS_').map(function (d) { return d[0]; });
  gs.get('CALENDAR_SETTINGS_').forEach(function (c) {
    assert.ok(labels.indexOf(c.label) !== -1, c.label);
  });
});
