'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

/** Minimal in-memory ScriptApp: enough of the builder chain for installTriggers_. */
function fakeScriptApp(initial) {
  const triggers = (initial || []).slice();
  function finish(t) { return { create: function () { triggers.push(t); return t; } }; }
  return {
    triggers: triggers,
    WeekDay: { TUESDAY: 'tue' },
    getProjectTriggers: function () { return triggers.slice(); },
    deleteTrigger: function (t) { triggers.splice(triggers.indexOf(t), 1); },
    newTrigger: function (handler) {
      return {
        forSpreadsheet: function (ss) {
          return {
            onFormSubmit: function () { return finish({ handler: handler, type: 'formSubmit', ss: ss }); },
            onEdit: function () { return finish({ handler: handler, type: 'edit', ss: ss }); },
          };
        },
        timeBased: function () {
          return {
            onWeekDay: function (d) {
              return { atHour: function (h) { return finish({ handler: handler, type: 'weekly', day: d, hour: h }); } };
            },
            everyMinutes: function (m) { return finish({ handler: handler, type: 'everyMinutes', minutes: m }); },
          };
        },
      };
    },
  };
}

const gs = loadAppsScript();
const SS = { id: 'sheet' };
const scope = { onIntakeSubmit: function () {}, onApprovalEdit: function () {}, rebuildEventCache: function () {} };
const SPECS = [
  { handler: 'onIntakeSubmit', type: 'formSubmit' },
  { handler: 'onApprovalEdit', type: 'edit' },
  { handler: 'rebuildEventCache', type: 'everyMinutes', minutes: 15 },
];

test('installs exactly the specified triggers', function () {
  const app = fakeScriptApp();
  gs.installTriggers_(SPECS, app, SS, scope);
  assert.deepEqual(app.triggers.map(function (t) { return t.handler + ':' + t.type; }),
    ['onIntakeSubmit:formSubmit', 'onApprovalEdit:edit', 'rebuildEventCache:everyMinutes']);
  assert.equal(app.triggers[0].ss, SS);
  assert.equal(app.triggers[2].minutes, 15);
});

test('is idempotent: running twice leaves one copy of each', function () {
  const app = fakeScriptApp();
  gs.installTriggers_(SPECS, app, SS, scope);
  gs.installTriggers_(SPECS, app, SS, scope);
  assert.equal(app.triggers.length, SPECS.length);
});

test('removes stale triggers not in the spec', function () {
  const app = fakeScriptApp([{ handler: 'oldThing', type: 'edit' }]);
  gs.installTriggers_(SPECS.slice(0, 1), app, SS, scope);
  assert.deepEqual(app.triggers.map(function (t) { return t.handler; }), ['onIntakeSubmit']);
});

test('invalid spec throws and leaves existing triggers untouched', function () {
  const existing = { handler: 'keepMe', type: 'edit' };
  const app = fakeScriptApp([existing]);
  assert.throws(function () {
    gs.installTriggers_([{ handler: 'doesNotExist', type: 'edit' }], app, SS, scope);
  }, /nothing changed[\s\S]*no function named doesNotExist/);
  assert.deepEqual(app.triggers, [existing]);
});

test('rejects unsupported minute intervals, unknown types, and duplicates', function () {
  const errors = gs.validateTriggerSpecs_([
    { handler: 'rebuildEventCache', type: 'everyMinutes', minutes: 7 },
    { handler: 'onApprovalEdit', type: 'onChange' },
    { handler: 'onIntakeSubmit', type: 'formSubmit' },
    { handler: 'onIntakeSubmit', type: 'formSubmit' },
  ], scope);
  assert.equal(errors.length, 3);
  assert.match(errors[0], /minutes must be one of/);
  assert.match(errors[1], /unknown type onChange/);
  assert.match(errors[2], /duplicate/);
});

test('weekly triggers: installed on the day and hour; bad days rejected', function () {
  const app = fakeScriptApp();
  gs.installTriggers_([{ handler: 'rebuildEventCache', type: 'weekly', day: 'TUESDAY', hour: 6 }], app, SS, scope);
  assert.deepEqual(app.triggers, [{ handler: 'rebuildEventCache', type: 'weekly', day: 'tue', hour: 6 }]);
  assert.match(gs.validateTriggerSpecs_([{ handler: 'rebuildEventCache', type: 'weekly', day: 'Tues', hour: 6 }], scope)[0], /needs a day/);
});

test('the shipped TRIGGER_SPECS_ only name functions that exist', function () {
  // Spread: arrays from the vm context have a different Array.prototype.
  assert.deepEqual([...gs.validateTriggerSpecs_(gs.get('TRIGGER_SPECS_'), gs)], []);
});
