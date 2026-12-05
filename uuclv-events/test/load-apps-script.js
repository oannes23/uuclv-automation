'use strict';
/**
 * Loads every apps-script/*.js file into one shared vm context, the way Apps
 * Script runs all project files in a single global scope.
 *
 * Top-level `function` declarations become properties of the returned
 * context. Top-level `const`/`let` do not (they live in the context's shared
 * lexical scope), so read them with ctx.get('NAME').
 *
 * Objects created inside the context have their own prototypes, so
 * assert.deepStrictEqual fails on context arrays vs. test arrays even when
 * the contents match. Spread them ([...arr]) before comparing.
 */
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const SRC_DIR = path.join(__dirname, '..', 'apps-script');

function loadAppsScript(globals) {
  const ctx = vm.createContext(Object.assign({ console: console }, globals));
  fs.readdirSync(SRC_DIR)
    .filter(function (f) { return f.endsWith('.js'); })
    .sort()
    .forEach(function (f) {
      const file = path.join(SRC_DIR, f);
      vm.runInContext(fs.readFileSync(file, 'utf8'), ctx, { filename: file });
    });
  ctx.get = function (name) { return vm.runInContext(name, ctx); };
  return ctx;
}

module.exports = { loadAppsScript: loadAppsScript };
