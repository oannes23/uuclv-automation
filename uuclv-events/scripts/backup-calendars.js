#!/usr/bin/env node
// Save every event of the named calendars to backups/<time>/ (gitignored:
// descriptions and guest lists are private). Read-only on Google's side.
//
//   node scripts/backup-calendars.js staging "UUCLV Public Events" "UUCLV Member Events"
//
// With no calendar names, just lists what the account can see and its role.
'use strict';
const { execFile } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const [env, ...names] = process.argv.slice(2);
const root = path.join(__dirname, '..');
if (!env || !fs.existsSync(path.join(root, '.clasp.' + env + '.json'))) {
  console.error('usage: node scripts/backup-calendars.js staging|production ["Calendar name" ...]');
  process.exit(1);
}

function run(fn, params) {
  return new Promise(function (resolve, reject) {
    execFile('npx', ['-y', '@google/clasp@3.4.1', '-P', '.clasp.' + env + '.json', '--json', 'run', fn, '-p', JSON.stringify(params)],
      { cwd: root, maxBuffer: 1 << 28 }, function (err, stdout, stderr) {
        let value;
        try {
          value = JSON.parse(stdout).response;
          if (typeof value === 'string') return resolve(JSON.parse(value));
        } catch (e) { /* reported below */ }
        reject(new Error(fn + ' failed: ' + (stderr || stdout || String(err)).slice(0, 800)));
      });
  });
}

async function backup(cal, dir) {
  const items = [];
  let token = '';
  do {
    const page = await run('exportCalendarPage', [cal.id, token]);
    items.push(...page.items);
    token = page.nextPageToken;
  } while (token);
  const file = path.join(dir, cal.name.replace(/[^\w-]+/g, '-') + '.json');
  fs.writeFileSync(file, JSON.stringify({ calendar: cal, exportedAt: new Date().toISOString(), items: items }, null, 1));
  console.log(cal.name + ': ' + items.length + ' items -> ' + file);
}

(async function () {
  const cals = await run('listCalendars', []);
  if (!names.length) return cals.forEach(function (c) { console.log([c.role, c.name, c.id].join(' | ')); });
  const chosen = names.map(function (n) {
    const hits = cals.filter(function (c) { return c.name === n; });
    if (hits.length !== 1) throw new Error(hits.length + ' calendars named "' + n + '"; expected 1.');
    return hits[0];
  });
  const dir = path.join(root, 'backups', new Date().toISOString().replace(/[:.]/g, '-'));
  fs.mkdirSync(dir, { recursive: true });
  await Promise.all(chosen.map(function (c) { return backup(c, dir); }));
})().catch(function (e) { console.error(e.message); process.exit(1); });
