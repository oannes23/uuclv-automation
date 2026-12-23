#!/usr/bin/env node
// Save every tab of the UUCLV Events spreadsheet to backups/<time>/
// (gitignored: it holds people's contact details). Read-only on Google's side.
//
//   node scripts/backup-sheet.js staging|production
//
// Writes spreadsheet.json, plus one CSV per tab that opens in any spreadsheet app.
'use strict';
const { execFileSync } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');

const env = process.argv[2];
const root = path.join(__dirname, '..');
if (!env || !fs.existsSync(path.join(root, '.clasp.' + env + '.json'))) {
  console.error('usage: node scripts/backup-sheet.js staging|production');
  process.exit(1);
}
const out = execFileSync('npx', ['-y', '@google/clasp@3.4.1', '-P', '.clasp.' + env + '.json', '--json', 'run', 'exportSpreadsheet'],
  { cwd: root, maxBuffer: 1 << 28, encoding: 'utf8' });
const response = JSON.parse(out).response;
if (typeof response !== 'string') { console.error('Backup FAILED: ' + out.slice(0, 800)); process.exit(1); }
const book = JSON.parse(response);
const dir = path.join(root, 'backups', new Date().toISOString().replace(/[:.]/g, '-') + '-sheet-' + env);
fs.mkdirSync(dir, { recursive: true });
fs.writeFileSync(path.join(dir, 'spreadsheet.json'), JSON.stringify(book, null, 1));
book.tabs.forEach(function (t) {
  const csv = t.shown.map(function (r) { return r.map(function (v) { return '"' + v.replace(/"/g, '""') + '"'; }).join(','); }).join('\n');
  fs.writeFileSync(path.join(dir, t.name.replace(/[^\w-]+/g, '-') + '.csv'), csv);
  console.log(t.name + ': ' + t.shown.length + ' rows');
});
console.log(book.name + ' -> ' + dir);
