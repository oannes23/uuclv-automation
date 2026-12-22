#!/usr/bin/env node
// One-time cutover import. "plan" changes nothing; "apply" does exactly what
// the plan file says.
//
//   node scripts/import-events.js plan <backup folder> <old responses sheet ID>
//   node scripts/import-events.js apply staging|production <backup folder>/plan.json
//
// The plan reads the backup (scripts/backup-calendars.js), the old form
// answers (IDs, names and advertising only), and <backup folder>/overrides.json
// if present (see import-plan.js). Everything stays in the gitignored folder.
'use strict';
const { execFile } = require('node:child_process');
const fs = require('node:fs');
const path = require('node:path');
const { makePlan, describeStep } = require('./import-plan');

const root = path.join(__dirname, '..');
const FILES = { public: 'UUCLV-Public-Events.json', member: 'UUCLV-Member-Events.json', building: 'UUCLV-Building-Reservations.json' };

async function gviz(sheetId, tab, tq) {
  const q = new URLSearchParams({ tqx: 'out:json', headers: '1', sheet: tab, tq: tq });
  const text = await (await fetch('https://docs.google.com/spreadsheets/d/' + sheetId + '/gviz/tq?' + q)).text();
  const data = JSON.parse(text.slice(text.indexOf('{'), text.lastIndexOf('}') + 1));
  if (!data.table) throw new Error(tab + ': ' + JSON.stringify(data.errors || data).slice(0, 300));
  return data.table.rows.map(function (r) {
    const v = r.c.map(function (c) { return (c && c.v) || ''; });
    return { name: v[0], advertise: v[1], buildingId: v[2], websiteId: v[3] };
  });
}

async function plan(dir, sheetId) {
  const cals = {};
  Object.keys(FILES).forEach(function (k) { cals[k] = JSON.parse(fs.readFileSync(path.join(dir, FILES[k]), 'utf8')).items; });
  const answers = (await Promise.all([
    gviz(sheetId, 'Form Responses 1', "select E,L,Q,R where A = 'Approved'"),
    gviz(sheetId, 'Form Responses 2', "select E,L,R,S where A = 'Approved'"),
  ])).flat();
  const file = path.join(dir, 'overrides.json');
  const overrides = fs.existsSync(file) ? JSON.parse(fs.readFileSync(file, 'utf8')) : {};
  const result = makePlan(cals, answers, overrides, Date.now());
  fs.writeFileSync(path.join(dir, 'plan.json'), JSON.stringify(result, null, 1));
  result.steps.forEach(function (s) { console.log(describeStep(s)); });
  console.log('\n' + result.steps.length + ' steps. Notes:');
  result.notes.forEach(function (n) { console.log('- ' + n); });
}

function runStep(env, step) {
  return new Promise(function (resolve) {
    execFile('npx', ['-y', '@google/clasp@3.4.1', '-P', '.clasp.' + env + '.json', '--json', 'run', 'importStep', '-p', JSON.stringify([JSON.stringify(step)])],
      { cwd: root, maxBuffer: 1 << 26 }, function (err, stdout, stderr) {
        try {
          const r = JSON.parse(stdout).response;
          if (typeof r === 'string') return resolve(r);
        } catch (e) { /* reported below */ }
        resolve('FAILED ' + step.key + ': ' + (stderr || stdout || String(err)).slice(0, 500));
      });
  });
}

// Series first, then one-offs, then deletions, so series claim their rooms
// before a one-off asks for them. Up to four at a time within each group.
async function apply(env, file) {
  const steps = JSON.parse(fs.readFileSync(file, 'utf8')).steps;
  const log = path.join(path.dirname(file), 'apply-' + env + '.log');
  const groups = [
    steps.filter(function (s) { return s.op !== 'remove' && s.series; }),
    steps.filter(function (s) { return s.op !== 'remove' && !s.series; }),
    steps.filter(function (s) { return s.op === 'remove'; }),
  ];
  let bad = 0;
  for (const group of groups) {
    const queue = group.slice();
    await Promise.all([1, 2, 3, 4].map(async function () {
      while (queue.length) {
        const s = queue.shift();
        const result = await runStep(env, s);
        if (/^(FAILED|REFUSED)/.test(result)) bad++;
        const line = s.name.trim() + ' ' + s.start.slice(0, 10) + ': ' + result;
        console.log(line);
        fs.appendFileSync(log, line + '\n');
      }
    }));
  }
  console.log(steps.length + ' steps, ' + bad + ' problem(s). Log: ' + log);
  if (bad) process.exitCode = 1;
}

const [mode, a, b] = process.argv.slice(2);
const job = mode === 'plan' && a && b ? plan(a, b)
  : mode === 'apply' && /^(staging|production)$/.test(a) && b ? apply(a, b) : null;
if (!job) { console.error('See the usage at the top of scripts/import-events.js'); process.exit(1); }
job.catch(function (e) { console.error(e.message); process.exit(1); });
