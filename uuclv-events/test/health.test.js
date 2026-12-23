'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };
const MIN = 60000;
const HOUR = 60 * MIN;
const NOW = Date.parse('2027-01-10T12:00:00-08:00');
const P = { key: 'k', title: 'It broke', detail: 'Details.', fix: 'Fix it.' };
const keys = function (list) { return arr(list).map(function (p) { return p.key; }); };

test('rebuildProblems_: fresh is fine; stale, never run, and empty lists are problems', function () {
  assert.deepEqual(keys(gs.rebuildProblems_({ at: NOW - 20 * MIN, empty: [] }, null, NOW)), []);
  assert.deepEqual(keys(gs.rebuildProblems_({ at: NOW - 61 * MIN, empty: [] }, 'Quota', NOW)), ['website-stale']);
  assert.match(gs.rebuildProblems_({ at: NOW - 61 * MIN, empty: [] }, 'Quota', NOW)[0].detail, /Quota/);
  assert.deepEqual(keys(gs.rebuildProblems_(null, null, NOW)), ['website-stale']);
  assert.match(gs.rebuildProblems_({ at: NOW, empty: ['Public'] }, null, NOW)[0].title, /Public/);
});

test('feedProblems_: must be open to anyone and not trashed', function () {
  const anyone = [{ type: 'user', role: 'owner' }, { type: 'anyone', role: 'reader' }];
  assert.deepEqual(keys(gs.feedProblems_({ name: 'F' }, anyone, 'u')), []);
  assert.deepEqual(keys(gs.feedProblems_({ name: 'F' }, [{ type: 'domain', role: 'reader' }], 'u')), ['feed-closed']);
  assert.match(gs.feedProblems_({ name: 'F', trashed: true }, anyone, 'u')[0].fix, /trash/);
});

test('intakeProblems_: finds unprocessed requests and approvals without an event', function () {
  const col = { timestamp: 0, approval: 1, id: 2, preview: 3, link: 4 };
  const old = new Date(NOW - 2 * HOUR);
  const row = function (r) { return arr(gs.intakeProblems_([r], col, NOW)); };
  assert.deepEqual(row([old, 'Pending', 'R1', 'ok', '']), []);
  assert.deepEqual(row([old, 'Approved', 'R1', 'ok', 'http://x']), []);
  assert.deepEqual(row([old, 'Rejected', '', '', '']), []);
  assert.deepEqual(row(['', '', '', '', '']), []);
  assert.deepEqual(row([new Date(NOW - 5 * MIN), '', '', '', '']), [], 'just arrived');
  assert.deepEqual(keys(row([old, '', '', '', ''])), ['requests-unread']);
  assert.deepEqual(keys(row([old, 'Pending', 'R1', '', ''])), ['requests-unread']);
  assert.deepEqual(keys(row([old, 'Approved', 'R1', 'ok', ''])), ['approved-no-event']);
  assert.match(gs.intakeProblems_([[old, 'Pending', 'R1', 'ok', ''], [old, '', '', '', '']], col, NOW)[0].title, /row 3/);
});

/** Run one check every 30 minutes; broken(hours) says whether P is present. Returns the emails sent. */
function simulate(hours, broken) {
  const sent = [];
  let state = {};
  for (let h = 0; h <= hours; h += 0.5) {
    const s = gs.healthStep_(state, broken(h) ? [P] : [], NOW + h * HOUR);
    state = arr(s.state);
    ['fresh', 'reminders', 'resolved'].forEach(function (k) { if (s[k].length) sent.push(k + '@' + h); });
  }
  return sent;
}

test('healthStep_: ignored for a month is two emails, then an all-clear', function () {
  assert.deepEqual(simulate(24 * 31, function (h) { return h < 24 * 30; }), ['fresh@0.5', 'reminders@72.5', 'resolved@720']);
});

test('healthStep_: a quick fix gets its all-clear a day after the alert', function () {
  assert.deepEqual(simulate(48, function (h) { return h < 2; }), ['fresh@0.5', 'resolved@24.5']);
});

test('healthStep_: breaking and recovering all week never exceeds one email a day', function () {
  const sent = simulate(24 * 7, function (h) { return h % 3 < 2; });
  assert.ok(sent.length <= 7, sent.join(' '));
});

test('healthStep_: a one-check hiccup is never mentioned', function () {
  const s = gs.healthStep_(gs.healthStep_({}, [P], NOW).state, [], NOW + 30 * MIN);
  assert.equal(gs.healthEmail_(s, 'UUCLV Events', 'url'), null);
});

test('healthEmail_: says what broke and what to do; marks staging and all-clears', function () {
  const step = { fresh: [P, Object.assign({}, P, { title: 'Other' })], reminders: [], resolved: [] };
  const mail = gs.healthEmail_(step, 'UUCLV Events', 'http://sheet');
  assert.equal(mail.subject, 'UUCLV Events: It broke (and 1 more)');
  assert.match(mail.body, /What to do: Fix it\./);
  assert.match(mail.body, /http:\/\/sheet/);
  assert.match(gs.healthEmail_(step, 'STAGING – UUCLV Events', 'u').subject, /^STAGING/);
  assert.equal(gs.healthEmail_({ fresh: [], reminders: [P], resolved: [] }, 'x', 'u').subject, 'UUCLV Events: Still a problem: It broke');
  assert.equal(gs.healthEmail_({ fresh: [], reminders: [], resolved: ['It broke'] }, 'x', 'u').subject, 'UUCLV Events: Fixed: It broke');
});

test('alertRecipients_: Alert emails first, then Admin email', function () {
  assert.equal(gs.alertRecipients_({ 'alert emails': 'a@x, b@x', 'admin email': 'c@x' }), 'a@x, b@x');
  assert.equal(gs.alertRecipients_({ 'alert emails': '', 'admin email': 'c@x' }), 'c@x');
});
