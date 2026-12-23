/**
 * Alerts when the events system breaks (PLAN.md D27).
 *
 * checkHealth() runs every 30 minutes. It looks at results rather than
 * errors (is the website's list fresh? did every request get a Preview?), so
 * it also notices when another trigger has stopped running altogether.
 *
 * A problem is emailed once it shows up in two checks in a row, so a brief
 * Google hiccup stays quiet. One reminder follows after 3 days, then nothing
 * until an all-clear when it's gone. There is never more than one email a day.
 * What was sent is remembered in a script property.
 *
 * What this can't notice: its own trigger being off, or automation@ losing
 * access. Nothing in this script would run then.
 */

const HEALTH_PROPERTY_ = 'HEALTH_STATE';
const REBUILD_PROPERTY_ = 'LAST_REBUILD';
const REBUILD_ERROR_PROPERTY_ = 'LAST_REBUILD_ERROR';
const STALE_MINUTES_ = 60;
const STUCK_REQUEST_MINUTES_ = 30;
const CHECKS_BEFORE_ALERT_ = 2;
const EMAIL_GAP_HOURS_ = 24; // never more than one email a day
const REMIND_DAYS_ = 3; // one reminder, then silence until it's fixed

// ---------------------------------------------------------------------------
// Pure

/** Problems with the website lists, from what rebuildEventCache last recorded. */
function rebuildProblems_(last, lastError, nowMs) {
  if (!last || nowMs - last.at > STALE_MINUTES_ * 60000) {
    return [{
      key: 'website-stale',
      title: 'The website event lists have stopped updating',
      detail: 'Changes made in Google Calendar are not reaching the website. Visitors still see the older lists.' +
        (lastError ? ' The last error was: ' + lastError : ''),
      fix: 'Open the Website tab of the spreadsheet and tick "Refresh the website now". If "Last refreshed" doesn\'t change, James needs to look at it.',
    }];
  }
  if (last.empty.length) {
    return [{
      key: 'website-empty',
      title: 'A website event list is empty: ' + last.empty.join(', '),
      detail: 'No upcoming events were found for it, so visitors see an empty list.',
      fix: 'Check in Google Calendar that the events are still there. A deleted event can be restored from the calendar\'s Trash for 30 days.',
    }];
  }
  return [];
}

/** The feed must be readable by anyone with the link, or the website goes blank (D25). */
function feedProblems_(file, permissions, url) {
  const open = permissions.some(function (p) { return p.type === 'anyone'; });
  if (open && !file.trashed) return [];
  return [{
    key: 'feed-closed',
    title: 'The website cannot read its event lists',
    detail: file.trashed ? 'The file "' + file.name + '" is in the trash.'
      : 'The file "' + file.name + '" is no longer shared with everyone, so the event lists on the website are blank.',
    fix: file.trashed ? 'Restore it from the trash in Google Drive: ' + url
      : 'Open ' + url + ', click Share, and under "General access" choose "Anyone with the link" and "Viewer". The file holds only what the website shows.',
  }];
}

/** The digest goes out Tuesday and Thursday, so 6 days without one means it was missed. */
function digestProblems_(lastMs, nowMs) {
  if (!lastMs || nowMs - lastMs < 6 * 24 * 3600000) return [];
  return [{
    key: 'digest-missed',
    title: 'The Tuesday and Thursday events email has stopped',
    detail: 'The last one was sent more than 6 days ago.',
    fix: 'Use Google Calendar for the week\'s events until James has looked at it.',
  }];
}

/**
 * Requests the system never dealt with. rows are Intake rows, col the column
 * indexes from intakeColumns_.
 */
function intakeProblems_(rows, col, nowMs) {
  const blank = function (v) { return String(v === undefined || v === null ? '' : v).trim() === ''; };
  const unread = [];
  const noEvent = [];
  rows.forEach(function (r, i) {
    const received = r[col.timestamp];
    if (blank(received)) return;
    const approval = String(r[col.approval] || '').trim();
    const old = !(received && typeof received.getTime === 'function') ||
      nowMs - received.getTime() > STUCK_REQUEST_MINUTES_ * 60000;
    if (old && (!approval || approval === 'Pending') && (blank(r[col.id]) || blank(r[col.preview]))) unread.push(i + 2);
    if (approval === 'Approved' && blank(r[col.link])) noEvent.push(i + 2);
  });
  const out = [];
  if (unread.length) {
    out.push({
      key: 'requests-unread',
      title: 'An event request was not processed (Intake row ' + unread.join(', ') + ')',
      detail: 'It arrived, but has no Preview or Submission ID.',
      fix: 'The request itself is safe in the spreadsheet. Please wait to approve it until James has looked at it.',
    });
  }
  if (noEvent.length) {
    out.push({
      key: 'approved-no-event',
      title: 'An approved request has no calendar event (Intake row ' + noEvent.join(', ') + ')',
      detail: 'It is set to Approved, but no event was created and no room was booked.',
      fix: 'Read the row\'s Notes. Then set it to Pending, and to Approved again. If the Event link stays empty, James needs to look at it.',
    });
  }
  return out;
}

/**
 * Compare this check's problems with the remembered state and decide what to
 * email. Returns { state, fresh, reminders, resolved }. At most one email a
 * day: whatever comes up in between waits, so something that keeps breaking
 * and recovering can't flood anyone.
 */
function healthStep_(state, problems, nowMs) {
  const before = state.problems || {};
  const mayEmail = nowMs - (state.lastEmailAt || 0) >= EMAIL_GAP_HOURS_ * 3600000;
  const after = {};
  const out = { fresh: [], reminders: [], resolved: [] };
  problems.forEach(function (p) {
    const old = before[p.key] || { checks: 0, emails: 0, emailedAt: 0 };
    const now = { title: p.title, checks: old.checks + 1, emails: old.emails, emailedAt: old.emailedAt };
    const isNew = !old.emails && now.checks >= CHECKS_BEFORE_ALERT_;
    const isReminder = old.emails === 1 && nowMs - old.emailedAt >= REMIND_DAYS_ * 24 * 3600000;
    if (mayEmail && (isNew || isReminder)) {
      (isNew ? out.fresh : out.reminders).push(p);
      now.emails++;
      now.emailedAt = nowMs;
    }
    after[p.key] = now;
  });
  Object.keys(before).forEach(function (key) {
    if (after[key] || !before[key].emails) return;
    if (mayEmail) out.resolved.push(before[key].title);
    else after[key] = before[key]; // all-clear waits its turn
  });
  const emailing = out.fresh.length + out.reminders.length + out.resolved.length > 0;
  out.state = { lastEmailAt: emailing ? nowMs : state.lastEmailAt || 0, problems: after };
  return out;
}

/** The email for one healthStep_ result, or null if there is nothing to say. */
function healthEmail_(step, spreadsheetName, spreadsheetUrl) {
  const active = step.fresh.concat(step.reminders);
  if (!active.length && !step.resolved.length) return null;
  const prefix = /^STAGING/.test(spreadsheetName) ? 'STAGING – ' : '';
  const first = active.length ? active[0].title : 'Fixed: ' + step.resolved[0];
  const total = active.length || step.resolved.length;
  const subject = prefix + 'UUCLV Events: ' + (!step.fresh.length && active.length ? 'Still a problem: ' : '') +
    first + (total > 1 ? ' (and ' + (total - 1) + ' more)' : '');
  const parts = active.map(function (p) {
    return p.title.toUpperCase() + '\n' + p.detail + '\n\nWhat to do: ' + p.fix;
  });
  if (step.resolved.length) {
    parts.push('Working again, nothing to do:\n' + step.resolved.map(function (t) { return '- ' + t; }).join('\n'));
  }
  parts.push('The spreadsheet: ' + spreadsheetUrl);
  parts.push('This is an automatic message from the events system. ' + (step.fresh.length
    ? 'If this lasts, you will get one reminder in ' + REMIND_DAYS_ + ' days. You will also hear when it is fixed.'
    : active.length ? 'This is the last reminder. You will hear when it is fixed.' : ''));
  return { subject: subject, body: parts.join('\n\n').trim() };
}

// ---------------------------------------------------------------------------
// Google services

/** Called by rebuildEventCache after a full refresh. empty: the names of website lists with no events. */
function recordRebuild_(empty) {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(REBUILD_PROPERTY_, JSON.stringify({ at: Date.now(), empty: empty }));
  props.deleteProperty(REBUILD_ERROR_PROPERTY_);
}

function recordRebuildError_(err) {
  PropertiesService.getScriptProperties().setProperty(REBUILD_ERROR_PROPERTY_, String(err.message).slice(0, 500));
}

function alertRecipients_(config) {
  return config['alert emails'] || config['admin email'] || OFFICE_EMAIL_;
}

/** Every problem right now. A check that can't run counts as a problem itself. */
function findProblems_(ss, config, props) {
  const problems = [];
  const check = function (key, what, fn) {
    try {
      Array.prototype.push.apply(problems, fn());
    } catch (err) {
      problems.push({
        key: 'check-' + key,
        title: 'Could not check ' + what,
        detail: 'It may have been deleted, or the automation account may have lost access. Google said: ' + err.message,
        fix: 'If someone recently moved, deleted or re-shared it, undo that. Otherwise James needs to look at it.',
      });
    }
  };

  check('website', 'the website refresh', function () {
    return rebuildProblems_(JSON.parse(props.getProperty(REBUILD_PROPERTY_) || 'null'),
      props.getProperty(REBUILD_ERROR_PROPERTY_), Date.now());
  });
  check('feed', 'the website feed file', function () {
    const id = config['feed spreadsheet id'];
    if (!id) throw new Error('Config has no Feed spreadsheet ID.');
    const file = Drive.Files.get(id, { fields: 'name,trashed,webViewLink', supportsAllDrives: true });
    const list = Drive.Permissions.list(id, { fields: 'permissions(type,role)', supportsAllDrives: true });
    return feedProblems_(file, list.permissions || [], file.webViewLink);
  });
  check('intake', 'the Intake tab', function () {
    const ctx = intakeContext_(ss);
    const last = ctx.sheet.getLastRow();
    return last < 2 ? [] : intakeProblems_(readIntakeRows_(ctx, 2, last - 1), ctx.col, Date.now());
  });
  check('digest', 'the events email', function () {
    return digestProblems_(Number(props.getProperty(DIGEST_SENT_PROPERTY_)), Date.now());
  });
  check('form', 'the event request form', function () {
    if (!config['form id']) throw new Error('Config has no Form ID.');
    if (FormApp.openById(config['form id']).isAcceptingResponses()) return [];
    return [{
      key: 'form-closed',
      title: 'The event request form is closed',
      detail: 'Nobody can send in an event request.',
      fix: 'Open the form for editing and turn "Accepting responses" back on. If it was closed on purpose, ignore this.',
    }];
  });
  // The Member and Public calendars are covered by the website refresh, which reads both.
  ['private', 'announcements'].forEach(function (name) {
    check(name + '-calendar', 'the ' + name + ' calendar', function () {
      const id = config[name + ' calendar id'];
      if (!id) throw new Error('Config has no ' + name + ' calendar ID.');
      Calendar.Calendars.get(id);
      return [];
    });
  });
  return problems;
}

// ---------------------------------------------------------------------------
// Entry points

/** Time-driven trigger (every 30 minutes). Also safe to run by hand; that counts as a check. */
function checkHealth() {
  const ss = SpreadsheetApp.getActive();
  const config = readConfig_(ss);
  const props = PropertiesService.getScriptProperties();
  const problems = findProblems_(ss, config, props);
  const step = healthStep_(JSON.parse(props.getProperty(HEALTH_PROPERTY_) || '{}'), problems, Date.now());
  const email = healthEmail_(step, ss.getName(), ss.getUrl());
  // Send before saving: if the email fails, the next check tries again.
  if (email) sendMail_(alertRecipients_(config), email);
  props.setProperty(HEALTH_PROPERTY_, JSON.stringify(step.state));
  return report_((problems.length ? problems.map(function (p) { return '✖ ' + p.title + ' | ' + p.detail; }).join('\n') : 'No problems.') +
    '\n' + (email ? 'Emailed ' + alertRecipients_(config) + ': ' + email.subject : 'No email sent.'));
}

/** Send a harmless email to the alert recipients, to prove that alerts arrive. */
function sendTestAlert() {
  const ss = SpreadsheetApp.getActive();
  const to = alertRecipients_(readConfig_(ss));
  sendMail_(to, {
    subject: (/^STAGING/.test(ss.getName()) ? 'STAGING – ' : '') + 'UUCLV Events: test, nothing is wrong',
    body: 'This is a test of the events system\'s alerts. Nothing is wrong and there is nothing to do.\n\n' +
      'If the website event lists stop updating, or an event request gets stuck, a message like this one will say what happened and what to do.\n\n' +
      'The spreadsheet: ' + ss.getUrl(),
  });
  return report_('Sent a test alert to ' + to + '.');
}
