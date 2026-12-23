/**
 * The office's twice-weekly email (PLAN.md D28).
 *
 * Tuesday morning: everything from today through next Tuesday, split into "in
 * the building" and "not in the building", then the announcements with their
 * text, ready to copy into the Friday Flash. Thursday morning: the same list
 * as it stands then, marking what was added, changed or removed since Tuesday.
 *
 * It includes the Private calendar's event names and rooms, so it is for the
 * office only: it goes to the Config "Digest emails", never to the website.
 */

const DIGEST_SEEN_PROPERTY_ = 'DIGEST_SEEN';
const DIGEST_SENT_PROPERTY_ = 'LAST_DIGEST';
const ANNOUNCE_DAYS_ = 28;
const PRIVATE_CALENDAR_ = { key: 'private', audience: 'Private' };
const ANNOUNCEMENTS_CALENDAR_ = { key: 'announcement', audience: 'Announcements' };
const CHANNEL_LABELS_ = { flash: 'Flash', sunday: 'Sunday', social: 'Social' };

// ---------------------------------------------------------------------------
// Pure

/** The next Tuesday after today; on a Tuesday, the one a week later. */
function digestEnd_(today) { return addDays_(today, ((2 - weekdayOf_(today) + 6) % 7) + 1); }

/** True if the event uses the building: it asked for a room, or names one in its Location. */
function inBuilding_(e, roomNames) {
  if (e.rooms.length) return true;
  const where = e.where.toLowerCase();
  return roomNames.some(function (r) { return where.indexOf(r.toLowerCase()) !== -1; });
}

/** Where the event is, with anything the office should know about its rooms. */
function digestWhere_(e, inside) {
  if (!e.rooms.length) return inside ? e.where + ' (⚠ no room booked)' : e.where;
  return e.rooms.map(function (r) {
    if (r.status === 'accepted') return r.name;
    return r.name + (r.status === 'declined' ? ' (⚠ said no, already booked)' : ' (⚠ has not answered)');
  }).join(', ');
}

function digestTime_(e) {
  if (!e.allDay) return formatTime_(e.start.hm) + ' - ' + formatTime_(e.end.hm);
  return e.end.ymd === e.start.ymd ? 'All day' : 'All day, through ' + formatYmd_(e.end.ymd, false);
}

/** A short fingerprint, so what was sent fits in a script property. */
function shortHash_(text) {
  let h = 5381;
  for (let i = 0; i < text.length; i++) h = ((h * 33) ^ text.charCodeAt(i)) >>> 0;
  return h.toString(36);
}

/**
 * Everything the email shows. entries: cacheEntry_ results from every
 * calendar. pending: [{ name, received }]. seen: the snapshot saved with
 * Tuesday's email, or null to mark nothing.
 */
function digestModel_(entries, roomNames, pending, today, seen) {
  const to = digestEnd_(today);
  const snapshot = {};
  const mark = function (key, content, label, ymd) {
    const id = shortHash_(key);
    const hash = shortHash_(content);
    snapshot[id] = [hash, label.slice(0, 40), ymd];
    if (!seen) return '';
    return !seen[id] ? 'NEW' : seen[id][0] !== hash ? 'CHANGED' : '';
  };
  const sorted = entries.slice().sort(function (a, b) { return a.start.ms - b.start.ms; });

  const inside = [];
  const outside = [];
  sorted.filter(function (e) {
    return e.calendar !== 'announcement' && e.start.ymd <= to && e.end.ymd >= today;
  }).forEach(function (e) {
    const isInside = inBuilding_(e, roomNames);
    const where = digestWhere_(e, isInside);
    (isInside ? inside : outside).push({
      day: e.start.ymd < today ? today : e.start.ymd, time: digestTime_(e), name: e.name, where: where,
      isPrivate: e.calendar === 'private',
      mark: mark('w|' + e.id, [e.name, e.start.ymd, digestTime_(e), where].join('|'), e.name, e.end.ymd),
    });
  });

  // One announcement per name: some groups are two series (2nd and 4th Sundays).
  const byName = {};
  const announcements = [];
  const announces = function (e) {
    return e.end.ymd >= today && (e.calendar === 'announcement' || (e.calendar !== 'private' && e.tags.length > 0));
  };
  sorted.filter(announces).forEach(function (e) {
    const noEvent = e.calendar === 'announcement';
    const key = (noEvent ? 'n|' : '') + e.name.trim().toLowerCase();
    if (byName[key]) return;
    byName[key] = true;
    announcements.push({
      name: e.name.trim(), noEvent: noEvent,
      when: noEvent ? 'No event. Run it ' + (e.start.ymd > today ? 'from ' + formatYmd_(e.start.ymd, false) + ' ' : '') + 'through ' + formatYmd_(e.end.ymd, false) + '.'
        : formatYmd_(e.start.ymd, false) + ', ' + digestTime_(e), where: e.where, ymd: e.start.ymd,
      channels: e.tags.length ? e.tags.map(function (t) { return CHANNEL_LABELS_[t]; }) : ['⚠ no #flash, #sunday or #social tag'], text: e.description,
      // A series' next date moves on by itself, so only a one-time event's date counts as a change.
      mark: mark('a|' + key, [e.seriesId ? '' : e.start.ymd, digestTime_(e), e.where, e.tags.join(), e.description].join('|'), e.name, e.end.ymd),
    });
  });

  // Announcements with no event come first; they appear nowhere else.
  announcements.sort(function (a, b) { return (b.noEvent ? 1 : 0) - (a.noEvent ? 1 : 0); });

  const removed = [];
  Object.keys(seen || {}).forEach(function (id) {
    if (!snapshot[id] && seen[id][2] >= today && removed.indexOf(seen[id][1]) === -1) removed.push(seen[id][1]);
  });
  const soon = addDays_(today, ANNOUNCE_DAYS_);
  return {
    from: today, to: to, compared: !!seen, pending: pending, inside: inside, outside: outside, removed: removed,
    announcements: announcements.filter(function (a) { return a.ymd <= soon; }),
    later: announcements.filter(function (a) { return a.ymd > soon; }),
    snapshot: snapshot,
  };
}

function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** The email: { subject, html }. */
function digestEmail_(m, spreadsheetName, spreadsheetUrl) {
  const h = escapeHtml_;
  const badge = function (x) { return x.mark ? '<b style="color:#b00020">' + x.mark + ':</b> ' : ''; };
  const heading = function (t) { return '<h2 style="font-size:18px;border-bottom:1px solid #ccc;margin:28px 0 8px">' + h(t) + '</h2>'; };
  const note = function (t) { return '<p style="color:#555">' + h(t) + '</p>'; };
  const list = function (items) {
    if (!items.length) return '<p>Nothing scheduled.</p>';
    let day = '';
    let out = '';
    items.forEach(function (i) {
      if (i.day !== day) {
        out += (day ? '</ul>' : '') + '<p style="margin:12px 0 0"><b>' + h(DAY_NAMES_[weekdayOf_(i.day)] + ', ' + formatYmd_(i.day, false).split(', ')[1]) + '</b></p><ul style="margin:4px 0">';
        day = i.day;
      }
      out += '<li>' + badge(i) + h(i.time) + ': <b>' + h(i.name) + '</b>' + (i.where ? ', ' + h(i.where) : '') +
        (i.isPrivate ? ' <i>(private, do not announce)</i>' : '') + '</li>';
    });
    return out + '</ul>';
  };

  const parts = [];
  if (m.compared) {
    const changed = m.inside.concat(m.outside, m.announcements, m.later).some(function (x) { return x.mark; }) || m.removed.length;
    parts.push('<p>' + (changed ? 'Here is the current list. Anything added or changed since Tuesday\'s email is marked <b style="color:#b00020">NEW</b> or <b style="color:#b00020">CHANGED</b>.'
      : 'Here is the current list. <b>Nothing has changed since Tuesday\'s email.</b>') + '</p>');
    if (m.removed.length) parts.push('<p><b style="color:#b00020">No longer on the list:</b> ' + h(m.removed.join(', ')) + '</p>');
  }
  if (m.pending.length) {
    parts.push(heading('Waiting for your approval (' + m.pending.length + ')'),
      '<ul>' + m.pending.map(function (p) { return '<li><b>' + h(p.name) + '</b>, received ' + h(p.received) + '</li>'; }).join('') + '</ul>',
      '<p>These are not on the calendar or in the lists below yet. <a href="' + h(spreadsheetUrl) + '">Open the spreadsheet</a></p>');
  }
  parts.push(heading('In the building'), list(m.inside));
  parts.push(heading('Not in the building'), list(m.outside));
  parts.push(heading('Announcements, next 4 weeks'),
    note('Each one says where it should go: the Friday Flash, the Sunday service, or social media. A repeating event is listed once, at its next date.'));
  m.announcements.forEach(function (a) {
    parts.push('<p style="margin:18px 0 0">' + badge(a) + '<b>' + h(a.name) + '</b> <span style="color:#555">[' + h(a.channels.join(', ')) + ']</span><br>' +
      h(a.when) + (a.where ? '<br>' + h(a.where) : '') + '</p>' +
      (a.text ? '<p style="margin:6px 0 0">' + h(a.text).replace(/\n/g, '<br>') + '</p>' : ''));
  });
  if (!m.announcements.length) parts.push('<p>None right now.</p>');
  if (m.later.length) {
    parts.push(heading('Announcements further ahead'), '<ul>' + m.later.map(function (a) {
      return '<li>' + badge(a) + h(formatYmd_(a.ymd)) + ': ' + h(a.name) + ' [' + h(a.channels.join(', ')) + ']</li>';
    }).join('') + '</ul>');
  }
  parts.push(note('This is an automatic message from the events system. To fix something here, change the event in Google Calendar.'));

  return {
    subject: (/^STAGING/.test(spreadsheetName) ? 'STAGING – ' : '') + (m.compared ? 'Reminder: ' : '') +
      'UUCLV events and announcements, ' + formatYmd_(m.from, false) + ' to ' + formatYmd_(m.to, false),
    html: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.45;max-width:700px">' + parts.join('\n') + '</div>',
  };
}

// ---------------------------------------------------------------------------
// Google services

/** Requests still waiting for a decision. */
function pendingRequests_(ss) {
  const ctx = intakeContext_(ss);
  const last = ctx.sheet.getLastRow();
  if (last < 2) return [];
  return readIntakeRows_(ctx, 2, last - 1).filter(function (r) {
    const state = String(r[ctx.col.approval] || '').trim();
    return !isBlank_(r[ctx.col.timestamp]) && (!state || state === 'Pending');
  }).map(function (r) {
    const t = r[ctx.col.timestamp];
    return { name: String(r[ctx.col.name]), received: t instanceof Date ? formatYmd_(formatInZone_(t, 'yyyy-MM-dd'), false) : String(t) };
  });
}

function buildDigest_(ss, config, seen) {
  const today = formatInZone_(new Date(), 'yyyy-MM-dd');
  const from = new Date(localToMs_(today, '00:00'));
  const rooms = readRooms_(ss);
  const entries = fetchWebsiteEntries_(config, rooms, from)
    .concat(fetchCalendarEntries_(config['private calendar id'], PRIVATE_CALENDAR_, rooms, from,
      new Date(localToMs_(addDays_(digestEnd_(today), 1), '00:00'))))
    .concat(config['announcements calendar id'] ? fetchCalendarEntries_(config['announcements calendar id'], ANNOUNCEMENTS_CALENDAR_,
      rooms, from, new Date(localToMs_(addMonths_(today, CACHE_MONTHS_), '00:00'))) : []);
  return digestModel_(entries, rooms.map(function (r) { return r.name; }), pendingRequests_(ss), today, seen);
}

function sendDigest_(isReminder) {
  const ss = SpreadsheetApp.getActive();
  const config = readConfig_(ss);
  const props = PropertiesService.getScriptProperties();
  const model = buildDigest_(ss, config, isReminder ? JSON.parse(props.getProperty(DIGEST_SEEN_PROPERTY_) || 'null') : null);
  const email = digestEmail_(model, ss.getName(), ss.getUrl());
  const to = config['digest emails'] || config['admin email'] || OFFICE_EMAIL_;
  MailApp.sendEmail({ to: to, name: OFFICE_NAME_, subject: email.subject, body: htmlToText_(email.html), htmlBody: email.html });
  props.setProperty(DIGEST_SENT_PROPERTY_, String(Date.now()));
  if (!isReminder) props.setProperty(DIGEST_SEEN_PROPERTY_, JSON.stringify(model.snapshot));
  return report_('Emailed ' + to + ': ' + email.subject);
}

// ---------------------------------------------------------------------------
// Entry points

/** Time-driven trigger, Tuesday mornings. */
function sendTuesdayDigest() { return sendDigest_(false); }

/** Time-driven trigger, Thursday mornings. */
function sendThursdayDigest() { return sendDigest_(true); }

/** Show what the Tuesday email would say right now, without sending anything. */
function previewDigest() {
  const ss = SpreadsheetApp.getActive();
  const email = digestEmail_(buildDigest_(ss, readConfig_(ss), null), ss.getName(), ss.getUrl());
  return report_(email.subject + '\n\n' + htmlToText_(email.html));
}
