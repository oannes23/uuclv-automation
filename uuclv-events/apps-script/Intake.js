/**
 * Intake: what happens when an event request arrives (PLAN.md Phase 2).
 *
 * Each form response lands as a row in the Intake tab. onIntakeSubmit marks
 * it Pending, gives it a submission ID, and writes a Preview for the
 * approver: problems with the answers, the schedule in plain English, the
 * first few dates, and any dates when a requested room is already booked
 * (D23: the rooms' own calendars are the authority on conflicts).
 *
 * Columns are found by header text (Q_, COL_, FORM_COL_), never by position.
 * verifyIntakeSchema() checks that every expected header is present.
 *
 * requestFromAnswers_ is the one parser of a row. Approval (Phase 3) reuses
 * it, so a row the approver edits is read exactly as the preview reads it.
 */

const TIME_ZONE_ = 'America/Los_Angeles';
/** Freebusy is queried in windows this long; Google limits the span of one query. */
const FREEBUSY_WINDOW_DAYS_ = 56;
const PREVIEW_DATES_SHOWN_ = 6;
const LONG_ALLDAY_DAYS_ = 14;

// ---------------------------------------------------------------------------
// Columns

/** Every header the code looks for, keyed by a short name. */
function intakeHeaders_() {
  return Object.assign({}, FORM_COL_, Q_, COL_);
}

/** Header row -> { index: { key: 0-based column }, missing: [header text] }. */
function intakeColumns_(headerRow) {
  const positions = {};
  headerRow.forEach(function (h, i) {
    const text = String(h).trim();
    if (text && !(text in positions)) positions[text] = i;
  });
  const headers = intakeHeaders_();
  const index = {};
  const missing = [];
  Object.keys(headers).forEach(function (key) {
    if (headers[key] in positions) index[key] = positions[headers[key]];
    else missing.push(headers[key]);
  });
  return { index: index, missing: missing };
}

// ---------------------------------------------------------------------------
// Reading a row (pure)

/** The key in `answers` (e.g. KIND_ANSWERS_) whose text matches `value`, or null. */
function answerKey_(answers, value) {
  const v = String(value === null || value === undefined ? '' : value).trim();
  const keys = Object.keys(answers).filter(function (k) { return answers[k] === v; });
  return keys.length ? keys[0] : null;
}

function isBlank_(value) {
  return value === null || value === undefined || String(value).trim() === '';
}

/** 'A, B' -> ['A', 'B'], tolerating an approver's hand edits ('A,B'). */
function splitAnswer_(value) {
  return isBlank_(value) ? [] : String(value).split(/\s*,\s*/).map(function (x) { return x.trim(); })
    .filter(function (x) { return x; });
}

/**
 * One Intake row -> a request:
 *   { name, description, email, schedule, rooms: [{ name, email }], audience,
 *     tags, setupTime, support, graphic, errors, warnings }
 * An announcement also has isAnnouncement, and an all-day schedule covering the
 * days it runs.
 * Errors block approval; warnings are for the approver to judge.
 *
 * get(key) returns the cell for a key of intakeHeaders_(). formatDate is
 * Utilities.formatDate bound to the spreadsheet's timezone. rooms is
 * readRooms_(). today is 'YYYY-MM-DD'.
 */
function requestFromAnswers_(get, formatDate, rooms, today) {
  const errors = [];
  const warnings = [];
  const text = function (key) { return isBlank_(get(key)) ? '' : String(get(key)).trim(); };
  const read = function (key, parse) {
    const raw = get(key);
    if (isBlank_(raw)) return null;
    const value = parse(raw, formatDate);
    if (!value) errors.push('Could not read "' + Q_[key] + '": ' + raw);
    return value;
  };
  const date = function (key) { return read(key, parseDateValue_); };
  const time = function (key) { return read(key, parseTimeValue_); };

  const kind = answerKey_(KIND_ANSWERS_, get('kind'));
  let schedule;
  if (kind === 'single') {
    schedule = { kind: kind, date: date('date'), start: time('start'), end: time('end') };
  } else if (kind === 'allday') {
    const first = date('firstDay');
    const last = optionalDate_(answerKey_(MULTIDAY_ANSWERS_, get('multiDay')) === 'no', date('lastDay'),
      'The answer says one day, so the last day filled in was ignored.', warnings);
    schedule = { kind: kind, first: first, last: last || first };
  } else if (kind === 'repeating') {
    const freq = answerKey_(FREQ_ANSWERS_, get('freq'));
    const first = date('firstMeeting');
    const last = optionalDate_(answerKey_(REPEAT_LENGTH_ANSWERS_, get('repeatLength')) === 'year', date('lastMeeting'),
      'The answer says one year, so the last date filled in was ignored.', warnings);
    const cap = first ? capUntil_(first, last) : { until: last, capped: false };
    schedule = {
      kind: kind, freq: freq, days: parseDays_(get('days')),
      weeks: freq === 'monthly' ? parseWeeks_(get('weeks')) : [],
      first: first, until: cap.until, capped: cap.capped,
      start: time('meetingStart'), end: time('meetingEnd'),
    };
  } else if (kind === 'announcement') {
    schedule = { kind: 'allday', first: date('announceFirst'), last: date('announceLast') };
  } else {
    schedule = { kind: null };
  }
  const check = validateSchedule_(schedule, today);
  Array.prototype.push.apply(errors, check.errors);
  Array.prototype.push.apply(warnings, check.warnings);
  if (kind === 'allday' && !check.errors.length) {
    const days = scheduleDates_(schedule).length;
    if (days > LONG_ALLDAY_DAYS_) warnings.push('This event lasts ' + days + ' days. Check the first and last day.');
  }

  if (kind === 'announcement') {
    if (!schedule.last) errors.push('Missing the last day to run the announcement.');
    const channels = tagsFromAdvertiseAnswer_(get('announceWhere'));
    if (!channels.length) errors.push('Where to announce it is missing.');
    if (!text('name')) errors.push('The announcement needs a title (Event name).');
    return {
      isAnnouncement: true, name: text('name'), description: text('description'), email: text('email'), schedule: schedule,
      rooms: [], audience: 'announcement', tags: channels, setupTime: false, support: [], graphic: false,
      errors: errors, warnings: warnings,
    };
  }

  const name = text('name');
  if (!name) errors.push('The event name is missing.');

  const roomAnswers = splitAnswer_(get('rooms'));
  const noRoom = roomAnswers.indexOf(NO_ROOM_ANSWER_) !== -1;
  const byName = {};
  rooms.forEach(function (r) { byName[r.name.toLowerCase()] = r; });
  const chosen = [];
  roomAnswers.filter(function (a) { return a !== NO_ROOM_ANSWER_; }).forEach(function (a) {
    const room = byName[a.toLowerCase()];
    if (room) chosen.push(room);
    else errors.push('"' + a + '" is not a room on the Rooms tab.');
  });
  if (noRoom && chosen.length) warnings.push('Both "none" and a room were chosen. The room will be booked.');
  if (!noRoom && !roomAnswers.length) warnings.push('No room was chosen.');

  const audience = answerKey_(AUDIENCE_ANSWERS_, get('audience'));
  if (!audience) errors.push('Who the event is for is missing or not recognized.');
  const tags = tagsFromAdvertiseAnswer_(get('advertise'));
  if (audience === 'private' && tags.length) {
    warnings.push('Private events are not advertised, so the advertising choices will be ignored.');
  }

  return {
    name: name,
    description: text('description'),
    email: text('email'),
    schedule: schedule,
    rooms: chosen,
    audience: audience,
    tags: audience === 'private' ? [] : tags,
    setupTime: text('setupTime') === 'Yes',
    support: splitAnswer_(get('support')),
    graphic: text('graphic') === 'Yes',
    errors: errors,
    warnings: warnings,
  };
}

/**
 * A last-date answer, unless the choice that leads to it says there isn't one
 * (declined). Covers an approver who edits the date but not the choice.
 */
function optionalDate_(declined, value, ignoredMessage, warnings) {
  if (declined && value) { warnings.push(ignoredMessage); return null; }
  return declined ? null : value;
}

// ---------------------------------------------------------------------------
// Room conflicts (pure)

/**
 * Each occurrence as { date, start, end } in epoch ms. toMs(ymd, 'HH:MM')
 * converts Las Vegas local time to epoch ms. All-day events run midnight to
 * midnight.
 */
function occurrenceIntervals_(s, toMs) {
  return scheduleDates_(s).map(function (d) {
    return s.kind === 'allday'
      ? { date: d, start: toMs(d, '00:00'), end: toMs(addDays_(d, 1), '00:00') }
      : { date: d, start: toMs(d, s.start), end: toMs(d, s.end) };
  });
}

/**
 * busyByRoom: { roomName: [{ start, end }] } in epoch ms.
 * Returns [{ room, dates, total }] for each room booked during any
 * occurrence; total is the number of occurrences checked.
 */
function roomConflicts_(intervals, busyByRoom) {
  return Object.keys(busyByRoom).map(function (room) {
    const busy = busyByRoom[room];
    const dates = intervals.filter(function (iv) {
      return busy.some(function (b) { return b.start < iv.end && iv.start < b.end; });
    }).map(function (iv) { return iv.date; });
    return { room: room, dates: dates, total: intervals.length };
  }).filter(function (c) { return c.dates.length; });
}

/** [start, end) split into windows of at most `days` days, as [startMs, endMs] pairs. */
function timeWindows_(startMs, endMs, days) {
  const out = [];
  for (let t = startMs; t < endMs; t += days * DAY_MS_) out.push([t, Math.min(t + days * DAY_MS_, endMs)]);
  return out;
}

// ---------------------------------------------------------------------------
// Preview text (pure)

/** 'Announcement only. Runs Sat, Jan 2, 2027 through ... in: Friday Flash ...' */
function describeAnnouncement_(request) {
  const s = request.schedule;
  const where = ADVERTISE_TAGS_.filter(function (t) { return request.tags.indexOf(t.tag) !== -1; }).map(function (t) { return t.option; });
  return 'Announcement only, no event. Runs ' + formatYmd_(s.first) + (s.last === s.first ? ' only' : ' through ' + formatYmd_(s.last)) +
    ' in: ' + where.join(', ');
}

/**
 * The approver's Preview cell. conflicts from roomConflicts_; unchecked is a
 * list of room names whose calendars couldn't be read.
 */
function previewText_(request, conflicts, unchecked) {
  const lines = [];
  request.errors.forEach(function (e) { lines.push('✖ ' + e); });
  const s = request.schedule;
  if (!validateSchedule_(s, null).errors.length) {
    lines.push(request.isAnnouncement ? describeAnnouncement_(request) : describeSchedule_(s));
    const dates = scheduleDates_(s);
    if (s.kind === 'repeating') {
      lines.push(dates.length + ' dates: ' + previewDates_(dates, PREVIEW_DATES_SHOWN_));
    }
  }
  conflicts.forEach(function (c) {
    lines.push('⚠ ' + c.room + ' is already booked on ' + previewDates_(c.dates, PREVIEW_DATES_SHOWN_) + '. ' +
      // A single or all-day event is one booking, however many days it spans.
      roomOutcome_(c.dates.length, s.kind === 'repeating' ? c.total : 1));
  });
  (unchecked || []).forEach(function (room) { lines.push('⚠ Could not check whether ' + room + ' is free.'); });
  request.warnings.forEach(function (w) { lines.push('⚠ ' + w); });
  if (request.setupTime) lines.push('⚠ Asked for extra time to set up or clean up. Contact them to arrange it.');
  return lines.join('\n');
}

/**
 * What the room will do if this is approved anyway. Google's rule (PLAN.md
 * R1): a room accepts a series if it's free for at least half the dates and
 * no more than 8 conflict, declining only the conflicting dates; otherwise
 * it declines the whole series.
 */
function roomOutcome_(conflicting, total) {
  if (total === 1) return 'If approved, the room will turn it down.';
  if (conflicting > 8 || conflicting * 2 > total) return 'If approved, the room will probably turn down the whole series.';
  return 'If approved, the room will turn down ' + (conflicting === 1 ? 'that date' : 'those dates') + ' only.';
}

/** 'R261205-3F9A': date received, then 4 random hex digits. */
function submissionId_(ymd, randomHex) {
  return 'R' + ymd.slice(2).replace(/-/g, '') + '-' + String(randomHex).replace(/-/g, '').slice(0, 4).toUpperCase();
}

// ---------------------------------------------------------------------------
// Google services

/**
 * Busy times for each room across [startMs, endMs), from the rooms' own
 * calendars. Returns { busy: { roomName: [{ start, end }] }, unchecked: [roomName] }.
 */
function fetchRoomBusy_(rooms, startMs, endMs) {
  const busy = {};
  const failed = {};
  rooms.forEach(function (r) { busy[r.name] = []; });
  if (!rooms.length || endMs <= startMs) return { busy: busy, unchecked: [] };
  timeWindows_(startMs, endMs, FREEBUSY_WINDOW_DAYS_).forEach(function (w) {
    const res = Calendar.Freebusy.query({
      timeMin: new Date(w[0]).toISOString(),
      timeMax: new Date(w[1]).toISOString(),
      timeZone: TIME_ZONE_,
      items: rooms.map(function (r) { return { id: r.email }; }),
    });
    const byEmail = {};
    Object.keys(res.calendars || {}).forEach(function (k) { byEmail[k.toLowerCase()] = res.calendars[k]; });
    rooms.forEach(function (r) {
      const cal = byEmail[r.email.toLowerCase()];
      if (!cal || (cal.errors && cal.errors.length)) { failed[r.name] = true; return; }
      (cal.busy || []).forEach(function (b) {
        busy[r.name].push({ start: Date.parse(b.start), end: Date.parse(b.end) });
      });
    });
  });
  return { busy: busy, unchecked: Object.keys(failed) };
}

function formatInZone_(date, pattern) { return Utilities.formatDate(date, TIME_ZONE_, pattern); }

function localToMs_(ymd, hm) {
  return Utilities.parseDate(ymd + ' ' + hm, TIME_ZONE_, 'yyyy-MM-dd HH:mm').getTime();
}

function intakeSheet_(ss) {
  const sheet = ss.getSheetByName(INTAKE_SHEET_);
  if (!sheet) throw new Error('No "' + INTAKE_SHEET_ + '" tab. Run buildForm first.');
  return sheet;
}

/** Shared state for processing rows: the sheet, its columns, rooms, and today's date. */
function intakeContext_(ss) {
  const sheet = intakeSheet_(ss);
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const cols = intakeColumns_(header);
  const missingScript = Object.keys(COL_).filter(function (k) { return !(k in cols.index); });
  if (missingScript.length) {
    throw new Error('The Intake tab is missing these columns: ' +
      missingScript.map(function (k) { return COL_[k]; }).join(', ') + '. Run verifyIntakeSchema.');
  }
  return {
    sheet: sheet,
    width: header.length,
    col: cols.index,
    rooms: readRooms_(ss),
    today: formatInZone_(new Date(), 'yyyy-MM-dd'),
  };
}

/**
 * Rows of the Intake tab, with date and time answers as the text the cell
 * shows. A Date from getValues() depends on the spreadsheet's timezone, and a
 * new spreadsheet can work in GMT at first: on 2026-12-22 a 7:00 PM request
 * was read as 11:00 AM the day before. What the cell shows is what the person
 * entered, whatever the timezone.
 */
function readIntakeRows_(ctx, firstRow, count) {
  const range = ctx.sheet.getRange(firstRow, 1, count, ctx.width);
  const shown = range.getDisplayValues();
  return range.getValues().map(function (row, r) {
    return row.map(function (value, c) { return c === ctx.col.timestamp ? value : shownDate_(value, shown[r][c]); });
  });
}

/** A date or time cell's shown text if it can be read, otherwise the value unchanged. */
function shownDate_(value, shown) {
  if (!(value && typeof value.getTime === 'function')) return value;
  return parseDateValue_(shown) || parseTimeValue_(shown) ? shown : value;
}

/** Read a row's request and room conflicts, and build its preview. */
function previewRow_(ctx, values) {
  const get = function (key) { return key in ctx.col ? values[ctx.col[key]] : ''; };
  const request = requestFromAnswers_(get, formatInZone_, ctx.rooms, ctx.today);
  let conflicts = [];
  let unchecked = [];
  if (request.rooms.length && !validateSchedule_(request.schedule, null).errors.length) {
    const intervals = occurrenceIntervals_(request.schedule, localToMs_)
      .filter(function (iv) { return iv.end > Date.now(); });
    if (intervals.length) {
      const fb = fetchRoomBusy_(request.rooms, intervals[0].start, intervals[intervals.length - 1].end);
      conflicts = roomConflicts_(intervals, fb.busy);
      unchecked = fb.unchecked;
    }
  }
  return { request: request, preview: previewText_(request, conflicts, unchecked) };
}

/**
 * Bring one row up to date: Approval defaults to Pending, a submission ID is
 * assigned once, and Pending rows get a fresh Preview. Returns a summary line.
 */
function processIntakeRow_(ctx, rowNumber, values, takenIds) {
  const cell = function (key) { return ctx.sheet.getRange(rowNumber, ctx.col[key] + 1); };
  const approval = String(values[ctx.col.approval] || '').trim();
  let id = String(values[ctx.col.id] || '').trim();

  if (!id) {
    const received = values[ctx.col.timestamp];
    const ymd = received instanceof Date ? formatInZone_(received, 'yyyy-MM-dd') : ctx.today;
    do { id = submissionId_(ymd, Utilities.getUuid()); } while (takenIds[id]);
    takenIds[id] = true;
    cell('id').setValue(id);
  }
  if (!approval) {
    cell('approval').setDataValidation(approvalRule_()).setValue('Pending');
  }
  if (approval && approval !== 'Pending') return 'Row ' + rowNumber + ' ' + id + ': ' + approval + ', left alone.';

  const result = previewRow_(ctx, values);
  cell('preview').setValue(result.preview);
  const status = result.request.errors.length ? result.request.errors.length + ' problem(s)' : 'ok';
  return 'Row ' + rowNumber + ' ' + id + ' "' + result.request.name + '": ' + status;
}

/** Add a timestamped line to a row's Notes cell, where operators will see it. */
function appendIntakeNote_(ctx, rowNumber, message) {
  const cell = ctx.sheet.getRange(rowNumber, ctx.col.notes + 1);
  const stamp = formatInZone_(new Date(), 'yyyy-MM-dd HH:mm');
  const old = String(cell.getValue() || '');
  cell.setValue((old ? old + '\n' : '') + stamp + ' ' + message);
}

// ---------------------------------------------------------------------------
// Entry points

/** Installable form-submit trigger (Triggers.js). Processes the new row. */
function onIntakeSubmit(e) {
  const ss = SpreadsheetApp.getActive();
  const ctx = intakeContext_(ss);
  const rowNumber = e && e.range ? e.range.getRow() : ctx.sheet.getLastRow();
  if (e && e.range && e.range.getSheet().getName() !== ctx.sheet.getName()) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const values = readIntakeRows_(ctx, rowNumber, 1)[0];
    processIntakeRow_(ctx, rowNumber, values, existingIds_(ctx));
  } catch (err) {
    appendIntakeNote_(ctx, rowNumber, 'Could not process this request: ' + err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Process every row: assign missing IDs and Pending states, and refresh the
 * Preview of every Pending row (after an approver edits one, say). Safe to
 * run any time; Approved and Rejected rows are never touched.
 */
function refreshIntake() {
  const ctx = intakeContext_(SpreadsheetApp.getActive());
  const last = ctx.sheet.getLastRow();
  if (last < 2) return report_('No requests yet.');
  const rows = readIntakeRows_(ctx, 2, last - 1);
  const taken = existingIds_(ctx, rows);
  const lines = [];
  rows.forEach(function (values, i) {
    const rowNumber = i + 2;
    if (isBlank_(values[ctx.col.timestamp])) return;
    try {
      lines.push(processIntakeRow_(ctx, rowNumber, values, taken));
    } catch (err) {
      appendIntakeNote_(ctx, rowNumber, 'Could not process this request: ' + err.message);
      lines.push('Row ' + rowNumber + ': FAILED, ' + err.message);
    }
  });
  return report_(lines.join('\n') || 'No requests yet.');
}

function existingIds_(ctx, rows) {
  const values = rows || (ctx.sheet.getLastRow() > 1
    ? ctx.sheet.getRange(2, 1, ctx.sheet.getLastRow() - 1, ctx.width).getValues() : []);
  const taken = {};
  values.forEach(function (r) { const id = String(r[ctx.col.id] || '').trim(); if (id) taken[id] = true; });
  return taken;
}

/** Check that the Intake tab has every column the code expects, and the timezone is right. */
function verifyIntakeSchema() {
  const ss = SpreadsheetApp.getActive();
  const sheet = intakeSheet_(ss);
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const cols = intakeColumns_(header);
  const lines = [];
  lines.push(cols.missing.length
    ? 'MISSING columns: ' + cols.missing.join(' | ')
    : 'All ' + Object.keys(intakeHeaders_()).length + ' expected columns found.');
  const tz = ss.getSpreadsheetTimeZone();
  lines.push(tz === TIME_ZONE_ ? 'Spreadsheet timezone is ' + tz + '.' : 'WRONG spreadsheet timezone: ' + tz + ', expected ' + TIME_ZONE_ + '.');
  lines.push(readRooms_(ss).length + ' room(s) on the Rooms tab.');
  return report_(lines.join('\n'));
}

/** Read-only: every request's ID, state, name, Preview, Notes and event, for checking from clasp run. */
function listIntake() {
  const ctx = intakeContext_(SpreadsheetApp.getActive());
  const last = ctx.sheet.getLastRow();
  if (last < 2) return report_('No requests yet.');
  return report_(ctx.sheet.getRange(2, 1, last - 1, ctx.width).getValues().map(function (r, i) {
    return 'Row ' + (i + 2) + ' ' + r[ctx.col.id] + ' [' + r[ctx.col.approval] + '] ' + r[ctx.col.name] +
      ' (' + r[ctx.col.rooms] + ')\n  ' + String(r[ctx.col.preview]).replace(/\n/g, '\n  ') +
      (r[ctx.col.notes] ? '\n  Notes: ' + String(r[ctx.col.notes]).replace(/\n/g, '\n         ') : '') +
      (r[ctx.col.link] ? '\n  Event: ' + r[ctx.col.link] + ' (approved by ' + r[ctx.col.approvedBy] + ')' : '');
  }).join('\n'));
}

/**
 * Correct the event name of a request that is still Pending, and say so in its
 * Notes. from must match the current name, so a stale plan can't overwrite an
 * edit someone made since.
 */
function renameRequest(id, from, to) {
  const ctx = intakeContext_(SpreadsheetApp.getActive());
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = readIntakeRows_(ctx, 2, Math.max(ctx.sheet.getLastRow() - 1, 1));
    const i = rows.findIndex(function (r) { return r[ctx.col.id] === id; });
    if (i === -1) throw new Error('No request ' + id + '.');
    if (String(rows[i][ctx.col.approval]).trim() !== 'Pending') throw new Error(id + ' is not Pending; change its calendar event instead.');
    if (String(rows[i][ctx.col.name]).trim() !== from) throw new Error(id + ' is named "' + rows[i][ctx.col.name] + '", not "' + from + '".');
    ctx.sheet.getRange(i + 2, ctx.col.name + 1).setValue(to);
    appendIntakeNote_(ctx, i + 2, 'Event name changed from "' + from + '" to "' + to + '".');
    return report_('Row ' + (i + 2) + ' ' + id + ': "' + from + '" -> "' + to + '"');
  } finally {
    lock.releaseLock();
  }
}
