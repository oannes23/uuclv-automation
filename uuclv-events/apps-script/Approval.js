/**
 * Approval: setting a row to Approved puts the event on the calendar
 * (PLAN.md Phase 3).
 *
 * onIntakeEdit_ (via the onSpreadsheetEdit trigger, runs as automation@) looks at
 * every row an edit touched, so pasting "Approved" down many rows works; it
 * never relies on e.value, which is empty for multi-cell edits.
 *
 * For each newly Approved row: check the editor is on the Config
 * "Approvers" list (D11), re-read the row with requestFromAnswers_ (the
 * approver may have edited it, D7), create one event on the audience's
 * calendar (D14) with the rooms as attendees (D15), the advertising hashtags
 * in the description (D13) and the submission ID in its private extended
 * properties. Then wait briefly for the rooms to answer and note any dates
 * they turned down (D23), and email the submitter (D9) and, for setup-time
 * requests, the office (D22).
 *
 * Anything that stops an approval puts the row back to Pending with the
 * reason in Notes, because nobody reads the script logs.
 *
 * Calendar is the source of truth (D12): once an event exists, changing the
 * row never edits or deletes it.
 */

const AUDIENCE_CALENDAR_SETTING_ = {
  member: 'member calendar id',
  public: 'public calendar id',
  private: 'private calendar id',
  announcement: 'announcements calendar id',
};
const ROOM_WAIT_TRIES_ = 10;
const ROOM_WAIT_MS_ = 2000;
const OFFICE_NAME_ = 'UUCLV Church Office';

// ---------------------------------------------------------------------------
// Pure

/** Config "Approvers" text -> lowercased emails. */
function approverList_(text) {
  return String(text || '').split(/[\s,;]+/).map(function (x) { return x.trim().toLowerCase(); })
    .filter(function (x) { return x; });
}

/** The Calendar API event resource for an approved request. */
function eventResource_(request, meta) {
  const s = request.schedule;
  const ev = {
    summary: request.name,
    description: appendTags_(request.description, request.tags),
    attendees: request.rooms.map(function (r) { return { email: r.email, resource: true }; }),
    guestsCanModify: false,
    transparency: request.isAnnouncement ? 'transparent' : 'opaque', // an announcement never makes anyone busy
    extendedProperties: {
      private: {
        uuclvSubmissionId: meta.id,
        uuclvApprovedBy: meta.approver,
        uuclvRequester: request.email,
        uuclvSetupTime: request.setupTime ? 'yes' : 'no',
      },
    },
  };
  if (s.kind === 'allday') {
    ev.start = { date: s.first };
    ev.end = { date: addDays_(s.last, 1) }; // end date is exclusive
  } else {
    // A series must start on its first real occurrence: Google always counts
    // the start as an occurrence, matching the rule or not.
    const day = s.kind === 'single' ? s.date : scheduleDates_(s)[0];
    ev.start = { dateTime: day + 'T' + s.start + ':00', timeZone: TIME_ZONE_ };
    ev.end = { dateTime: day + 'T' + s.end + ':00', timeZone: TIME_ZONE_ };
    if (s.kind === 'repeating') ev.recurrence = [rruleFor_(s)];
  }
  return ev;
}

/** An event's (or instance's) local start date, 'YYYY-MM-DD'. */
function eventStartDate_(ev) {
  return String(ev.start.date || ev.start.dateTime).slice(0, 10);
}

/** True while any room on the event hasn't answered. */
function roomsStillDeciding_(attendees, rooms) {
  const emails = rooms.map(function (r) { return r.email.toLowerCase(); });
  return (attendees || []).some(function (a) {
    return emails.indexOf(String(a.email).toLowerCase()) !== -1 && a.responseStatus === 'needsAction';
  });
}

/**
 * How each room answered, across occurrences [{ date, attendees }].
 * Returns [{ room, declined: [dates], waiting: [dates], total }].
 * A room missing from an occurrence's attendees was removed from that date
 * by hand, and is skipped for it.
 */
function roomOutcomes_(occurrences, rooms) {
  return rooms.map(function (r) {
    const out = { room: r.name, declined: [], waiting: [], total: 0 };
    occurrences.forEach(function (occ) {
      const a = (occ.attendees || []).filter(function (x) {
        return String(x.email).toLowerCase() === r.email.toLowerCase();
      })[0];
      if (!a) return;
      out.total++;
      if (a.responseStatus === 'declined') out.declined.push(occ.date);
      else if (a.responseStatus !== 'accepted') out.waiting.push(occ.date);
    });
    out.declined.sort();
    out.waiting.sort();
    return out;
  });
}

/** Notes lines describing room answers, for the approver. */
function roomOutcomeNotes_(outcomes) {
  return outcomes.map(function (o) {
    if (o.total && o.declined.length === o.total) {
      return '⚠ ' + o.room + ' turned this down (already booked). The event is on the calendar without that room.';
    }
    if (o.declined.length) {
      return '⚠ ' + o.room + ' turned down ' + previewDates_(o.declined, PREVIEW_DATES_SHOWN_) +
        ' (already booked). Its other dates are booked.';
    }
    if (o.waiting.length) return o.room + ' had not answered yet. Check the event in Google Calendar.';
    return 'Booked ' + o.room + '.';
  });
}

/** The approval email to the submitter: { subject, body }. */
function approvalEmail_(request, outcomes) {
  if (request.isAnnouncement) {
    return {
      subject: 'Approved: ' + request.name,
      body: ['Hello,', '', 'Your announcement has been approved:', '', request.name, describeAnnouncement_(request), '',
        'To change or stop it, reply to this email or write to ' + OFFICE_EMAIL_ + '.', '', OFFICE_NAME_].join('\n'),
    };
  }
  const s = request.schedule;
  const lines = ['Hello,', '', 'Your event request has been approved and is on the church calendar:', '',
    request.name, describeSchedule_(s)];
  if (s.kind === 'repeating') {
    const dates = scheduleDates_(s);
    lines.push(dates.length + ' dates: ' + previewDates_(dates, PREVIEW_DATES_SHOWN_));
  }
  lines.push(request.rooms.length
    ? 'Room: ' + joinList_(request.rooms.map(function (r) { return r.name; }))
    : 'Room: none (off-site or online)');

  const declined = outcomes.filter(function (o) { return o.declined.length; });
  if (declined.length) {
    lines.push('');
    declined.forEach(function (o) {
      lines.push(o.declined.length === o.total
        ? 'Please note: the ' + o.room + ' is already booked at that time.'
        : 'Please note: the ' + o.room + ' is already booked on ' + joinList_(o.declined.map(function (d) { return formatYmd_(d, false); })) + '.');
    });
    lines.push('The church office will contact you about this.');
  }
  if (request.setupTime) {
    lines.push('', 'You asked for extra time to set up or clean up. The church office will contact you to arrange it.');
  }
  lines.push('', 'To change or cancel your event, or to skip a date, reply to this email or write to ' + OFFICE_EMAIL_ + '.',
    '', OFFICE_NAME_);
  return { subject: 'Approved: ' + request.name, body: lines.join('\n') };
}

/** The office's heads-up for a setup-time request (D22): { subject, body }. */
function setupTimeEmail_(request, id, link) {
  return {
    subject: 'Setup time requested: ' + request.name,
    body: [
      request.name + ' (' + id + ') was approved, and asked for extra time to set up or clean up.',
      '', describeSchedule_(request.schedule),
      'Contact: ' + (request.email || 'no email given'),
      '', 'Arrange the time with them, then adjust the event or add a booking in Google Calendar:',
      link,
    ].join('\n'),
  };
}

// ---------------------------------------------------------------------------
// Google services

/** Create the event and report how the rooms answered. */
function createApprovedEvent_(calendarId, resource, rooms) {
  const ev = Calendar.Events.insert(resource, calendarId, { sendUpdates: 'none' });
  return awaitRoomAnswers_(calendarId, ev, rooms);
}

/**
 * Wait briefly for an event's rooms to answer: { event, outcomes }. window
 * ({ timeMin, timeMax }) limits which dates of a series are checked; a series
 * with no end needs one.
 */
function awaitRoomAnswers_(calendarId, ev, rooms, window) {
  let current = ev;
  for (let i = 0; i < ROOM_WAIT_TRIES_ && rooms.length && roomsStillDeciding_(current.attendees, rooms); i++) {
    Utilities.sleep(ROOM_WAIT_MS_);
    current = Calendar.Events.get(calendarId, ev.id);
  }
  let occurrences;
  if (ev.recurrence) {
    // Declined dates become exceptions with their own attendee answers (PLAN.md R1).
    const items = [];
    let pageToken;
    do {
      const page = Calendar.Events.instances(calendarId, ev.id,
        Object.assign({ timeZone: TIME_ZONE_, maxResults: 2500, pageToken: pageToken }, window));
      Array.prototype.push.apply(items, page.items || []);
      pageToken = page.nextPageToken;
    } while (pageToken);
    occurrences = items.map(function (it) { return { date: eventStartDate_(it), attendees: it.attendees }; });
  } else {
    occurrences = [{ date: eventStartDate_(current), attendees: current.attendees }];
  }
  return { event: current, outcomes: roomOutcomes_(occurrences, rooms) };
}

/**
 * An event already created for this submission (a repeated trigger, say), or
 * null. A series' exceptions (such as dates a room declined) inherit its
 * extended properties, so prefer the item that isn't an exception.
 */
function findEventForSubmission_(calendarId, id) {
  const items = Calendar.Events.list(calendarId, { privateExtendedProperty: 'uuclvSubmissionId=' + id }).items || [];
  return items.filter(function (e) { return !e.recurringEventId; })[0] || items[0] || null;
}

function sendMail_(to, message, replyTo) {
  MailApp.sendEmail({ to: to, replyTo: replyTo, name: OFFICE_NAME_, subject: message.subject, body: message.body });
}

/**
 * Approve one row as `approver`. Returns a summary line. Puts the row back
 * to Pending, with the reason in Notes, if it can't be approved.
 */
function approveRow_(ctx, config, rowNumber, values, approver) {
  const cell = function (key) { return ctx.sheet.getRange(rowNumber, ctx.col[key] + 1); };
  const id = String(values[ctx.col.id] || '').trim();
  const backToPending = function (reason) {
    cell('approval').setValue('Pending');
    appendIntakeNote_(ctx, rowNumber, 'Not approved: ' + reason);
    return 'Row ' + rowNumber + ': not approved, ' + reason;
  };

  if (!approver) return backToPending('could not tell who set it to Approved. Please set it to Approved again.');
  if (approverList_(config['approvers']).indexOf(approver.toLowerCase()) === -1) {
    return backToPending(approver + ' is not on the Approvers list in Config.');
  }
  if (!id) return backToPending('this row has no submission ID. Run refreshIntake, then approve again.');

  const get = function (key) { return key in ctx.col ? values[ctx.col[key]] : ''; };
  const request = requestFromAnswers_(get, formatInZone_, ctx.rooms, ctx.today);
  if (request.errors.length) return backToPending(request.errors.join(' '));
  const calendarId = config[AUDIENCE_CALENDAR_SETTING_[request.audience]];
  if (!calendarId) return backToPending('Config has no ' + AUDIENCE_CALENDAR_SETTING_[request.audience] + '.');

  const existing = findEventForSubmission_(calendarId, id);
  if (existing) {
    cell('link').setValue(existing.htmlLink);
    return 'Row ' + rowNumber + ' ' + id + ': event already existed, linked it.';
  }

  const resource = eventResource_(request, { id: id, approver: approver });
  const created = createApprovedEvent_(calendarId, resource, request.rooms);
  // Write the link first: if anything below fails, the row still shows the event exists.
  cell('link').setValue(created.event.htmlLink);
  cell('approvedBy').setValue(approver);
  const notes = roomOutcomeNotes_(created.outcomes);

  if (request.email) {
    try {
      sendMail_(request.email, approvalEmail_(request, created.outcomes), config['admin email'] || OFFICE_EMAIL_);
      notes.push('Emailed ' + request.email + '.');
    } catch (err) {
      notes.push('⚠ Could not email ' + request.email + ': ' + err.message);
    }
  }
  if (request.setupTime && config['admin email']) {
    try {
      sendMail_(config['admin email'], setupTimeEmail_(request, id, created.event.htmlLink), request.email || undefined);
      notes.push('Told ' + config['admin email'] + ' about the setup time.');
    } catch (err) {
      notes.push('⚠ Could not email ' + config['admin email'] + ' about the setup time: ' + err.message);
    }
  }
  appendIntakeNote_(ctx, rowNumber, 'Approved by ' + approver + '. ' + notes.join(' '));
  return 'Row ' + rowNumber + ' ' + id + ' "' + request.name + '": approved. ' + notes.join(' ');
}

/** React to a row's Approval cell after an edit. Returns a summary line or ''. */
function handleApprovalState_(ctx, config, rowNumber, values, editor) {
  const state = String(values[ctx.col.approval] || '').trim();
  const link = String(values[ctx.col.link] || '').trim();
  if (state === 'Approved' && !link) return approveRow_(ctx, config, rowNumber, values, editor);
  if (state !== 'Approved' && link) {
    appendIntakeNote_(ctx, rowNumber, 'Set to ' + (state || 'blank') + ', but the calendar event was not changed. ' +
      'To cancel it, delete it in Google Calendar.');
    return 'Row ' + rowNumber + ': event exists, left alone.';
  }
  if (state === 'Pending') return processIntakeRow_(ctx, rowNumber, values, {});
  return '';
}

// ---------------------------------------------------------------------------
// Entry points

/**
 * Installable edit trigger (Triggers.js), running as automation@: Intake
 * edits here, the Website tab's refresh checkbox in Website.js.
 */
function onSpreadsheetEdit(e) {
  if (!e || !e.range) return;
  const name = e.range.getSheet().getName();
  if (name === INTAKE_SHEET_) onIntakeEdit_(e);
  else if (name === WEBSITE_SHEET_) handleWebsiteEdit_(e);
}

function onIntakeEdit_(e) {
  const ss = e.range.getSheet().getParent();
  const ctx = intakeContext_(ss);
  const firstRow = Math.max(2, e.range.getRow());
  const lastRow = e.range.getLastRow();
  if (lastRow < firstRow) return;

  const firstCol = e.range.getColumn() - 1; // 0-based, like ctx.col
  const lastCol = e.range.getLastColumn() - 1;
  const touches = function (index) { return index >= firstCol && index <= lastCol; };
  const approvalEdited = touches(ctx.col.approval);
  const scriptCols = Object.keys(COL_).map(function (k) { return ctx.col[k]; });
  let answersEdited = false;
  for (let c = firstCol; c <= lastCol; c++) if (scriptCols.indexOf(c) === -1) answersEdited = true;
  if (!approvalEdited && !answersEdited) return;

  const editor = e.user && e.user.getEmail ? e.user.getEmail() : '';
  const config = readConfig_(ss);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const rows = readIntakeRows_(ctx, firstRow, lastRow - firstRow + 1);
    rows.forEach(function (values, i) {
      const rowNumber = firstRow + i;
      if (isBlank_(values[ctx.col.timestamp])) return;
      try {
        if (approvalEdited) {
          handleApprovalState_(ctx, config, rowNumber, values, editor);
        } else if (String(values[ctx.col.approval]).trim() === 'Pending') {
          // An approver corrected an answer: refresh the preview (D7).
          processIntakeRow_(ctx, rowNumber, values, {});
        }
      } catch (err) {
        appendIntakeNote_(ctx, rowNumber, 'Something went wrong: ' + err.message);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Approve a row by number, as whoever runs this (who must be on the
 * Approvers list). The same as choosing Approved in the sheet; handy from
 * the script editor or clasp run.
 */
function approveRow(rowNumber) {
  const ss = SpreadsheetApp.getActive();
  const ctx = intakeContext_(ss);
  const values = readIntakeRows_(ctx, rowNumber, 1)[0];
  if (String(values[ctx.col.link] || '').trim()) return report_('Row ' + rowNumber + ' already has an event.');
  ctx.sheet.getRange(rowNumber, ctx.col.approval + 1).setValue('Approved');
  values[ctx.col.approval] = 'Approved';
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return report_(approveRow_(ctx, readConfig_(ss), rowNumber, values, Session.getEffectiveUser().getEmail()));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Limit the Approval column to the Config "Approvers" (D11, first line of
 * defense; the trigger's own check is the real one). Safe to re-run after
 * changing the list.
 */
function protectApprovalColumn() {
  const ss = SpreadsheetApp.getActive();
  const ctx = intakeContext_(ss);
  const description = 'Approval column: only the Config "Approvers" can change it';
  ctx.sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(function (p) {
    if (p.getDescription() === description) p.remove();
  });
  const protection = ctx.sheet.getRange(1, ctx.col.approval + 1, ctx.sheet.getMaxRows(), 1).protect()
    .setDescription(description);
  if (protection.canDomainEdit()) protection.setDomainEdit(false);
  protection.removeEditors(protection.getEditors());
  const approvers = approverList_(readConfig_(ss)['approvers']);
  protection.addEditors(approvers);
  return report_('Approval column protected. Editors: ' +
    protection.getEditors().map(function (u) { return u.getEmail(); }).join(', '));
}
