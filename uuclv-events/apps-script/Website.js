/**
 * The website feed (PLAN.md Phase 4, D20, D21, D25, D26).
 *
 * rebuildEventCache() runs every 15 minutes. It reads the next 12 months of
 * the Member and Public calendars (never Private, D21), expanded into single
 * occurrences by Google, and:
 *
 *   1. writes every occurrence to the private "Event Cache" tab here, for
 *      checking and debugging;
 *   2. writes the website's lists (VIEW_SPECS_) into a separate *feed
 *      spreadsheet* shared "anyone with the link can view" (D25). The
 *      website reads that through gviz, so it must never hold anything
 *      private: no emails, no private events, no form responses;
 *   3. updates the "Website" tab here: last refresh, a "refresh now"
 *      checkbox, and things for the office to check (misspelled hashtags,
 *      rooms that turned an event down).
 *
 * Feed rows keep the 14-column shape events.js already reads (it uses
 * Event Name, Description, Start, End and Building Spaces), so the website
 * code doesn't change.
 *
 * A room counts as the event's location only on dates it accepted (D23).
 * In each list, a repeating series appears once, at its next date (D26).
 */

const CACHE_SHEET_ = 'Event Cache';
const WEBSITE_SHEET_ = 'Website';
const FEED_TITLE_ = 'UUCLV Events – Website Feed';
const CACHE_MONTHS_ = 12;
const WEBSITE_CALENDARS_ = [
  { key: 'member', setting: 'member calendar id', audience: 'Members and Friends' },
  { key: 'public', setting: 'public calendar id', audience: 'General Public' },
];

/** The website's lists. Each becomes a tab of the feed spreadsheet. */
const VIEW_SPECS_ = [
  { tab: 'All Upcoming', limit: 20 },
  { tab: 'Members', calendar: 'member', limit: 10 },
  { tab: 'Public', calendar: 'public', limit: 10 },
  { tab: 'Flash', tag: 'flash', limit: 20 },
  { tab: 'Worship', tag: 'sunday', limit: 20 },
  { tab: 'Socials', tag: 'social', limit: 20 },
];

/** The column layout events.js expects. Unused columns stay blank on purpose. */
const FEED_HEADER_ = ['Approver', 'Event Name', 'Description', 'Start', 'End', 'Target Audience',
  'Building Spaces', 'Advertise Where', 'Setup/Teardown', 'Needs Graphic?', 'Graphic',
  'Form Timestamp', 'Building Event ID', 'Website Event ID'];
const CACHE_HEADER_ = ['Calendar', 'Start', 'End', 'All day', 'Event', 'Where', 'Tags',
  'Unknown tags', 'Rooms that said no', 'Series ID', 'Event ID', 'Submission ID'];

const TIMED_FORMAT_ = 'ddd, mmm d, yyyy h:mm am/pm';
const DATE_FORMAT_ = 'ddd, mmm d, yyyy';

// ---------------------------------------------------------------------------
// Pure

/**
 * Calendar descriptions edited in the Calendar web app are HTML. Convert to
 * plain text: line breaks kept, links as "text (url)" unless the text is the
 * url, entities decoded.
 */
function htmlToText_(html) {
  let s = String(html || '');
  if (!/<[a-z!\/][^>]*>|&[a-z#0-9]+;/i.test(s)) return s;
  s = s.replace(/<a\b[^>]*href="([^"]*)"[^>]*>([\s\S]*?)<\/a>/gi, function (m, href, text) {
    const t = text.replace(/<[^>]+>/g, '').trim();
    const url = href.replace(/&amp;/g, '&');
    return !t || t === url || t === href ? url : t + ' (' + url + ')';
  });
  s = s.replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|h\d)>/gi, '\n').replace(/<li[^>]*>/gi, '• ');
  s = s.replace(/<[^>]+>/g, '');
  s = s.replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'").replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(+n); })
    .replace(/&amp;/g, '&');
  return s.replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
}

/**
 * A description without the lines the old script (before 2026-12-22) wrapped
 * around it: "Description:" on top, and "Contact email", "Target audience",
 * "Repeats" and "Approved by" at the end. Submitters' addresses must not
 * reach the website. Text without that ending is returned unchanged, so a
 * contact line someone wrote on purpose stays.
 */
function withoutOldSystemLines_(text) {
  const lines = String(text || '').replace(/\u00a0/g, ' ').split('\n');
  let end = lines.length;
  let signed = false;
  while (end > 0) {
    const line = lines[end - 1].trim();
    if (/^(Target audience|Approved by):/.test(line)) signed = true;
    else if (line && !/^(Contact email|Repeats):/.test(line)) break;
    end--;
  }
  if (!signed) return text;
  return lines.slice(0, end).join('\n').replace(/^\s*Description:[ \t]*\n?/, '').trim();
}

/**
 * One calendar occurrence -> a cache entry, or null for cancelled ones.
 * roomNames maps lowercased resource emails to Rooms-tab names. toMs is
 * localToMs_ (Las Vegas 'YYYY-MM-DD', 'HH:MM' -> epoch ms).
 */
function cacheEntry_(ev, calendar, roomNames, toMs) {
  if (ev.status === 'cancelled') return null;
  const parsed = parseHashtags_(htmlToText_(ev.description));
  const allDay = !!ev.start.date;
  let start, end;
  if (allDay) {
    start = { ymd: ev.start.date, hm: null, ms: toMs(ev.start.date, '00:00') };
    const lastDay = addDays_(ev.end.date, -1); // Calendar's end date is exclusive
    end = { ymd: lastDay, hm: null, ms: toMs(ev.end.date, '00:00') };
  } else {
    start = { ymd: ev.start.dateTime.slice(0, 10), hm: ev.start.dateTime.slice(11, 16), ms: Date.parse(ev.start.dateTime) };
    end = { ymd: ev.end.dateTime.slice(0, 10), hm: ev.end.dateTime.slice(11, 16), ms: Date.parse(ev.end.dateTime) };
  }
  const resources = (ev.attendees || []).filter(function (a) { return a.resource; });
  const nameOf = function (a) { return roomNames[String(a.email).toLowerCase()] || a.displayName || a.email; };
  const accepted = resources.filter(function (a) { return a.responseStatus === 'accepted'; }).map(nameOf);
  const declined = resources.filter(function (a) { return a.responseStatus === 'declined'; }).map(nameOf);
  const props = (ev.extendedProperties && ev.extendedProperties.private) || {};
  return {
    id: ev.id,
    seriesId: ev.recurringEventId || '',
    calendar: calendar.key,
    audience: calendar.audience,
    name: ev.summary || '(no title)',
    description: withoutOldSystemLines_(parsed.text),
    tags: parsed.tags,
    unknownTags: parsed.unknown,
    allDay: allDay,
    start: start,
    end: end,
    // Rooms only where they said yes (D23); with no rooms at all, the Location field (off-site addresses).
    where: resources.length ? accepted.join(', ') : (ev.location || ''),
    declinedRooms: declined,
    rooms: resources.map(function (a) { return { name: nameOf(a), status: a.responseStatus }; }),
    submissionId: props.uuclvSubmissionId || '',
  };
}

/** Entries for one list: filtered, in start order, each series once (D26), capped. */
function viewEntries_(entries, spec) {
  const seen = {};
  return entries
    .filter(function (e) { return !spec.calendar || e.calendar === spec.calendar; })
    .filter(function (e) { return !spec.tag || e.tags.indexOf(spec.tag) !== -1; })
    .slice().sort(function (a, b) { return a.start.ms - b.start.ms || (a.name < b.name ? -1 : 1); })
    .filter(function (e) {
      if (!e.seriesId) return true;
      if (seen[e.seriesId]) return false;
      seen[e.seriesId] = true;
      return true;
    })
    .slice(0, spec.limit);
}

/**
 * A feed row in FEED_HEADER_ order. Start and End are left as { ymd, hm }
 * for the writer to turn into dates; an all-day End is its last day.
 */
function feedRow_(e) {
  const advertise = ADVERTISE_TAGS_.filter(function (t) { return e.tags.indexOf(t.tag) !== -1; })
    .map(function (t) { return t.option; }).join(', ');
  return ['', e.name, e.description, e.start, e.end, e.audience, e.where, advertise, '', '', '', '', '', ''];
}

/** Lines for the Website tab's "things to check" list. */
function websiteProblems_(entries) {
  const out = [];
  const reported = {};
  entries.forEach(function (e) {
    const when = formatYmd_(e.start.ymd);
    if (e.unknownTags.length) {
      const key = 'tag|' + (e.seriesId || e.id);
      if (!reported[key]) {
        reported[key] = true;
        out.push('"' + e.name + '" (' + when + (e.seriesId ? ' and later' : '') + '): ' + e.unknownTags.join(', ') +
          ' is not a known tag. Use #flash, #sunday or #social.');
      }
    }
    e.declinedRooms.forEach(function (room) {
      out.push('"' + e.name + '" (' + when + '): ' + room + ' said no (already booked), so no room is shown for that date.');
    });
  });
  return out;
}

// ---------------------------------------------------------------------------
// Google services

/** Every occurrence on one calendar in [from, until), as cache entries. */
function fetchCalendarEntries_(id, cal, rooms, from, until) {
  const roomNames = {};
  rooms.forEach(function (r) { roomNames[r.email.toLowerCase()] = r.name; });
  const entries = [];
  let pageToken;
  do {
    const page = Calendar.Events.list(id, {
      singleEvents: true, orderBy: 'startTime', timeMin: from.toISOString(), timeMax: until.toISOString(),
      timeZone: TIME_ZONE_, maxResults: 2500, pageToken: pageToken,
    });
    (page.items || []).forEach(function (ev) {
      const entry = cacheEntry_(ev, cal, roomNames, localToMs_);
      if (entry) entries.push(entry);
    });
    pageToken = page.nextPageToken;
  } while (pageToken);
  return entries;
}

/** Every occurrence on the website calendars from `from` to 12 months out. Never the Private calendar (D21). */
function fetchWebsiteEntries_(config, rooms, from) {
  const until = new Date(localToMs_(addMonths_(formatInZone_(from, 'yyyy-MM-dd'), CACHE_MONTHS_), '00:00'));
  let entries = [];
  WEBSITE_CALENDARS_.forEach(function (cal) {
    const id = config[cal.setting];
    if (!id) throw new Error('Config has no ' + cal.setting + '.');
    entries = entries.concat(fetchCalendarEntries_(id, cal, rooms, from, until));
  });
  return entries.sort(function (a, b) { return a.start.ms - b.start.ms; });
}

function toSheetDate_(point) {
  return Utilities.parseDate(point.ymd + ' ' + (point.hm || '00:00'), TIME_ZONE_, 'yyyy-MM-dd HH:mm');
}

/**
 * Replace a tab's contents with header + rows, overwriting in place and
 * clearing leftovers afterwards, so a reader never sees it empty.
 * dateCols: 0-based columns holding { ymd, hm } points; allDay(row) says
 * whether a row's dates are date-only.
 */
function writeTable_(sheet, header, rows, dateCols, allDay) {
  const values = [header].concat(rows.map(function (r) {
    return r.map(function (v, c) { return dateCols.indexOf(c) !== -1 && v && v.ymd ? toSheetDate_(v) : v; });
  }));
  if (sheet.getMaxRows() < values.length) sheet.insertRowsAfter(sheet.getMaxRows(), values.length - sheet.getMaxRows());
  if (sheet.getMaxColumns() < header.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), header.length - sheet.getMaxColumns());
  // Formats first: text columns as plain text, so Sheets never turns "1/2" in a title into a date.
  sheet.getRange(1, 1, values.length, header.length).setNumberFormats(values.map(function (r, i) {
    return header.map(function (h, c) {
      if (i === 0 || dateCols.indexOf(c) === -1) return '@';
      return allDay(i - 1) ? DATE_FORMAT_ : TIMED_FORMAT_;
    });
  }));
  sheet.getRange(1, 1, values.length, header.length).setValues(values);
  const extra = sheet.getMaxRows() - values.length;
  if (extra > 0) sheet.getRange(values.length + 1, 1, extra, sheet.getMaxColumns()).clearContent();
  sheet.setFrozenRows(1);
}

function sheetNamed_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }

function feedSpreadsheet_(config) {
  const id = config['feed spreadsheet id'];
  if (!id) throw new Error('No website feed spreadsheet yet. Run createFeedSpreadsheet.');
  return SpreadsheetApp.openById(id);
}

// ---------------------------------------------------------------------------
// Entry points

/** Time-driven trigger (every 15 minutes) and the Website tab's checkbox. */
function rebuildEventCache() {
  const ss = SpreadsheetApp.getActive();
  const config = readConfig_(ss);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return report_('Another refresh is running; skipped.');
  try {
    const entries = fetchWebsiteEntries_(config, readRooms_(ss), new Date());
    const feed = feedSpreadsheet_(config);
    const empty = [];
    const counts = VIEW_SPECS_.map(function (spec) {
      const list = viewEntries_(entries, spec);
      if (spec.calendar && !list.length) empty.push(spec.tab); // the tag lists may well be empty
      writeTable_(sheetNamed_(feed, spec.tab), FEED_HEADER_, list.map(feedRow_), [3, 4],
        function (i) { return list[i].allDay; });
      return spec.tab + ' ' + list.length;
    });
    const stray = feed.getSheetByName('Sheet1');
    if (stray && feed.getSheets().length > 1) feed.deleteSheet(stray);

    writeTable_(sheetNamed_(ss, CACHE_SHEET_), CACHE_HEADER_, entries.map(function (e) {
      return [e.audience, e.start, e.end, e.allDay ? 'yes' : '', e.name, e.where, e.tags.map(function (t) { return '#' + t; }).join(' '),
        e.unknownTags.join(' '), e.declinedRooms.join(', '), e.seriesId, e.id, e.submissionId];
    }), [1, 2], function (i) { return entries[i].allDay; });

    const problems = websiteProblems_(entries);
    writeWebsiteStatus_(ss, feed, entries.length, problems);
    recordRebuild_(empty);
    return report_(entries.length + ' occurrences cached. Lists: ' + counts.join(', ') + '. ' +
      problems.length + ' thing(s) to check. Feed: ' + feed.getUrl());
  } catch (err) {
    recordRebuildError_(err); // for the alert email (Health.js)
    throw err;
  } finally {
    lock.releaseLock();
  }
}

/** The private Website tab: refresh checkbox, last refresh, feed link, things to check. */
function writeWebsiteStatus_(ss, feed, count, problems) {
  const sheet = sheetNamed_(ss, WEBSITE_SHEET_);
  const rows = [
    ['Refresh the website now', false],
    ['Last refreshed', formatInZone_(new Date(), 'EEE, MMM d, yyyy h:mm a')],
    ['Events in the next ' + CACHE_MONTHS_ + ' months', count],
    ['Website feed spreadsheet', feed.getUrl()],
    ['', ''],
    ['Things to check', problems.length ? '' : 'Nothing right now.'],
  ].concat(problems.map(function (p) { return ['', p]; }));
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  sheet.getRange('B1').insertCheckboxes();
  sheet.getRange('A1:A6').setFontWeight('bold');
  const extra = sheet.getMaxRows() - rows.length;
  if (extra > 0) sheet.getRange(rows.length + 1, 1, extra, 2).clearContent();
}

/** Called by the edit trigger when someone ticks the Website tab's checkbox. */
function handleWebsiteEdit_(e) {
  if (e.range.getA1Notation() !== 'B1' || e.range.getValue() !== true) return;
  try {
    rebuildEventCache();
  } catch (err) {
    e.range.getSheet().getRange('B2').setValue('Refresh failed: ' + err.message);
    e.range.setValue(false);
  }
}

/**
 * Create the website feed spreadsheet (D25), once: owned by automation@, in
 * the Admin "Automation" folder, readable by anyone with the link, and
 * holding nothing but the website's lists. Then fill it.
 */
function createFeedSpreadsheet() {
  const ss = SpreadsheetApp.getActive();
  const config = readConfig_(ss);
  if (config['feed spreadsheet id']) throw new Error('A feed spreadsheet already exists (Config "Feed spreadsheet ID").');
  const feed = SpreadsheetApp.create(calendarDisplayName_(FEED_TITLE_, ss.getName()));
  feed.setSpreadsheetTimeZone(TIME_ZONE_);
  const file = Drive.Files.get(feed.getId(), { fields: 'parents', supportsAllDrives: true });
  Drive.Files.update({}, feed.getId(), null, {
    addParents: docsFolderId_(ss, config), removeParents: (file.parents || []).join(','), supportsAllDrives: true,
  });
  Drive.Permissions.create({ type: 'anyone', role: 'reader' }, feed.getId(), { supportsAllDrives: true });
  setConfigValue_(ss, 'Feed spreadsheet ID', feed.getId());
  return report_('Created ' + feed.getUrl() + ' (anyone with the link can view).\n' + rebuildEventCache());
}
