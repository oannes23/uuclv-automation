/**
 * Event schedules: from form answers to a normalized schedule, the Google
 * Calendar recurrence rule for it, the list of dates it produces, and a
 * plain-English description for the approver.
 *
 * Everything here is pure. Dates are 'YYYY-MM-DD' strings and times 'HH:MM'
 * (24-hour) strings, both in Las Vegas local time. Date math runs on UTC
 * midnights internally, so daylight saving never shifts a date. No Google
 * services, so all of it is unit-tested in Node.
 *
 * Schedule shapes:
 *   { kind: 'single',    date, start, end }
 *   { kind: 'allday',    first, last }                      // last >= first
 *   { kind: 'repeating', freq: 'weekly'|'biweekly'|'monthly',
 *     days: [0-6, Sunday = 0], weeks: [1-5 or -1 for last]  // weeks: monthly only
 *     first, until, start, end }
 */

const MAX_REPEAT_MONTHS_ = 12;
const RRULE_DAYS_ = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];
const DAY_NAMES_ = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTH_ABBR_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const WEEK_NAMES_ = { 1: 'first', 2: 'second', 3: 'third', 4: 'fourth', 5: 'fifth', '-1': 'last' };
const DAY_MS_ = 86400000;

// ---------------------------------------------------------------------------
// Date arithmetic on 'YYYY-MM-DD'

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function ymdToMs_(ymd) {
  const p = ymd.split('-').map(Number);
  return Date.UTC(p[0], p[1] - 1, p[2]);
}

function msToYmd_(ms) {
  const d = new Date(ms);
  return d.getUTCFullYear() + '-' + pad2_(d.getUTCMonth() + 1) + '-' + pad2_(d.getUTCDate());
}

function addDays_(ymd, n) { return msToYmd_(ymdToMs_(ymd) + n * DAY_MS_); }

function weekdayOf_(ymd) { return new Date(ymdToMs_(ymd)).getUTCDay(); }

function daysInMonth_(year, month1) { return new Date(Date.UTC(year, month1, 0)).getUTCDate(); }

/** Same day-of-month n months later, clamped to the month's length (Jan 31 + 1 = Feb 28). */
function addMonths_(ymd, n) {
  const p = ymd.split('-').map(Number);
  const total = p[0] * 12 + (p[1] - 1) + n;
  const y = Math.floor(total / 12);
  const m1 = (total % 12) + 1;
  return y + '-' + pad2_(m1) + '-' + pad2_(Math.min(p[2], daysInMonth_(y, m1)));
}

/** The nth (1-5) or last (-1) given weekday of a month, or null if it doesn't exist. */
function nthWeekdayOfMonth_(year, month1, weekday, n) {
  const len = daysInMonth_(year, month1);
  let day;
  if (n === -1) {
    const lastWd = new Date(Date.UTC(year, month1 - 1, len)).getUTCDay();
    day = len - ((lastWd - weekday + 7) % 7);
  } else {
    const firstWd = new Date(Date.UTC(year, month1 - 1, 1)).getUTCDay();
    day = 1 + ((weekday - firstWd + 7) % 7) + (n - 1) * 7;
    if (day > len) return null;
  }
  return year + '-' + pad2_(month1) + '-' + pad2_(day);
}

// ---------------------------------------------------------------------------
// Parsing raw cell values (typed sheet values or text an approver typed)

/**
 * A sheet cell -> 'YYYY-MM-DD', or null. `formatDate(date, pattern)` formats a
 * Date in the spreadsheet's timezone (Utilities.formatDate in production).
 */
function parseDateValue_(value, formatDate) {
  if (value instanceof Date || (value && typeof value.getTime === 'function')) {
    return isNaN(value.getTime()) ? null : formatDate(value, 'yyyy-MM-dd');
  }
  const s = String(value === null || value === undefined ? '' : value).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return validYmd_(+m[1], +m[2], +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return validYmd_(+m[3], +m[1], +m[2]);
  return null;
}

function validYmd_(y, m1, d) {
  if (m1 < 1 || m1 > 12 || d < 1 || d > daysInMonth_(y, m1)) return null;
  return y + '-' + pad2_(m1) + '-' + pad2_(d);
}

/**
 * A sheet cell -> 'HH:MM' (24-hour), or null. Accepts typed time values and
 * text like '7:00 PM', '7pm', '7:30 p.m.', '19:00', '19:00:00'.
 *
 * Typed values are formatted in the spreadsheet's timezone rather than read
 * with getHours(), which would add a minutes-long error from the 1899
 * historical timezone offset that Sheets uses for time-only values whenever
 * the script and spreadsheet timezones differ.
 */
function parseTimeValue_(value, formatDate) {
  if (value instanceof Date || (value && typeof value.getTime === 'function')) {
    return isNaN(value.getTime()) ? null : formatDate(value, 'HH:mm');
  }
  const s = String(value === null || value === undefined ? '' : value).trim().toLowerCase();
  const m = s.match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*(am|pm|a\.m\.|p\.m\.)?$/);
  if (!m) return null;
  let h = +m[1];
  const min = m[2] ? +m[2] : 0;
  const meridiem = m[3] ? m[3].charAt(0) : null;
  if (min > 59) return null;
  if (meridiem) {
    if (h < 1 || h > 12) return null;
    if (meridiem === 'p' && h !== 12) h += 12;
    if (meridiem === 'a' && h === 12) h = 0;
  } else if (h > 23 || !m[2]) {
    return null; // a bare "7" is ambiguous
  }
  return pad2_(h) + ':' + pad2_(min);
}

/** 'Monday, Wednesday' -> [1, 3]. Unknown words are ignored. */
function parseDays_(answer) {
  const s = String(answer || '').toLowerCase();
  return DAY_NAMES_.map(function (name, i) { return s.indexOf(name.toLowerCase()) !== -1 ? i : -1; })
    .filter(function (i) { return i !== -1; });
}

/** 'First, Third, Last' -> [1, 3, -1]. */
function parseWeeks_(answer) {
  const s = String(answer || '').toLowerCase();
  return [1, 2, 3, 4, 5, -1].filter(function (n) {
    return new RegExp('\\b' + WEEK_NAMES_[n] + '\\b').test(s);
  });
}

// ---------------------------------------------------------------------------
// Repeat limits, dates, and recurrence rules

/** Last allowed date for a series starting on `first`: 12 months, less one day. */
function repeatCap_(first) { return addDays_(addMonths_(first, MAX_REPEAT_MONTHS_), -1); }

/**
 * Apply the 12-month cap (PLAN.md D5). Blank means "as long as allowed".
 * Returns { until, capped } where capped means a requested date was shortened.
 */
function capUntil_(first, requested) {
  const cap = repeatCap_(first);
  if (!requested) return { until: cap, capped: false };
  return requested > cap ? { until: cap, capped: true } : { until: requested, capped: false };
}

/** Every date the schedule occupies, in order. All-day events list each day. */
function scheduleDates_(s) {
  if (s.kind === 'single') return [s.date];
  if (s.kind === 'allday') {
    const out = [];
    for (let d = s.first; d <= s.last; d = addDays_(d, 1)) out.push(d);
    return out;
  }
  return s.freq === 'monthly' ? monthlyDates_(s) : weeklyDates_(s);
}

function weeklyDates_(s) {
  const out = [];
  let anchorWeek = null; // index of the Sunday-starting week holding the first date
  for (let d = s.first; d <= s.until; d = addDays_(d, 1)) {
    if (s.days.indexOf(weekdayOf_(d)) === -1) continue;
    const week = Math.floor((ymdToMs_(d) / DAY_MS_ + 4) / 7); // epoch day 0 was a Thursday
    if (anchorWeek === null) anchorWeek = week;
    if (s.freq === 'biweekly' && (week - anchorWeek) % 2 !== 0) continue;
    out.push(d);
  }
  return out;
}

function monthlyDates_(s) {
  const seen = {};
  const out = [];
  const start = s.first.split('-').map(Number);
  const end = s.until.split('-').map(Number);
  for (let y = start[0], m = start[1]; y < end[0] || (y === end[0] && m <= end[1]);) {
    s.weeks.forEach(function (n) {
      s.days.forEach(function (wd) {
        const d = nthWeekdayOfMonth_(y, m, wd, n);
        if (d && d >= s.first && d <= s.until && !seen[d]) { seen[d] = true; out.push(d); }
      });
    });
    if (++m > 12) { m = 1; y++; }
  }
  return out.sort();
}

/**
 * The RRULE for a repeating schedule. Weeks start on Sunday (WKST=SU), which
 * decides which weeks "every other week" lands on and matches weeklyDates_.
 *
 * UNTIL must be a UTC timestamp for timed events. We use 06:59:59Z the day
 * after `until`, which is 11:59:59 PM on `until` in Las Vegas daylight time
 * and 10:59:59 PM in standard time. A meeting starting after 11 PM on the
 * very last day in winter would be cut; acceptable for a congregation.
 *
 * The event's first start must be scheduleDates_(s)[0]: Google always counts
 * the start as an occurrence, even when it doesn't match the rule.
 */
function rruleFor_(s) {
  if (s.kind !== 'repeating') return null;
  const parts = [];
  if (s.freq === 'monthly') {
    const byday = [];
    s.weeks.forEach(function (n) {
      s.days.forEach(function (d) { byday.push(n + RRULE_DAYS_[d]); });
    });
    parts.push('FREQ=MONTHLY', 'WKST=SU', 'BYDAY=' + byday.join(','));
  } else {
    parts.push('FREQ=WEEKLY');
    if (s.freq === 'biweekly') parts.push('INTERVAL=2');
    parts.push('WKST=SU', 'BYDAY=' + s.days.map(function (d) { return RRULE_DAYS_[d]; }).join(','));
  }
  parts.push('UNTIL=' + addDays_(s.until, 1).replace(/-/g, '') + 'T065959Z');
  return 'RRULE:' + parts.join(';');
}

// ---------------------------------------------------------------------------
// Validation

/**
 * Check a schedule. Returns { errors, warnings }: errors block approval,
 * warnings are shown to the approver but don't block. `today` is 'YYYY-MM-DD'.
 */
function validateSchedule_(s, today) {
  const errors = [];
  const warnings = [];
  const need = function (value, what) { if (!value) errors.push('Missing ' + what + '.'); return !!value; };

  if (s.kind === 'single') {
    need(s.date, 'the event date');
    const times = need(s.start, 'the start time') & need(s.end, 'the end time');
    if (times && s.end <= s.start) errors.push('The end time is not after the start time.');
    if (s.date && today && s.date < today) warnings.push('This date has already passed.');
  } else if (s.kind === 'allday') {
    if (need(s.first, 'the first day') && s.last && s.last < s.first) {
      errors.push('The last day is before the first day.');
    }
    if (s.first && today && s.first < today) warnings.push('The first day has already passed.');
  } else if (s.kind === 'repeating') {
    if (!s.days.length) errors.push('No day of the week was chosen.');
    if (s.freq === 'monthly' && !s.weeks.length) errors.push('No week of the month was chosen.');
    if (['weekly', 'biweekly', 'monthly'].indexOf(s.freq) === -1) errors.push('How often it repeats is missing or not recognized.');
    need(s.first, 'the date of the first meeting');
    const times = need(s.start, 'the start time') & need(s.end, 'the end time');
    if (times && s.end <= s.start) errors.push('The end time is not after the start time.');
    if (s.first && s.until && s.until < s.first) errors.push('The last date is before the first date.');
    if (s.capped) warnings.push('The last date was more than ' + MAX_REPEAT_MONTHS_ + ' months away, so it was shortened to ' + formatYmd_(s.until) + '.');
    if (!errors.length && !scheduleDates_(s).length) errors.push('No dates match this pattern between the first and last date.');
    if (s.first && today && s.first < today) warnings.push('The first date has already passed.');
  } else {
    errors.push('The kind of event (single, all-day, or repeating) is missing.');
  }
  return { errors: errors, warnings: warnings };
}

// ---------------------------------------------------------------------------
// Human-readable text for the approver

/** '2027-01-04' -> 'Mon, Jan 4, 2027' */
function formatYmd_(ymd, withYear) {
  const p = ymd.split('-').map(Number);
  const text = DAY_NAMES_[weekdayOf_(ymd)].slice(0, 3) + ', ' + MONTH_ABBR_[p[1] - 1] + ' ' + p[2];
  return withYear === false ? text : text + ', ' + p[0];
}

/** '19:30' -> '7:30 PM' */
function formatTime_(hm) {
  const p = hm.split(':').map(Number);
  const h12 = p[0] % 12 === 0 ? 12 : p[0] % 12;
  return h12 + ':' + pad2_(p[1]) + ' ' + (p[0] < 12 ? 'AM' : 'PM');
}

/** ['a', 'b', 'c'] -> 'a, b and c' */
function joinList_(items) {
  if (items.length <= 1) return items.join('');
  return items.slice(0, -1).join(', ') + ' and ' + items[items.length - 1];
}

/** One line describing the schedule, e.g. 'The first and third Sunday of each month, 10:00 AM - 11:30 AM'. */
function describeSchedule_(s) {
  const time = s.start && s.end ? formatTime_(s.start) + ' - ' + formatTime_(s.end) : '';
  if (s.kind === 'single') return formatYmd_(s.date) + ', ' + time;
  if (s.kind === 'allday') {
    return s.last && s.last !== s.first
      ? 'All day, ' + formatYmd_(s.first) + ' through ' + formatYmd_(s.last)
      : 'All day, ' + formatYmd_(s.first);
  }
  const dayNames = joinList_(s.days.map(function (d) { return DAY_NAMES_[d]; }));
  let pattern;
  if (s.freq === 'monthly') {
    pattern = 'The ' + joinList_(s.weeks.map(function (n) { return WEEK_NAMES_[n]; })) +
      ' ' + dayNames + ' of each month';
  } else {
    pattern = (s.freq === 'biweekly' ? 'Every other week on ' : 'Every week on ') + dayNames;
  }
  return pattern + ', ' + time;
}

/** 'Next: Jan 4, Jan 18, Feb 1 (+21 more)' from a date list. */
function previewDates_(dates, shown) {
  if (!dates.length) return '';
  const n = shown || 6;
  const head = dates.slice(0, n).map(function (d) { return formatYmd_(d, false); }).join(', ');
  return dates.length > n ? head + ' (+' + (dates.length - n) + ' more, through ' + formatYmd_(dates[dates.length - 1]) + ')' : head;
}
