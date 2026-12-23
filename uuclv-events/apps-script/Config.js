/**
 * The Config and Rooms tabs: per-environment values that must never live in
 * git (calendar IDs, room resource emails) plus settings an operator may
 * change without touching code.
 *
 * Config tab: one setting per row, looked up by the label in column A, so
 * rows can be reordered or annotated freely.
 *
 *   Setting | Value | Notes
 *
 * Rooms tab: one bookable room per row. Room names must match the room
 * options on the form exactly.
 *
 *   Room | Resource email | Notes
 */

const CONFIG_SHEET_ = 'Config';
const ROOMS_SHEET_ = 'Rooms';

/** Settings setupSheets() guarantees exist. Defaults are safe to commit. */
const CONFIG_DEFAULTS_ = [
  ['Member calendar ID', '', 'Events for "Members and Friends". From Google Calendar → calendar settings → Integrate calendar → Calendar ID.'],
  ['Public calendar ID', '', 'Events for the general public.'],
  ['Private calendar ID', '', 'Private events. Never shown on the website.'],
  ['Announcements calendar ID', '', 'Announcements with no event. Set by createMissingCalendars. Never shown on the website; read by the Tuesday and Thursday email.'],
  ['Approvers', 'admin@uuclv.org, james@uuclv.org, automation@uuclv.org', 'Only these accounts may set an event to Approved. Separate with commas.'],
  ['Admin email', 'admin@uuclv.org', 'Receives notes about setup-time requests and other things needing a human.'],
  ['Alert emails', '', 'Told when the events system breaks. Separate with commas. If blank, alerts go to the Admin email.'],
  ['Digest emails', '', 'Get the Tuesday and Thursday list of events and announcements. It names private events, so office only. Separate with commas. If blank, it goes to the Admin email.'],
  ['Form ID', '', 'Set by buildForm. The event request form linked to the Intake tab.'],
  ['Feed spreadsheet ID', '', 'Set by createFeedSpreadsheet. The public spreadsheet the website reads; holds only event lists.'],
  ['Docs folder ID', '', 'The Admin "Automation" Drive folder for guides and the feed. Found by name if blank.'],
];

const ROOMS_HEADER_ = ['Room', 'Resource email', 'Notes'];

/**
 * Create or top up the Config and Rooms tabs. Never overwrites a value an
 * operator has entered; only adds missing tabs, headers and setting rows.
 * Safe to run any number of times.
 */
function setupSheets() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIME_ZONE_); // a spreadsheet made by clasp can start out in GMT
  const log = [];

  const config = ss.getSheetByName(CONFIG_SHEET_) || ss.insertSheet(CONFIG_SHEET_);
  if (config.getLastRow() === 0) {
    config.appendRow(['Setting', 'Value', 'Notes']);
    config.setFrozenRows(1);
    log.push('Created Config tab.');
  }
  const existing = config.getLastRow() > 1
    ? config.getRange(2, 1, config.getLastRow() - 1, 1).getValues()
    : [];
  const missing = missingSettingRows_(existing, CONFIG_DEFAULTS_);
  missing.forEach(function (row) { config.appendRow(row); });
  log.push('Config: added ' + missing.length + ' missing setting(s).');

  const rooms = ss.getSheetByName(ROOMS_SHEET_) || ss.insertSheet(ROOMS_SHEET_);
  if (rooms.getLastRow() === 0) {
    rooms.appendRow(ROOMS_HEADER_);
    rooms.setFrozenRows(1);
    log.push('Created Rooms tab. Paste room names and resource emails into it.');
  }

  return report_(log.join('\n'));
}

/** Rows from defaults whose label isn't already in column A (case-insensitive). */
function missingSettingRows_(existingColumnA, defaults) {
  const have = {};
  existingColumnA.forEach(function (r) {
    have[String(r[0]).trim().toLowerCase()] = true;
  });
  return defaults.filter(function (d) {
    return !have[d[0].trim().toLowerCase()];
  });
}

/** Read the Config tab into { label: value }. Labels are trimmed and lowercased. */
function readConfig_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_);
  if (!sheet || sheet.getLastRow() < 2) return {};
  return settingsFromRows_(sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues());
}

function settingsFromRows_(rows) {
  const out = {};
  rows.forEach(function (r) {
    const key = String(r[0]).trim().toLowerCase();
    if (key) out[key] = typeof r[1] === 'string' ? r[1].trim() : r[1];
  });
  return out;
}

/** Read the Rooms tab into [{ name, email }], skipping blank or half-filled rows. */
function readRooms_(ss) {
  const sheet = ss.getSheetByName(ROOMS_SHEET_);
  if (!sheet || sheet.getLastRow() < 2) return [];
  return roomsFromRows_(sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues());
}

function roomsFromRows_(rows) {
  return rows
    .map(function (r) { return { name: String(r[0]).trim(), email: String(r[1]).trim() }; })
    .filter(function (r) { return r.name && r.email; });
}

/** Write a Config value by label, adding the row if it's missing. */
function setConfigValue_(ss, label, value) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_);
  if (!sheet) throw new Error('No Config tab. Run setupSheets first.');
  const last = sheet.getLastRow();
  const labels = last > 1 ? sheet.getRange(2, 1, last - 1, 1).getValues() : [];
  const i = labels.findIndex(function (r) {
    return String(r[0]).trim().toLowerCase() === label.trim().toLowerCase();
  });
  if (i === -1) sheet.appendRow([label, value, '']);
  else sheet.getRange(i + 2, 2).setValue(value);
}

/**
 * Fill in Config values and add rooms from outside (clasp run), so IDs stay
 * out of git: '{"settings": {"Member calendar ID": "..."}, "rooms": [["Library", "..."]]}'.
 * Never changes a value or a room that is already there.
 */
function fillSettings(json) {
  const input = JSON.parse(json);
  const ss = SpreadsheetApp.getActive();
  setupSheets();
  const plan = fillPlan_(input, readConfig_(ss), readRooms_(ss));
  plan.settings.forEach(function (s) { setConfigValue_(ss, s[0], s[1]); });
  plan.rooms.forEach(function (r) { ss.getSheetByName(ROOMS_SHEET_).appendRow([r[0], r[1], '']); });
  return report_(['Set: ' + (plan.settings.map(function (s) { return s[0]; }).join(', ') || 'nothing'),
    'Rooms added: ' + (plan.rooms.map(function (r) { return r[0]; }).join(', ') || 'none'),
    'Already there, left alone: ' + (plan.kept.join(', ') || 'none')].join('\n'));
}

/** What fillSettings would write: { settings, rooms, kept }. Throws on an unknown setting. */
function fillPlan_(input, config, rooms) {
  const out = { settings: [], rooms: [], kept: [] };
  Object.keys(input.settings || {}).forEach(function (label) {
    const known = CONFIG_DEFAULTS_.some(function (d) { return d[0] === label; });
    if (!known) throw new Error('Unknown setting "' + label + '".');
    if (config[label.toLowerCase()]) out.kept.push(label);
    else out.settings.push([label, input.settings[label]]);
  });
  (input.rooms || []).forEach(function (r) {
    if (rooms.some(function (x) { return x.name === r[0]; })) out.kept.push(r[0]);
    else out.rooms.push(r);
  });
  return out;
}
