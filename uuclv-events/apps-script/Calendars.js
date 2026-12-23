/**
 * Calendar provisioning.
 *
 * createMissingCalendars() creates a calendar, owned by the running user
 * (automation@uuclv.org), for each calendar-ID setting in Config that is still
 * blank, then writes the new ID into Config. Settings that already hold an ID
 * are left alone, so it's safe to run more than once.
 *
 * For staging, run it on an empty Config. For production, paste the IDs of
 * the existing Member and Public calendars into Config first, and it will only
 * create what's missing (the Private calendar).
 */

const CALENDAR_SETTINGS_ = [
  { label: 'Member calendar ID', name: 'UUCLV Members and Friends' },
  { label: 'Public calendar ID', name: 'UUCLV Public Events' },
  { label: 'Private calendar ID', name: 'UUCLV Private Events' },
  { label: 'Announcements calendar ID', name: 'UUCLV Announcements' },
];

function createMissingCalendars() {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheetByName(CONFIG_SHEET_);
  if (!sheet) throw new Error('No Config tab. Run setupSheets first.');
  const rows = sheet.getRange(2, 1, Math.max(sheet.getLastRow() - 1, 1), 2).getValues();
  const tz = Session.getScriptTimeZone();
  const log = [];

  CALENDAR_SETTINGS_.forEach(function (c) {
    const i = rows.findIndex(function (r) {
      return String(r[0]).trim().toLowerCase() === c.label.toLowerCase();
    });
    if (i === -1) throw new Error('Config has no "' + c.label + '" row. Run setupSheets first.');
    if (String(rows[i][1]).trim()) {
      log.push(c.label + ': already set, left alone.');
      return;
    }
    const name = calendarDisplayName_(c.name, ss.getName());
    const cal = CalendarApp.createCalendar(name, { timeZone: tz });
    sheet.getRange(i + 2, 2).setValue(cal.getId());
    log.push(c.label + ': created "' + name + '".');
  });

  return report_(log.join('\n'));
}

/** Staging spreadsheets (name starts with STAGING) get clearly marked calendars. */
function calendarDisplayName_(baseName, spreadsheetName) {
  return /^staging\b/i.test(String(spreadsheetName).trim())
    ? 'STAGING – ' + baseName
    : baseName;
}

/**
 * Let someone edit the events of a calendar in Config, e.g.
 * ('Announcements calendar ID', 'admin@uuclv.org'). Google emails them a link
 * to add it. Never lowers access they already have.
 */
function shareCalendar(setting, email) {
  if (!CALENDAR_SETTINGS_.some(function (c) { return c.label === setting; })) throw new Error('Unknown setting "' + setting + '".');
  const id = readConfig_(SpreadsheetApp.getActive())[setting.toLowerCase()];
  if (!id) throw new Error('Config has no ' + setting + '.');
  const has = (Calendar.Acl.list(id).items || []).filter(function (r) {
    return r.scope.type === 'user' && r.scope.value === email && (r.role === 'owner' || r.role === 'writer');
  })[0];
  if (has) return report_(email + ' is already ' + has.role + '.');
  Calendar.Acl.insert({ role: 'writer', scope: { type: 'user', value: email } }, id);
  return report_(email + ' can now edit events on the ' + setting.replace(' calendar ID', '') + ' calendar.');
}
