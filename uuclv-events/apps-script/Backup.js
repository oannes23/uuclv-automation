/**
 * Read-only backups of the calendars and this spreadsheet, for clasp run.
 * scripts/backup-sheet.js saves the spreadsheet the same way.
 *
 * scripts/backup-calendars.js calls these and saves everything to a local,
 * gitignored folder. Take a backup before anything edits a live calendar.
 */

const BACKUP_PAGE_SIZE_ = 250;

/** JSON: every calendar the running account has, with its role ('owner', 'writer', ...). */
function listCalendars() {
  const out = [];
  let pageToken;
  do {
    const page = Calendar.CalendarList.list({ maxResults: 250, showHidden: true, pageToken: pageToken });
    (page.items || []).forEach(function (c) {
      out.push({ id: c.id, name: c.summary, role: c.accessRole, timeZone: c.timeZone });
    });
    pageToken = page.nextPageToken;
  } while (pageToken);
  return JSON.stringify(out);
}

/**
 * JSON: one page of a calendar's events exactly as the API returns them.
 * Series come as masters plus their changed or cancelled dates, which is
 * what a restore needs. Pass the previous page's nextPageToken to continue.
 */
function exportCalendarPage(calendarId, pageToken) {
  const page = Calendar.Events.list(calendarId, {
    maxResults: BACKUP_PAGE_SIZE_, showDeleted: false, pageToken: pageToken || undefined,
  });
  return JSON.stringify({ items: page.items || [], nextPageToken: page.nextPageToken || '' });
}

/** JSON: every tab of this spreadsheet, as shown and as formulas. */
function exportSpreadsheet() {
  const ss = SpreadsheetApp.getActive();
  return JSON.stringify({
    name: ss.getName(), id: ss.getId(), timeZone: ss.getSpreadsheetTimeZone(),
    tabs: ss.getSheets().map(function (sheet) {
      const range = sheet.getDataRange();
      return { name: sheet.getName(), shown: range.getDisplayValues(), formulas: range.getFormulas() };
    }),
  });
}
