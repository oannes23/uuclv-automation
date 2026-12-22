/**
 * Read-only calendar inventory and backup, for clasp run.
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
