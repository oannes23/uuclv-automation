/**
 * UUCLV Events (calendar-as-source-of-truth rewrite).
 *
 * Design and decisions: PLAN.md at the repo root.
 * Deployed with clasp from uuclv-events/; see uuclv-events/apps-script/README.md.
 */

/**
 * Smoke test for a fresh deployment. Run it once from the Apps Script editor
 * to grant the script its permissions, then check the execution log.
 */
function ping() {
  const who = Session.getEffectiveUser().getEmail();
  const tz = Session.getScriptTimeZone();
  const cal = Calendar.CalendarList.list({ maxResults: 1 });
  Logger.log('ping ok: effective user ' + who + ', timezone ' + tz +
    ', calendar API reachable (' + (cal.items || []).length + ' calendar(s) in first page)');
}
