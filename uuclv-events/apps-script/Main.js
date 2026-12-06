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
  const version = typeof DEPLOYED_VERSION_ === 'undefined'
    ? 'unknown (not pushed with scripts/push.sh)'
    : DEPLOYED_VERSION_.commit + ' (' + DEPLOYED_VERSION_.environment +
      ', pushed ' + DEPLOYED_VERSION_.pushedAt + ')';
  return report_('ping ok: version ' + version + ', effective user ' + who + ', timezone ' + tz +
    ', calendar API reachable (' + (cal.items || []).length + ' calendar(s) in first page)');
}

/**
 * Log a summary and return it. Every function meant to be run by hand ends
 * with `return report_(...)`: the Apps Script editor shows the log, and
 * `clasp run` shows only the return value, so this covers both.
 */
function report_(message) {
  Logger.log(message);
  return message;
}
