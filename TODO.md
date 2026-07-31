# TODO

Idea inbox. Unordered, uncommitted — anything worth not forgetting goes here.
When something is picked up, move it to `PROGRESS.md`.

Tags: `[structural]` = makes later work cheaper. `[bug]` = wrong behavior today.
`[chore]` = hygiene. `[idea]` = not yet thought through.

---

## Requested

- **Weekly / biweekly recurrence with a start and end week.** Asked for by an
  operator. Today `Form Responses 2` only supports monthly patterns —
  `Every | First | Second | Third | Fourth` + a weekday, generated across one
  configured calendar year. The request is for "weekly (or every other week)
  starting on week X and ending on week Y," i.e. a bounded run of a
  weekly/biweekly event rather than an open monthly pattern.

  Open questions before designing: is "week X" a calendar date, an ISO week
  number, or a "Nth week of month" like the existing dropdowns? Biweekly needs
  an explicit anchor date to know which weeks are "on" — the existing
  week-of-month vocabulary can't express it.

  **Key constraint to keep in mind:** the spreadsheet is *not* a live projection
  of the calendars. It creates Google Calendar entries once, at approval, and
  from that moment the calendar events are independent entities — the script
  never reads them back or reconciles them. The website feed is driven by
  `Recurring Instances`, which *is* regenerated from the sheet. So any change to
  a recurrence pattern silently desynchronizes the two: the website updates, the
  calendars don't. Adding a bounded recurrence type makes that split more
  visible, because bounded runs are exactly the kind of thing people expect to
  be able to shorten, extend, or cancel partway through. This probably needs to
  be solved (or at least deliberately scoped) alongside the feature rather than
  after it. See also the `Skip Months` bug, which is the same divergence in
  miniature.

## Structural

- **`[structural]` Look up columns by header name instead of position.** Read
  row 1 once per handler and build a header→index map. Today the indexes are
  duplicated across `Code.gs` constants, the `Code.gs` header comment, the
  README tables, and the view formulas — and `Form Responses 1` and
  `Form Responses 2` already disagree about where the same question lives. A
  volunteer reordering a form question currently causes silent wrong-data writes
  rather than an error. This is the change that protects everything else.

- **`[structural]` Collapse the 6 view formulas into one `Merged` tab + 6
  queries.** Each view is currently ~70 lines with two near-identical branches;
  that's 12 copies of the same union, and ~470 of the README's 984 lines. One
  hidden tab doing the union + `Approved` + `>= NOW()` + Filter-Repeating logic
  once, then each view as a single `QUERY(Merged!A:N, "where ... limit N")`.
  Roughly 20:1 reduction, and future column changes become a one-line edit.

- **`[structural]` Replace the fixed `Config!E2` year with a rolling window.**
  Generate recurring instances for today → today+12 months instead of one
  calendar year. Removes two problems: the feed thinning out toward December,
  and the manual "bump E2 and re-run the rebuild" chore every January. Pair with
  a daily time-driven trigger for `rebuildRecurringInstances`.

## Bugs

- **`[bug]` Multi-row approval silently does nothing.** `onApprovalEdit` reads
  `e.value`/`e.oldValue`, which Sheets only populates for single-cell edits.
  Selecting several Pending rows and pasting "Approved" creates no calendar
  events and reports no error — and bulk approval is exactly the documented
  volunteer workflow. Fall back to reading the range when `e.value` is absent.

- **`[bug]` Recurring series start in the past.** `computeFirstOccurrenceDateForYear_`
  always anchors DTSTART to the first occurrence of the configured year, so
  approving a recurring event in July back-fills six months of past events onto
  the building/website calendars.

- **`[bug]` Un-approving doesn't clean up.** Approved → Rejected/Pending leaves
  the calendar event live and its ID in the sheet. The view tabs hide the row;
  the calendar keeps showing the event.

- **`[bug]` Editing an approved row never updates the calendar.** The ID columns
  make creation idempotent but there is no update path. The manual recovery
  (delete the event, clear the ID cell, re-approve) isn't documented anywhere.

- **`[bug]` `Skip Months` skips the sheet but not the calendar.** It filters
  `Recurring Instances`, but the RRULE has no `EXDATE`, so a skipped month still
  shows on the building calendar while being absent from the website.

- **`[bug]` `ARRAY_CONSTRAIN(…, 20, …)` truncates silently.** More than 20
  upcoming events and the overflow just disappears from the site with no
  indication to anyone.

- **`[bug]` `validateEventYear_` anchors one-shot dates to the *recurring*
  year.** Two unrelated concepts coupled through `Config!E2`; the valid range
  for one-shot events drifts whenever the recurring config changes.

## Chores

- **`[chore]` Delete `combineDateWithTime_` or `combineDateAndTime`.** They are
  byte-identical.

- **`[chore]` Set up `clasp`.** The repo copy of `Code.gs` is a manual
  transcription of what's in the Apps Script editor with no way to verify they
  match. Check in `.clasp.json` and `appsscript.json` too.

- **`[chore]` Add a small Node test harness.** `getPaddingMinutes_`,
  `parseSkipMonths_`, `computeMonthlyOccurrenceDates_`,
  `dayOfWeekToRruleByday_`, and the RRULE string builder are pure functions and
  fully testable without any Google APIs.

- **`[chore]` Document the `Skip Months` column (`T`) in the README.** It exists
  in `Code.gs` but is missing from the `Form Responses 2` column table.

- **`[chore]` Mark `event-feed/` and `building-reservations/` as archived.** An
  "ARCHIVED — superseded by `uuclv-events/`" header at the top of each README.

- **`[chore]` Document the re-approval recovery procedure** in the volunteer
  workflow section, once the behavior is settled.

## Ideas

- **`[idea]` Stop copy-pasting `events.js` per iframe.** Every bugfix currently
  means re-pasting into every embed on the site. Options worth testing against
  the site's CSP: `<script src>` pointing at jsDelivr backed by this GitHub
  repo, or — if external scripts are blocked — moving `CONFIG` into `data-`
  attributes on the container so at least the script body is identical
  everywhere.

- **`[idea]` Notify submitters on approval/rejection.** Right now the only
  feedback is the event appearing (or not). An Apps Script email on status
  change would close the loop.

- **`[idea]` Double-booking detection.** Warn the approver when a requested
  building space overlaps an existing reservation, including setup/teardown
  padding.

- **`[idea]` "Last <weekday> of the month" recurrence.** `repeatPatternToBysetpos_`
  supports First–Fourth only; RRULE handles `BYSETPOS=-1` natively.

- **`[idea]` Loading state in `events.js`.** The container is empty until the
  gviz fetch resolves, which reads as a broken page on a slow connection.

- **`[idea]` Reconsider "Members and General Public" routing.**
  `getWebsiteCalendarIdForTargetAudience_` checks `members` before `public`, so
  an audience naming both lands on the Member calendar only.
