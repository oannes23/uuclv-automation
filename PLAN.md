# PLAN — Calendar Inversion

The active plan. Supersedes the ad-hoc ordering in `TODO.md` for everything it
covers. Track execution in `PROGRESS.md`.

Status: **drafted, not started** · Drafted 2026-07-31

---

## Goal

Make **Google Calendar the source of truth for scheduling**, so the admin can
edit calendar events directly instead of editing fragile sheet rows.

```
                          BEFORE                             AFTER

  Forms -> Sheet -> Calendars (write-once, never read)   Forms -> Sheet (intake + approval)
             |                                                       |
             +--> Recurring Instances -> views -> site               v
                  (hand-rolled recurrence math)               Calendars (source of truth,
                                                               admin edits freely)
  Two projections that silently diverge.                             |
                                                                     v
                                                              Event Cache -> views -> site
                                                              (read back from calendars)
```

The sheet becomes intake and approval only. Once an event exists on a calendar,
the calendar wins. The website reads a cache rebuilt *from* the calendars.

### Why the website still reads a sheet

The website keeps reading a sheet tab via `gviz`, and `events.js` does not
change. Reading calendars directly from the browser would mean embedding an API
key in a public page, parsing ICS in ES5, and doing the multi-calendar merge and
sort client-side. The cache sheet costs one time-driven trigger and keeps the
web layer completely untouched.

### What this deletes

`computeMonthlyOccurrenceDates_`, `computeFirstOccurrenceDateForYear_`,
`parseSkipMonths_`, the `Recurring Instances` sheet, `Config!E2`, and the whole
recurrence-expansion surface. Google expands recurrence for us via
`Calendar.Events.list(..., {singleEvents: true})`.

### What this fixes for free

The skip-months divergence, edits-to-approved-rows not reaching the calendar,
un-approving leaving events live, recurring series starting in the past, and the
single-year window. All of them are artifacts of the sheet trying to be a
scheduling engine.

---

## Key design decisions

**Submission ID as correlation key.** Every event the script creates gets a
shared extended property `uuclvSubmissionId`. This solves three problems at
once: deduping the same event across the building and website calendars, joining
cache rows back to their intake row, and papering over the fact that
`CalendarApp.createEvent().getId()` and `Calendar.Events.insert()` return
different ID formats.

**Metadata rides on the event.** Target audience, advertise-where, needs-graphic
and approver go into shared extended properties at creation time, so the cache
rebuild reads them straight off the event with no join back to the sheet. This
is what makes a calendar event a genuinely independent entity — copy or move it
and the metadata follows.

**Audience is inferred from which calendar the event lives on.** Moving an event
from the Member to the Public calendar is the natural Calendar-UI gesture for
"change the audience," and it just works.

**Dedupe prefers the website copy.** An event with building space *and* a public
audience exists on two calendars. Group by submission ID, prefer the
member/public copy for feed fields, and take location from the building copy.

---

## Open questions — need your input

1. **Advertise-where has no Calendar UI.** It drives the Flash / Worship /
   Socials tabs, and there's nowhere in the Calendar interface to edit an
   extended property. Options: (a) accept that changing it means editing the
   sheet row and re-syncing; (b) parse it from a structured footer in the event
   description, which is editable but ugly and fragile; (c) a small custom menu
   in the Sheet for tag editing. I lean (a) — it changes rarely — but it is a
   real dent in the "admin only touches the calendar" promise.

2. **Do private events still appear in `All Upcoming`?** They do today, because
   the views filter only on Approved + future. Private events get no website
   calendar entry, so if the cache reads only member/public calendars they will
   drop out. Reading the building calendar too keeps them, at the cost of a
   messier dedupe. Which behavior do you want?

3. **Refresh cadence.** Calendar edits don't fire sheet triggers, so the cache
   needs a time-driven rebuild. Every 15 minutes is responsive enough that an
   admin fixing an event sees the site update while they still remember doing
   it; hourly is lighter. There is also an `onEventUpdated` calendar trigger
   worth testing, but it only covers calendars the effective user owns and I
   don't trust it as the sole mechanism. Proposal: every 15 min plus a manual
   "Refresh now" menu item.

---

## Phases

Each phase is independently shippable and independently revertable. Commit in
atomic chunks per `CLAUDE.md`.

### Phase 0 — Tooling foundation

No behavior change. De-risks everything after it.

- `clasp` set up; `.clasp.json` and `appsscript.json` committed.
- `appsscript.json` declares the Calendar advanced service, `America/Los_Angeles`,
  and the V8 runtime — retiring three documented click-ops.
- `setupTriggers()` — idempotent: delete all project triggers, reinstall the
  correct set. Trigger config becomes reviewable in git.
- Node test harness for the pure functions (`getPaddingMinutes_`, the RRULE
  builder, date helpers). No Google APIs needed.
- GitHub Action running lint + tests only. No credentials in CI.

**Exit:** `clasp push` deploys; `npm test` passes locally and in CI.

### Phase 1 — Header map + submission IDs

Still no behavior change visible to users, but this is the load-bearing phase.

- Replace hardcoded column indexes with a header→index map built from row 1.
  Required before *any* form edit, because new form questions push the
  script-owned trailing columns right while the constants stay put.
- `verifyFormSchema()` asserting expected questions exist; loud failure on drift.
- Generate a submission ID per intake row; store it in a column.
- Stamp `uuclvSubmissionId` + metadata as shared extended properties on every
  event the script creates.
- **One-time backfill**: walk existing approved rows, find their events by
  stored ID, patch on the extended properties. Existing events predate this
  scheme and are invisible to the new cache without it.

**Exit:** every event on all three calendars carries a submission ID and
metadata. Verified by a read-only audit script before proceeding.

### Phase 2 — Build the cache from calendars

The actual inversion. Runs in parallel with the old path.

- `rebuildEventCache_()`: `Calendar.Events.list` across all three calendars with
  `singleEvents: true`, `timeMin` = now, `timeMax` = now + 12 months.
- Dedupe by submission ID; read metadata from extended properties.
- Write to a new `Event Cache` tab using the **existing 14-column shape**, so
  view formulas and `events.js` need no changes.
- Time-driven trigger + manual refresh menu item.
- Run both paths side by side, diff `Event Cache` against `Recurring Instances`,
  reconcile discrepancies, then repoint the view formulas.

**Exit:** views read `Event Cache`; output matches the old path except for
known, understood differences.

### Phase 3 — Retire the expansion machinery

- Delete the recurrence-expansion functions, `Recurring Instances`, and
  `Config!E2`.
- Collapse the 6 view formulas to `QUERY` over `Event Cache`, installed by
  `setupSheets()` from code rather than pasted from the README.
- `setupSheets()` also handles Config tab, validation, sharing, timezones.
- Rewrite the README around the new model: admin edits the calendar.

**Exit:** a fresh spreadsheet can be stood up by `clasp push` + `setupSheets()`
+ `setupTriggers()`, with only form creation done by hand.

### Phase 4 — Weekly / biweekly bounded recurrence

The originally requested feature, now nearly trivial.

- Add frequency type + start date + end date to the repeating form. Safe now
  that columns are looked up by header.
- New RRULE branch: `FREQ=WEEKLY;INTERVAL=1|2;BYDAY=..;UNTIL=..`.
- No expansion code — the cache reads whatever Google expands.
- Mid-run changes work by construction: the admin edits the series on the
  calendar and the site follows.

**Exit:** a bounded weekly/biweekly series can be created, shortened, extended,
and partially cancelled entirely from the Calendar UI.

---

## Risks

- **Backfill is the one-way door.** If Phase 1's backfill misses events, they
  vanish from the site when Phase 2 cuts over. Hence the audit gate.
- **No local verification.** Nothing here runs on a laptop; every phase needs
  testing against a copy of the live spreadsheet. Consider a scratch
  spreadsheet + scratch calendars as a staging environment — cheap, and
  `setupSheets()` makes standing one up a one-liner.
- **Calendar churn is user-visible.** Anyone subscribed to these calendars sees
  notifications for script-driven changes. Prefer `Calendar.Events.patch` over
  delete-and-recreate throughout.
- **Quota** is a non-issue: 3 calendars × 4 rebuilds/hour ≈ 300 calls/day.
