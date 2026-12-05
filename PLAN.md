# PLAN — Calendar Inversion

The active plan. Supersedes the ad-hoc ordering in `TODO.md` for everything it
covers. Track execution in `PROGRESS.md`.

Status: **decisions recorded, not started** · Drafted 2026-07-31 · Revised 2026-12-05

---

## Goal

Make **Google Calendar the source of truth for scheduling**. The form is the
convenient front door for members; once an event is on a calendar, the calendar
wins, and the admin edits it there directly.

```
  Google Form (one, branching)
        |
        v
  Intake sheet  --(approver sets Approved)-->  Calendar event
  (submission + approval only)                 on Member / Public / Private calendar,
                                               rooms booked as Workspace resources
                                                        |
                                    admin edits freely in Calendar UI
                                                        |
                                                        v
                                   Event Cache tab (rebuilt from calendars,
                                   every 15 min + "Refresh now" menu)
                                                        |
                                              view tabs (QUERY)
                                                        |
                                           events.js via gviz -> website
```

### Why the website still reads a sheet

`events.js` keeps reading a sheet tab via `gviz` and does not change. Reading
calendars directly from the browser would mean an API key in a public page, ICS
parsing in ES5, and a client-side multi-calendar merge. The cache costs one
time-driven trigger and leaves the web layer untouched.

### What this deletes

Both existing forms, `Form Responses 1/2`, `Recurring Instances`, `Config!E2`,
the Building calendar, and the whole recurrence-expansion surface
(`computeMonthlyOccurrenceDates_`, `computeFirstOccurrenceDateForYear_`,
`parseSkipMonths_`, …). Google expands recurrence via
`Calendar.Events.list(..., {singleEvents: true})`.

### What this fixes for free

Skip-months divergence, edits-to-approved-rows not reaching the calendar,
recurring series starting in the past, the single-year window, the duplicated
building/website copies drifting apart. All are artifacts of the sheet acting as
a scheduling engine.

---

## Decisions

Recorded 2026-12-05 from the design Q&A. Each has a rationale and what it costs.

| # | Decision | Rationale | Cost / implication |
|---|----------|-----------|--------------------|
| D1 | **One branching form** replaces both forms. First question: *single event / all-day or multi-day / repeating*. Each branch shows only its own fields. | Users are mostly low-tech-literacy seniors; a short path per event type beats one long form. | Branching in Forms works only off multiple-choice answers, so each repeat frequency needs its own section. |
| D2 | **Form is built from code** (`buildForm()`, `FormApp`). | Form lives in git; staging and prod forms are identical. | `FormApp` can't create file-upload items — moot, see D3. |
| D3 | **No graphic upload.** Form says: email graphics to admin@uuclv.org. | Removes the one question code can't build. | Graphics leave the system; admin handles them by hand. |
| D4 | **Repeats = one pattern, one time.** Supported: every week, every other week, certain weeks of the month (1st–5th, Last) on chosen weekdays — e.g. 1st & 3rd Sunday → `FREQ=MONTHLY;BYDAY=1SU,3SU`. Different times → "fill out the form once per time." | Covers real use cases with one RRULE per submission. | Multi-time programs become multiple submissions, unlinked. |
| D5 | **Repeats are capped at 12 months** from start. End date optional; blank means 12 months. Groups re-submit yearly. | Prevents zombie bookings when a group quietly stops meeting. | A yearly renewal chore. Consider a reminder email ~30 days before a series ends (later). |
| D6 | **All-day and multi-day events supported; multi-day is always all-day.** That branch asks only *first day* and *last day*. Repeating events are timed only. | Long requested, previously fudged. Removing times from multi-day keeps the branch tiny. | No "Friday 6pm → Sunday noon" events; those become all-day. |
| D7 | **No skip dates on the form.** Form says: email admin@uuclv.org for skips/cancellations; admin deletes those instances in Calendar. | Calendar UI already does this well; free-text dates from the form would be error-prone. | Admin does it by hand — which is exactly the editing model we want anyway. |
| D8 | **Approver can edit the row before approving.** Before approval the sheet is truth; after, the calendar is. Edits to a row *after* approval do nothing (documented). | Lets the approver fix typos/times without a resubmission. | Must be clear in the README that post-approval changes happen in Calendar. |
| D9 | **Email the submitter on approval**, from automation@uuclv.org, with the date(s) and rooms. | Closes the loop. | `MailApp` quota is ample for this volume. |
| D10 | **Overlap warnings, location-aware, never blocking.** On approval, note on the Approval cell any existing event booking the *same room* within the padded window. Different rooms at the same time is normal and not flagged. | Overlapping events in different rooms are routine. | See R1: room resources may themselves decline a same-room conflict. |
| D11 | **Approval locked to admin@, james@, automation@uuclv.org.** Enforced twice: sheet range protection on the Approval column, and the trigger checks the editor's email against an allowlist in `Config`. | Protection prevents casual edits; the trigger check catches anything protection misses. | Allowlist lives in `Config`, not code. |
| D12 | **Calendar is the source of truth, including events the admin creates directly** with no form submission. These show on the website. | The form is a front door, not the database. | Events without a submission ID need metadata from somewhere → D13. |
| D13 | **Advertising tags are hashtags in the event description:** `#flash`, `#worship`, `#social`. The cache reads them to route events to views, then strips them before the description reaches the website. | Editable in the Calendar UI; works for admin-created events too. | Tag vocabulary must be documented for the admin. Typos (`#flsh`) silently drop the tag — cache can flag unknown hashtags in a status column. |
| D14 | **Audience = which calendar the event lives on**: Member, Public, or Private. Moving an event between calendars changes its audience. | It's the natural Calendar UI gesture. | Private events need a new **Private** calendar (replaces the role of the Building calendar). |
| D15 | **Rooms are Workspace calendar resources**, booked as attendees on the single event. The Building calendar is retired. | One event per booking instead of two copies that drift; Google shows room availability natively. | Needs an admin guide: how to see room schedules and book/move rooms in Calendar. See R1, Q2. |
| D16 | **Everything owned by automation@uuclv.org**: script, triggers, form, calendars. | Survives any volunteer leaving. | Setup must be done signed in as automation@. |
| D17 | **Timezone `America/Los_Angeles`** (Las Vegas). | Correct as-is. | — |
| D18 | **No backfill.** Freeze old forms at cutover; hand-recreate the few live repeating series with a written guide; future one-shots on the old Building calendar are recreated or left to age out (decide at cutover). | Few enough series that a migration script is more risk than value. | Short manual cutover window. |
| D19 | **Staging environment**: separate spreadsheet + bound script + calendars + room resources prefixed `STAGING`, created via `clasp create`. | Nothing can be tested on a laptop. | Room resources are domain-visible; prefix them clearly. |
| D20 | **Cache refresh every 15 min + "Refresh now" menu item.** | Admin sees the site update while they still remember the edit. | ~300 API calls/day; well under quota. |

---

## Open questions

**Q1 — Private events on the website.** Options:
(a) Omit private events from all views.
(b) Show them anonymized — "Private event · Fellowship Hall · 2–5 pm", no name
or description — on a members-facing view only.
(c) Show them in `All Upcoming` as-is (today's behavior).
Recommendation: **(b)**, or (a) if no members-facing page is actually
access-controlled. Reasoning: the burglary risk
is low and arguably inverted (published bookings show when the building is
*occupied*; empty periods are predictable anyway), but **renter privacy is real** —
recovery groups, memorials, and private rentals have legitimate reasons not to be
named publicly. Rejects (c).

**Q2 — Setup/teardown padding with room resources.** A Calendar event has one
time range, so the padded room window and the displayed event time can't both
live on one event. Options:
(a) Event books rooms at its real time; padding stored as an extended property
and shown in the description ("Setup: 1 hour before/after"). Overlap checks
(D10) use padded windows. Room calendars don't *visibly* show padding.
(b) Separate "Setup — X" / "Teardown — X" events on the Private calendar booking
the same rooms. Visible padding, but they don't move when the admin moves the
main event, and the cache must filter them out.
Recommendation: **(a)**. Simplest admin model; drift is limited to padding, and
approval-time checks still catch padded conflicts. Weak spot: someone booking a
room directly in Calendar won't see the padding.

---

## Risks

- **R1 — Room resources auto-decline conflicts.** By default a resource declines
  a booking that overlaps an existing one, and recurring-series behavior
  (decline the series vs. only the conflicting instances) is unverified. This
  could turn D10's "warn, don't block" into a silent block. Mitigation: after
  creating an event, read each room attendee's `responseStatus` and note any
  `declined` on the Approval cell. **Must be tested in staging before Phase 3
  is built on it.**
- **R2 — No local verification.** Every phase is tested against staging first.
- **R3 — Calendar churn is user-visible.** Subscribers see notifications. Use
  `Calendar.Events.patch`, never delete-and-recreate; send no attendee
  notifications (`sendUpdates: 'none'`).
- **R4 — Hashtag typos** drop events from views silently → cache reports
  unknown tags.
- **R5 — The 12-month cap is enforced only at creation.** The admin can extend
  a series in Calendar past 12 months; that's fine, and the cache window
  (now → +12 months) simply won't show further.

---

## Phases

Each phase is independently shippable and revertable. Commit in atomic chunks
per `CLAUDE.md`.

### Phase 0 — Tooling + staging

No production change.

- `clasp` (3.x) logged in as automation@; `.clasp.json`, `appsscript.json`
  committed. Manifest declares V8, `America/Los_Angeles`, the Calendar advanced
  service, and explicit OAuth scopes.
- `clasp create` a staging spreadsheet + bound script.
- `setupTriggers()` — idempotent: delete all project triggers, reinstall.
- Node test harness for pure functions (RRULE builder, date helpers, hashtag
  parser). Lint + test GitHub Action; no credentials in CI.

**Exit:** `clasp push` deploys to staging; `npm test` passes locally and in CI.

### Phase 1 — Workspace resources (manual, guided)

- Create room resources in Admin console → Buildings and resources (staging
  copies prefixed `STAGING`). Room list from the current form's checkbox
  options.
- Create Member / Public / Private calendars in staging, owned by automation@.
- **Spike R1**: book overlapping same-room and different-room events, one-shot
  and recurring, via `Calendar.Events.insert`; record exactly what resources do.
- Decide Q2 based on the spike.

**Exit:** R1 behavior documented in this file; Q2 decided.

### Phase 2 — Form + intake

- `buildForm()` creates the branching form (D1–D7) and links it to the sheet.
- Intake columns looked up by header name, never position. `verifyFormSchema()`
  fails loudly on drift.
- Submission ID per row; **pattern preview column** listing the next ~6 dates
  so the approver sanity-checks the repeat rule before approving.
- `setupSheets()`: Config tab, approval validation + protection (D11).

**Exit:** test submissions of every branch land correctly in staging with
correct previews.

### Phase 3 — Approval → Calendar

- On Approved: allowlist check (D11); create one event on the audience's
  calendar with rooms as attendees, hashtags in description, extended
  properties (`uuclvSubmissionId`, padding, approver); recurrence via RRULE.
- Read room `responseStatus`; note declines (R1). Padded overlap warnings (D10).
- Approval email (D9).
- Handle multi-row paste approval (no reliance on `e.value`).
- Event link written back to the row.

**Exit:** every branch, approved in staging, produces the correct event(s).

### Phase 4 — Event Cache + views

- `rebuildEventCache_()`: list Member/Public(/Private per Q1) calendars,
  `singleEvents: true`, now → +12 months. Parse and strip hashtags. Rooms from
  resource attendees. Write the existing 14-column shape so `events.js` is
  unchanged.
- View tabs become one-line `QUERY`s over the cache, installed by
  `setupSheets()`. Fix the silent 20-row truncation.
- 15-min trigger + "Refresh now" menu (D20).

**Exit:** admin edits in staging calendars appear in staging views within 15 min.

### Phase 5 — Cutover

- Create production resources/calendars (or reuse Member/Public), push to the
  production script, run `setupSheets()` / `setupTriggers()` / `buildForm()`.
- Close old forms. Hand-recreate live repeating series per a written checklist
  (D18). Repoint website iframes' sheet/tab if their gviz URL changes.
- Rewrite README: member-facing form guide, approver guide, **admin guide to
  rooms, hashtags, and editing in Calendar**.

**Exit:** website served from the new cache; old path idle.

### Phase 6 — Retire

Delete old code paths, `Form Responses 1/2`, `Recurring Instances`, the
Building calendar (after its last future event passes), and archive the
superseded directories.
