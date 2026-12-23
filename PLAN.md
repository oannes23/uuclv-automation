# PLAN — Calendar Inversion

The design record of the events system: goal, decisions (D1–D29), risks and
phases. The forms, tabs and functions it says to delete belong to the system
it replaced.

Status: **built and live since 2026-12-22** · Drafted 2026-07-31 · Revised 2026-12-22

Changed at cutover: the existing Public and Member calendars were reused, and
events were imported by script from a reviewed plan instead of by hand (this
replaces D18). Most imported series have no end date; the 12-month cap (D5)
applies to new requests.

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

**Out of scope:** rentals and the office's other processes. They stay
outside this system, and the admin guide covers only event requests and the
church calendar.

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
| D10 | **Overlap warnings, location-aware, never blocking.** On approval, note on the Approval cell any existing booking of the *same room* overlapping the event (via `Calendar.Freebusy.query` on the room resources, so admin-created bookings count too). Different rooms at the same time is normal and not flagged. | Overlapping events in different rooms are routine. | See R1: room resources may themselves decline a same-room conflict. |
| D11 | **Approval locked to admin@, james@, automation@uuclv.org.** Enforced twice: sheet range protection on the Approval column, and the trigger checks the editor's email against an allowlist in `Config`. | Protection prevents casual edits; the trigger check catches anything protection misses. | Allowlist lives in `Config`, not code. |
| D12 | **Calendar is the source of truth, including events the admin creates directly** with no form submission. These show on the website. | The form is a front door, not the database. | Events without a submission ID need metadata from somewhere → D13. |
| D13 | **Advertising tags are hashtags in the event description:** `#flash` (Friday Flash newsletter), `#sunday` (Sunday service announcements), `#social` (Facebook/Instagram). These are the only three advertising channels. The cache reads them to route events to views, then strips them before the description reaches the website. | Editable in the Calendar UI; works for admin-created events too. | Tag vocabulary must be documented for the admin. Typos (`#flsh`) silently drop the tag — cache can flag unknown hashtags in a status column. |
| D14 | **Audience = which calendar the event lives on**: Member, Public, or Private. Moving an event between calendars changes its audience. | It's the natural Calendar UI gesture. | Private events need a new **Private** calendar (replaces the role of the Building calendar). |
| D15 | **Rooms are Workspace calendar resources**, booked as attendees on the single event. The Building calendar is retired. | One event per booking instead of two copies that drift; Google shows room availability natively. | Needs an admin guide: how to see room schedules and book/move rooms in Calendar. See R1. |
| D16 | **Everything owned by automation@uuclv.org**: script, triggers, form, calendars. | Survives any volunteer leaving. | Setup must be done signed in as automation@. |
| D17 | **Timezone `America/Los_Angeles`** (Las Vegas). | Correct as-is. | — |
| D18 | **No backfill.** Freeze old forms at cutover; hand-recreate the few live repeating series with a written guide; future one-shots on the old Building calendar are recreated or left to age out (decide at cutover). | Few enough series that a migration script is more risk than value. | Short manual cutover window. |
| D19 | **Staging environment**: separate spreadsheet + bound script + calendars + room resources prefixed `STAGING`, created via `clasp create`. | Nothing can be tested on a laptop. | Room resources are domain-visible; prefix them clearly. |
| D20 | **Cache refresh every 15 min + "Refresh now" menu item.** | Admin sees the site update while they still remember the edit. | ~300 API calls/day; well under quota. |

---

## Resolved questions

Recorded 2026-12-05.

| # | Decision | Rationale | Cost / implication |
|---|----------|-----------|--------------------|
| D21 | **Private events never appear on the website.** They live on the Private calendar, which the cache does not read for any view. Same as today, where private requests only get a building reservation. | No page on uuclv.org is login-protected, so a "members-only" anonymized view would be public anyway. Renter privacy (recovery groups, memorials, rentals) outweighs the convenience of showing building occupancy. Burglary risk was judged low either way. | Members can't see building occupancy on the site. Room availability stays visible to Workspace accounts through the room resource calendars. |
| D22 | **Setup/teardown padding is dropped.** The form asks yes/no: *"Do you need extra time before or after your event to set up or clean up?"* A yes gets flagged for the admin (a note on the Approval cell and in the approval email to admin), who adjusts the room booking by hand. Events book rooms at their real time only. | Ease of use beats this feature. A Calendar event has one time range, so padding would mean either a hidden buffer or separate setup events that drift when the main event moves. | Room calendars don't show setup buffers unless the admin adds them. Overlap warnings check the event's own time only. |
| D23 | **Rooms are the authority on conflicts.** Room resources accept or decline each booking themselves (R1). The script previews clashes at submission with freebusy on the rooms, notes declined dates on the row after approval, and the cache names a room only for dates it accepted. | Google already enforces same-room conflicts per date, including bookings the admin makes by hand, so the script reports rather than re-implements. | A series with too many clashes is declined whole. Two Pending requests don't warn about each other; the second is declined once the first is approved. |
| D24 | **No email on rejection.** Setting Rejected sends nothing; the admin contacts the person directly. | So the office can explain why and offer alternatives; a form-letter rejection lands badly in a congregation. | The admin guide says so; nothing in the code sends on Rejected. |
| D25 | **The website reads a separate feed spreadsheet** ("UUCLV Events – Website Feed"), owned by automation@, link-viewable, holding only the website's lists. The Intake spreadsheet is shared only with approvers. | gviz can read *any* tab of a link-shared spreadsheet, so sharing the intake spreadsheet exposed submitter emails, private requests and Config to anyone reading the page source. (Today's production sheet has the same exposure.) | At cutover each website embed's `sheetId` changes; `events.js` code doesn't. Nothing private may ever be written to the feed. |
| D26 | **Each repeating series appears once per list, at its next date.** | A weekly group would otherwise fill a 10–20 row list. Replaces the TRUE/FALSE "Filter Repeating" switch. | The series' next date *that matches the list* counts (e.g. its next #flash date). |
| D27 | **Email james@ and admin@ when the system breaks** (`Health.js`), after two failed checks 30 minutes apart. One reminder after 3 days, then an all-clear when fixed; never more than one email a day. | On 2026-12-22 the feed was un-shared by accident and only a look at the website showed it. | It checks results, not errors, so it also catches dead triggers. It can't catch its own trigger dying or automation@ losing access; that would need a watcher outside Google. |
| D28 | **The office gets the week by email** (`Digest.js`): Tuesday morning, today through next Tuesday, split into in the building / not in the building, plus tagged announcements with their text; Thursday morning, the same list again with changes marked. | The admin is in on Sunday, Tuesday and Thursday, and builds the Friday Flash by hand in Mailchimp. | It names private events, so the recipients (Config "Digest emails") must be office only. |
| D29 | **An announcement with no event is one more choice on the request form,** and becomes an all-day item on its own Announcements calendar, covering the days it should run. | One link for members and one inbox for the office; Google Calendar stays the record. | A last day is required, so old announcements end by themselves. The website never reads this calendar. |

## Risks

- **R1 — Room resources auto-decline conflicts. RESOLVED 2026-12-05 by the
  staging experiment (`spikeRoomConflicts`, week of 2027-02-08):**

  | Case | Room response |
  |------|---------------|
  | One-off, same room, overlapping | declined |
  | One-off, different room, overlapping | accepted |
  | Weekly x10, 1 date conflicts | series accepted, only the conflicting date declined |
  | Weekly x10, all 10 conflict | whole series declined (Google's "free for at least half" rule) |

  Outcome: rooms enforce real same-room conflicts per date and leave
  different-room overlaps alone, which is the behavior we want. See D23.
  Quirks: a declined occurrence becomes an *exception* of its series, so
  `Events.instances` listed it last rather than in date order, and
  `Events.list` (without `singleEvents`) returns it as a separate item with
  `recurringEventId` set. Identify occurrences by start date, never position,
  and when deleting, delete masters only. In the Calendar UI, a booking a room
  declined shows struck through: note this in the admin guide.
  Freebusy on a room reflects a new or deleted booking only after a few
  seconds (seen 2026-12-05): fine for previews, but don't create and then
  immediately check in the same run. A declined occurrence's exception
  *inherits the series' extended properties*, so a `privateExtendedProperty`
  search for one submission ID returns the master and its exceptions: pick
  the item without `recurringEventId` (and Phase 4 must not count it twice).
- **R1b — Automatic room replacement.** On by default for meeting-space
  resources: Google silently swaps a declined room for a "similar" one. Turned
  off as step 1 of `uuclv-events/docs/setup-room-resources.md`.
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

- Create room resources by following `uuclv-events/docs/setup-room-resources.md`:
  Worship Hall, Social Hall, Library, Multigen Area, Parking Lot, plus
  `STAGING Worship Hall` and `STAGING Social Hall` in a separate STAGING
  building. Automatic room replacement turned off.
- Create Member / Public / Private calendars in staging, owned by automation@.
- **Spike R1**: book overlapping same-room and different-room events, one-shot
  and recurring, via `Calendar.Events.insert`; record exactly what resources do.

**Exit:** R1 behavior documented in this file. ✔ 2026-12-05.

### Phase 2 — Form + intake

- `buildForm()` creates the branching form (D1–D7) and links it to the sheet.
- Intake columns looked up by header name, never position. `verifyIntakeSchema()`
  fails loudly on drift.
- Submission ID per row; **pattern preview column** listing the next ~6 dates
  so the approver sanity-checks the repeat rule before approving.
- `setupSheets()`: Config tab, approval validation + protection (D11).

**Exit:** test submissions of every branch land correctly in staging with
correct previews. ✔ 2026-12-05, except approval protection, moved to Phase 3
where the edit trigger enforces the same allowlist.

### Phase 3 — Approval → Calendar

- On Approved: allowlist check (D11); create one event on the audience's
  calendar with rooms as attendees, hashtags in description, extended
  properties (`uuclvSubmissionId`, approver, setup-time flag); recurrence via RRULE.
- Read room `responseStatus`; note declines (R1). Same-room overlap warnings (D10). Setup-time flag note (D22).
- Approval email (D9).
- Handle multi-row paste approval (no reliance on `e.value`).
- Event link written back to the row.

**Exit:** every branch, approved in staging, produces the correct event(s).
✔ 2026-12-05 for monthly (with a declined date) and multi-day all-day via
`approveRow`; the edit trigger itself awaits a test in the sheet.

### Phase 4 — Event Cache + views

- `rebuildEventCache()`: list Member and Public calendars (never Private, D21),
  `singleEvents: true`, now → +12 months. Parse and strip hashtags; Calendar
  HTML descriptions to text. Rooms only where accepted (D23), else Location.
  Private "Event Cache" tab for checking.
- The script writes the view tabs itself (`VIEW_SPECS_`) into the feed
  spreadsheet (D25), in the existing 14-column shape so `events.js` is
  unchanged; one entry per series (D26). No formulas to paste.
- 15-min trigger. "Refresh now" is a checkbox on the private Website tab
  rather than a menu: a menu runs as the clicker (a full permission prompt for
  the admin), while the checkbox fires automation@'s edit trigger. The tab
  also lists things to check (unknown hashtags, declined rooms).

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

- Old code and the 2025 prototypes removed from the repo. ✔ 2026-12-22 (last
  present in `ea71d41`).
- The old spreadsheet and forms stay in Drive, marked `OLD`, as a record.
- Delete the Building Reservations calendar once nobody needs it.
