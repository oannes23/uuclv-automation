# PROGRESS

Working state of the repo. Read this at the start of a session; update it as
work lands. New ideas go in `TODO.md`, not here — this file only tracks things
that are actually being worked on or are finished.

Last updated: 2026-12-22

---

## In progress

**Year-end stopgap for the LIVE system (due Dec 29-31, 2026).** *Partly done.*
`Config!E2` is 2026 (James checked, 2026-12-22). From January 1 the website
would show no recurring events, and the recurring calendar series end Dec 31.
- [x] Member and Public calendar series extended by James, now with no end date (checked against the public calendars, 2026-12-22)
- [ ] Building calendar series extended. The rebuild does not touch calendars, so rooms would otherwise look free.
- [ ] Update `Skip Months` (column T) for 2027 first: the old values would be applied to 2027. Clear Tarot Club and Food Pantry unless skipping again; Game Night needs `1, 2` (January off, February moved to the 5th).
- [ ] Dec 29-31, after the last recurring website event of December (Dec 28): set `Config!E2` to 2027 and run `rebuildRecurringInstances`.
- Dates moved in Google Calendar don't reach the live website lists, which are built from the sheet. The new system fixes this.

**Phase 0 — tooling + staging.** *Written in the repo and pushed to staging; nothing in production changed.*

- [x] clasp 3.4.1 logged in as automation@uuclv.org
- [x] Staging spreadsheet + bound script created (`uuclv-events/.clasp.staging.json`)
- [x] `appsscript.json`: V8, America/Los_Angeles, Calendar v3, explicit scopes; pushed
- [x] Ran `ping` in the staging editor: effective user automation@, America/Los_Angeles, Calendar API reachable
- [x] `setupTriggers()`: declarative, validated, idempotent; pushed to staging (spec list empty until handlers exist)
- [x] Node test harness (6 tests passing) + GitHub Action. ESLint left out on purpose: it would add npm dependencies to maintain, for little gain at this size.
- [x] Pushed to GitHub (`3114027`)

**Phase 1 — Workspace resources.** *Staging verified; production rooms created but unused.*

- [x] Room resources created in the Admin console (5 real rooms, 2 STAGING); automatic room replacement off
- [x] Config + Rooms tabs via `setupSheets()` in staging; STAGING rooms entered
- [x] R1 experiment run, results recorded in `PLAN.md`; D23 adopted
- [x] Spike events cleaned up; `Spike.js` deleted from the repo and from staging
- [x] Staging Member / Public / Private calendars created by `createMissingCalendars()`, owned by automation@, IDs in Config
- [x] `scripts/push.sh` deploy wrapper (version stamp + clasp delete-skip workaround)

Phase 1 complete in staging.

**`clasp run` set up (2026-12-05).** Claude can run staging functions directly.
- Google Cloud was enabled only for a new `Automation` organizational unit
  holding automation@. The console's "you have cancelled your subscription"
  error meant the Google Cloud service was off, not that Workspace lapsed.
- Cloud project `uuclv-events`: **no billing account, and keep it that way**
  (Workspace APIs Standard Tier is free and is throttled, never billed). Internal
  OAuth consent screen, Desktop client at `~/.config/uuclv-events/client_secret.json`.
- Staging script linked to it, API-executable deployment created, verified
  with `clasp run ping` and `clasp run setupSheets`.

**Phase 2 — form + intake.** *Staging verified.*

- [x] Schedule logic (`Schedule.js`): answers to dates, RRULEs, 12-month cap, validation, plain-English descriptions
- [x] Advertising hashtags (`Tags.js`): #flash, #sunday, #social
- [x] Form as a declarative spec (`Form.js`); `buildForm()` built the staging form and Intake tab; James submitted test rows of several kinds, "very easy"
- [x] Intake handler (`Intake.js`): header-keyed columns, submission IDs, Pending default, Preview with errors, schedule, dates, room conflicts from freebusy, setup-time flag
- [x] `onIntakeSubmit` trigger installed in staging (owned by automation@); `refreshIntake()` reprocesses all Pending rows; `listIntake()` lets Claude read previews via `clasp run`
- [x] Live room-conflict check: a temporary booking on STAGING Worship Hall showed up in the matching row's preview, and cleared after deletion
- [x] A fresh form submission processed by the trigger (row 5, off-site all-day)
- [x] Safari shows today's date in an empty date box, so "leave blank" dates were replaced by required choices that lead to required date pages; form rebuilt
- [x] Form opened signed out in a private window: non-Workspace members can submit
- [x] Both new paths (multi-day all-day, repeat until a chosen date) submitted and previewed correctly

Phase 2 complete in staging.

**Phase 3 — approval → Calendar.** *Verified in staging.*

- [x] `Approval.js`: `onApprovalEdit` edit trigger (multi-row safe), approver allowlist from Config, event on the audience's calendar with rooms, hashtags and submission metadata, room answers noted per date, approval email (reply-to the office), setup-time email to Config "Admin email"
- [x] Editing an answer on a Pending row refreshes its Preview (D7)
- [x] `approveRow(n)` approves from clasp run; `protectApprovalColumn()` limits the column to the Approvers (run in staging)
- [x] Live: monthly series approved over a deliberate clash; Social Hall declined only Jan 15, noted on the row and in the email. Multi-day all-day approved onto the Public calendar. Re-approving refused.
- [x] Staging Config "Admin email" set to automation@ so test setup-time emails don't reach the real office
- [x] Approved from the sheet's dropdown (edit trigger): event created, room booked, email sent, Notes and link filled in
- [ ] Pasting Approved into several rows at once (skipped for now; the code reads every touched row, untested live)
- [ ] A non-approver setting Approved is put back to Pending (needs a second, non-approver account; optional)

**Admin guide.** `uuclv-events/docs/admin-guide.md` (DRAFT), published with
`scripts/publish-docs.sh staging` to "STAGING – UUCLV Events: Admin Guide" in
the Admin › Automation folder. Drive scope + Drive API added for this.
- [x] Formatting checked by James: Drive's Markdown conversion is good. Comments are read with `listDocComments`
- [ ] Section 10 (website) once Phase 4 exists; screenshots of the Approval dropdown and a crossed-out room

**Phase 4 — Event Cache + website feed.** *Verified in staging.*

- [x] D25 separate feed spreadsheet, D26 one entry per series (James, 2026-12-05)
- [x] `Website.js`: cache from Member + Public calendars, view tabs written by the script into the feed, Website status tab with refresh checkbox and things to check; 15-min trigger
- [x] Staging feed created in Admin › Automation, link-viewable; read anonymously via gviz exactly as events.js does; the private spreadsheet returns a sign-in page
- [x] Exit test (James, 2026-12-22): edited an event title in a staging calendar, ticked "Refresh the website now", saw the change in the preview
- [x] events.js, with only its CONFIG changed, shows all six staging lists correctly in a local page (2026-12-22): `node scripts/preview-website.js <feed URL>`; `rebuildEventCache` prints the feed URL

Phase 4 complete in staging.

---

**Phase 5 — cutover.** *Live: calendars imported, website on the new feed. Closing the old system.*

Reuses the live Public and Member calendars (James, 2026-12-22; replaces D18's
hand-recreation), so subscriptions and the website's calendar pages keep working.
- [x] automation@ confirmed owner of the live Public, Member and Building calendars
- [x] Backup of all three: `scripts/backup-calendars.js`, saved in the gitignored `backups/`
- [x] Import tool (`scripts/import-events.js plan|apply`, `Import.js`); create, update, remove, repeat and changed-since-plan all tested in staging. Rooms can be added to series with no end; moved and cancelled dates are kept.
- [x] Empty production spreadsheet and script created (`.clasp.production.json`)
- [x] Production script linked to the Cloud project, pushed and set up: Config, Rooms, Private calendar, form, approval protection, feed, triggers
- [x] Import approved by James and applied, 43 steps, no errors. Checked against the backup: titles, dates, times and repeats unchanged; all rooms accepted except Social Hall for Town Hall on Jan 10 (expected). Google added its own room names to each event's Location.
- [x] Website switched by James: both Upcoming Events embeds read the production feed, home page links to the new form (checked on the live site, 2026-12-22; 20 events load, no old links on 42 pages)
- [x] Old forms emptied and pointing to the new one; old sheet private; old script's triggers off (James, 2026-12-22)
- [ ] Watch the first real request through the new form: Preview date and time should match the row
- [x] Admin guide out of draft: quick start, what changed, live calendar names; published to production Docs
- [x] Timezone fix deployed to production (first real request was read 8 hours early while the new spreadsheet was working in GMT; dates are now read as shown)
- [x] Website lists no longer show the lines the old script added to descriptions (submitter's email, approver); deployed and checked on all six lists
- [x] Private calendar shared with admin@ and james@ (owners)
- [x] Same lines removed from all upcoming events and series on the live Public and Member calendars (36 items), then from the 150 past ones, each checked against a backup
- [x] Old and staging files renamed `OLD –` / `STAGING –`; the feed is now "UUCLV Events – Website Feed (KEEP PUBLIC)", since restricting it takes the website lists down
- The year-end stopgap above is no longer needed.

---

## Up next

**Phase 5: cutover.** Production spreadsheet, calendars and rooms; share
calendars with admin@; recreate existing series by hand; switch website
embeds to the production feed; publish the final admin guide.

---

## Completed

### 2026-12-05 — Design Q&A, plan revised
Recorded 20 decisions in `PLAN.md`: one branching form built from code,
all-day/multi-day support, 12-month repeat cap, Workspace room resources
replacing the Building calendar, hashtags for advertising tags, approval
allowlist, approval emails, automation@ ownership, staging environment, no
backfill. Then resolved the last two questions: private events never
appear on the website (D21); setup/teardown padding dropped in favor of a
yes/no flag for the admin (D22). Fixed the UUCLV misexpansion in `CLAUDE.md` (Las Vegas, not PA).

### 2026-07-30 — Repo assessment + working docs
Read through the live system after a long gap. Wrote `CLAUDE.md` (architecture,
conventions, known-fragile spots), this file, and `TODO.md` (backlog from the
assessment).

### Prior work (from git history, before this tracking file existed)

- `3a58a4a` Updated formulas for Google Sheets
- `40b9ef9` Add filter for repeating events — `Config!F2` toggle
- `9104007` Remove unicode sanitization
- `8b61b2a` Date sanity checking — `validateEventYear_`
- `c9641f7` Handle special characters
- `df6c029` Skip recurring events — `Skip Months` column
- `68143c4` Repeating events support — `Form Responses 2`, RRULE series,
  `Recurring Instances`
- `80b30b7` Added web code — `events.js`
- `9d4217a` UUCLV Events combined form — merged `event-feed/` and
  `building-reservations/` into `uuclv-events/`

---

## Notes for future sessions

- Nothing here can be verified locally. When an item is marked done, note
  whether it was **deployed and confirmed working in the live spreadsheet** or
  only **written in the repo** — those are very different states.
- Deploying `Code.gs` means pasting it into the bound Apps Script editor.
  Deploying `events.js` means re-pasting it into every website iframe that uses
  it. Record which embeds were updated.
