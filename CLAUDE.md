# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this repo is

Automation for the UUCLV (Unitarian Universalist Congregation of Las Vegas)
Google Workspace. The code here *executes elsewhere*: in Google Apps Script
projects bound to spreadsheets, and in `<script>` blocks pasted into the church
website.

One project so far, **`uuclv-events/`**, live since 2026-12-22. Start with
`uuclv-events/README.md` for the overview and
`uuclv-events/apps-script/README.md` for deploying and running it. Older
versions exist only in git history (`ea71d41` and before) and in Drive files
whose names start with `OLD`; ignore them.

## How the events system works

- One form -> **Intake** tab -> an approver sets Approved -> `Approval.js`
  creates one event on the Member, Public or Private calendar, with rooms booked
  as Workspace resources.
- **Google Calendar is the source of truth.** The office edits events there;
  changing an approved row does nothing to the event.
- Every 15 minutes `Website.js` rebuilds the lists in a separate **public feed
  spreadsheet**, which `events.js` reads through gviz on uuclv.org.

### Facts that are easy to get wrong

- **The feed is public.** Nothing private may reach it: no submitter emails, no
  Private-calendar events. The office's email (`Digest.js`) does name private
  events, so its recipients must be office only. It takes descriptions from the calendars, so check
  what a change lets through. The feed must stay shared with "anyone with the
  link", or the website lists go blank.
- **The Public and Member calendars are also public**, embedded on the website.
- **Read dates and times as the cell shows them** (`readIntakeRows_`), never as
  raw `getValues()` Dates: a new spreadsheet can work in GMT at first, which
  once shifted a request by 8 hours.
- **Timezone is `America/Los_Angeles` everywhere, and that is correct**: the
  congregation is in Las Vegas, Nevada, not Pennsylvania.
- **Look Intake columns up by header text**, never by position.
- **Feed columns are the exception:** `events.js` reads them by position, so
  `FEED_HEADER_` and `events.js` must agree (a test checks this).
- **On-edit events only carry `e.value` for single-cell edits.** Read the edited
  range instead, so pasting over several rows works.
- **Calendar IDs and room emails are never committed.** They live in the
  `Config` and `Rooms` tabs, and locally in the gitignored `config/` and
  `backups/`. Backups hold people's contact details.
- A date on which a room declines becomes an *exception* of its series. Identify
  occurrences by date, never by position. See R1 in `PLAN.md`.

## Working in this repo

- Test: `cd uuclv-events && npm test` (Node built-ins, no `npm install`; CI runs
  it too). Put logic in pure functions so it can be tested this way.
- Deploy with `uuclv-events/scripts/push.sh staging`, verify with `clasp run`,
  and only then `production`. **Production deploys need the user's go-ahead.**
- Before a script edits a live calendar: back up with
  `scripts/backup-calendars.js`, show a preview, and get approval.

### Commit in logical, atomic chunks

**Git history is the record of what changed and why**, and reverting is the
rollback mechanism. Commit each self-contained unit of work on its own rather
than batching unrelated changes together:

- One commit per logical change — a bug fix, a refactor, a doc update, a new
  feature. Not "misc fixes."
- Keep code and its documentation together in the same commit. If a change
  alters something the admin guide or a README describes, that edit belongs in
  the same commit, not a follow-up.
- Refactors that don't change behavior go in their own commit, separate from
  the behavior change they're clearing the way for. Mixing the two makes the
  real change impossible to spot in a diff.
- Write the message so it's useful a year later with no memory of the session:
  what changed and why, not just what file was touched.

Commit as work reaches a coherent stopping point, not only at the end of a
session.

## Conventions

**`apps-script/`** — Apps Script V8, one shared global scope: no `import`, no
npm. A trailing underscore (`pad2_`) marks a private helper. Other functions are
trigger entry points or meant to be run by hand; the latter end with
`return report_(...)`. Problems are shown to the office in the row's Notes,
because nobody reads the script logs.

**`events.js`** — deliberately ES5: `var`, `function`, no arrow functions, no
template literals, no `const`. It runs in unknown browsers with no
transpilation. Keep it a single self-contained IIFE with no dependencies, since
it is pasted into a website text box. All user-visible strings live in
`CONFIG.messages` and are written for non-technical readers.

**`docs/`** — written for church staff and volunteers, not engineers: explicit
steps, no jargon. `docs/admin-guide.md` is published to Google Docs with
`scripts/publish-docs.sh production`.

## Companion documents

- **`PLAN.md`** — the design record: decisions with their reasons, and risks.
- **`PROGRESS.md`** — what is open and what is done. Read it at the start of a
  session; update it as work lands.
- **`TODO.md`** — idea inbox. Not a commitment or a plan.
