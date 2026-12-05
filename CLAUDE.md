# CLAUDE.md

Guidance for Claude Code when working in this repository.

## What this repo is

A **snippet-and-documentation repo** for automation running inside the UUCLV
(Unitarian Universalist Congregation of Las Vegas) Google Workspace. It holds
the source of truth for code that actually *executes elsewhere*: in Google Apps
Script projects bound to spreadsheets, and in `<script>` blocks pasted into the
church website's iframes.

**Production still has no deployment pipeline.** The live `uuclv-events/Code.gs`
reaches production by a human pasting it into the Apps Script editor, and
`events.js` by pasting into the website CMS.

**The rewrite (`PLAN.md`) is different:** its code lives in
`uuclv-events/apps-script/`, deploys to a staging spreadsheet with clasp
(logged in as automation@uuclv.org), and has a Node test suite
(`cd uuclv-events && npm test`, built-ins only, no `npm install`) that CI runs.
See `uuclv-events/apps-script/README.md`.

## Directory map

| Path | Status | Contents |
|------|--------|----------|
| `uuclv-events/` | **ACTIVE** | The live system. All work happens here. |
| `event-feed/` | Superseded | Predecessor project, merged into `uuclv-events/`. |
| `building-reservations/` | Superseded | Predecessor project, merged into `uuclv-events/`. |

Do not modify the superseded directories except to mark them as archived.

## The active system (`uuclv-events/`)

Three components, coupled by **spreadsheet column position**:

- **`Code.gs`** — Apps Script bound to the events spreadsheet. Two installable
  triggers (`onFormSubmit`, `onApprovalEdit`) plus a manually-invoked
  `rebuildRecurringInstances`.
- **`README.md`** — the operator-facing document. Contains the sheet layout, the
  Config tab schema, and the full text of all 6 view-tab formulas. It is both
  documentation *and* the source of truth for the formulas, since formulas can't
  live anywhere else.
- **`events.js`** — self-contained client-side embed. Fetches a public sheet tab
  via the Google Visualization (`gviz`) endpoint and renders event cards.

### Data flow

```
Google Form 1 (one-shot)   -> "Form Responses 1"  -\
                                                    >- onApprovalEdit -> Google Calendars
Google Form 2 (repeating)  -> "Form Responses 2"  -/         |
                                                             v
                                                   "Recurring Instances" (script-owned)
                                                             |
                                     view tabs (formulas) <--/
                                                             |
                                          events.js via gviz <-
                                                             |
                                                       website iframes
```

Three target calendars, IDs read from the `Config` tab: Member, Public,
Building. Routing is by the "target audience" answer; `Private Event` produces
no website calendar entry.

### Facts that are easy to get wrong

- **`Form Responses 1` and `Form Responses 2` use different column orders for
  the same questions.** Building spaces is `J` on sheet 1 and `M` on sheet 2.
  Always re-check the column constants in `Code.gs` rather than assuming.
- **Column indexes are duplicated in four places**: the `Code.gs` header
  comment, the `const *_COL_INDEX` declarations inside each handler, the README
  column tables, and the view formulas. A column change must be made in all
  four.
- **`Config!E2` (Recurring Year)** gates recurring-event generation to a single
  calendar year, and is also (oddly) used to sanity-check one-shot event dates.
- **`Config!F2` (Filter Repeating)** is a `TRUE`/`FALSE` *string* toggle read by
  every view formula's outer `IF(EXACT(...))`.
- **Calendar IDs are never committed.** They live only in the `Config` tab.
- **Timezone is `America/Los_Angeles` everywhere, and that is correct** — the
  congregation is in Las Vegas, Nevada. (An earlier version of this file
  misexpanded the acronym as a Pennsylvania church; don't reintroduce that.)
- The `Skip Months` column (`T` on `Form Responses 2`) exists in `Code.gs` but
  is **not** documented in the README. Treat README column tables as possibly
  stale.

## Conventions

**`Code.gs`** — Apps Script V8 runtime. `const`/`let` are fine; ES modules,
`import`, and npm packages are not. Trailing underscore (`normalize_`) marks a
private helper; no-underscore functions are either trigger entry points or
intended to be run manually from the Apps Script editor's function picker.
Failures surface to operators via `appendNote_()` on the Approval cell rather
than by throwing — keep that pattern, since nobody reads the Apps Script logs.

**`events.js`** — deliberately ES5: `var`, `function`, no arrow functions, no
template literals, no `const`. It runs in an unknown browser inside an iframe
with no transpilation, and it feature-detects before doing anything. Keep it a
single self-contained IIFE with zero external dependencies — it must survive
being pasted into a CMS text box. All user-visible strings live in
`CONFIG.messages` and are written for non-technical readers.

**`README.md` files** — written for church volunteers, not engineers. Keep the
existing register: explicit step-by-step instructions, no jargon.

## Working in this repo

- Changes to `Code.gs` cannot be verified locally. Reason carefully about Apps
  Script semantics instead, and say plainly when something needs testing in the
  live spreadsheet.
- On-edit trigger events (`e.value`, `e.oldValue`) are **only populated for
  single-cell edits**. Any logic depending on them silently no-ops on paste or
  fill-down across multiple rows.
- View formulas are Google Sheets syntax, not code. When editing them in the
  README, preserve the exact quoting — they get pasted into cell `A1` verbatim.

### Commit in logical, atomic chunks

Because this repo has no tests and no CI, **git history is the only record of
what changed and why**, and reverting is the only rollback mechanism. Commit
each self-contained unit of work on its own rather than batching unrelated
changes together:

- One commit per logical change — a bug fix, a refactor, a doc update, a new
  feature. Not "misc fixes."
- Keep code and its documentation together in the same commit. If a change to
  `Code.gs` alters a column layout or a behavior the README describes, the
  README edit belongs in that same commit, not a follow-up.
- Refactors that don't change behavior go in their own commit, separate from
  the behavior change they're clearing the way for. Mixing the two makes the
  real change impossible to spot in a diff.
- Write the message so it's useful a year later with no memory of the session:
  what changed and why, not just what file was touched.

Commit as work reaches a coherent stopping point, not only at the end of a
session.

## Companion documents

- **`PLAN.md`** — the active plan. Currently the calendar inversion: making
  Google Calendar the source of truth for scheduling, with the sheet reduced to
  intake and approval. Supersedes `TODO.md` for anything it covers.
- **`PROGRESS.md`** — what is being worked on right now, and what's done. Read
  it at the start of a session; update it as work lands.
- **`TODO.md`** — unordered idea inbox. Not a commitment or a plan.
