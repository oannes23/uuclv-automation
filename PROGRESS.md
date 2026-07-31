# PROGRESS

Working state of the repo. Read this at the start of a session; update it as
work lands. New ideas go in `TODO.md`, not here — this file only tracks things
that are actually being worked on or are finished.

Last updated: 2026-07-30

---

## In progress

Nothing currently in flight.

---

## Up next

**`PLAN.md` — Calendar Inversion**, Phase 0 (tooling foundation): clasp,
`appsscript.json`, `setupTriggers()`, Node test harness, lint/test CI.

The plan has three open questions in it that want answers before Phase 2, but
Phases 0 and 1 aren't blocked on them.

---

## Completed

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
