# apps-script/ — new UUCLV Events code (in development)

Source for the calendar-as-source-of-truth rewrite described in `PLAN.md` at
the repo root. **Not in production yet.** Production still runs
`../Code.gs`, pasted by hand into the live spreadsheet's script editor.

This folder is for whoever maintains the code. Volunteer-facing docs stay in
`../README.md`.

## Environments

| Environment | clasp project file | Owner |
|-------------|--------------------|-------|
| Staging | `../.clasp.staging.json` | automation@uuclv.org |
| Production | not yet created (Phase 5) | automation@uuclv.org |

Every environment's script and spreadsheet are owned by automation@uuclv.org,
so triggers and calendar writes don't depend on any one volunteer's account.

## Deploying

Run these from `uuclv-events/`, logged in to clasp as automation@uuclv.org
(`npx @google/clasp@3 show-authorized-user` shows which account):

```sh
npm run push:staging     # = clasp -P .clasp.staging.json push --force
```

`--force` is required whenever `appsscript.json` changed. Without it clasp
asks for confirmation, and a non-interactive shell skips the push silently
("Skipping push.").

If `appsscript.json` adds scopes or services, open the script editor, run
`ping` once, and approve the permission prompt as automation@uuclv.org.
Triggers keep failing until someone does.

## Tests

```sh
npm test
```

Node's built-in test runner, no dependencies, no `npm install`. CI runs it
on every push touching `uuclv-events/`. `test/load-apps-script.js` loads all
`apps-script/*.js` into one shared `vm` context, the way Apps Script runs
them, and tests pass fakes in place of `ScriptApp`, `CalendarApp` and the
other Google services. Pure logic (repeat rules, date math, hashtag parsing)
should live in functions that take their Google dependencies as arguments so
it can be tested this way.

## Triggers

Triggers are declared in `TRIGGER_SPECS_` (`Triggers.js`). After changing
that list, run `setupTriggers` from the editor **as automation@uuclv.org**.
It removes and reinstalls everything. If any entry is invalid, it fails
before deleting anything.

## Conventions

- Files are `.js` locally. clasp pushes them as `.gs`. All files share one
  global scope in Apps Script: no `import`/`export`.
- Trailing underscore (`foo_`) marks a private helper. Names without one are
  trigger entry points or functions meant to be run by hand from the editor.
- Timezone is `America/Los_Angeles` (Las Vegas), set in `appsscript.json`.
