# apps-script/ — UUCLV Events code

The live code behind the UUCLV Events spreadsheet. The design is in `PLAN.md`
at the repo root.

This folder is for whoever maintains the code. The office's guide is
`../docs/admin-guide.md`.

## Environments

| Environment | clasp project file | Owner |
|-------------|--------------------|-------|
| Staging | `../.clasp.staging.json` | automation@uuclv.org |
| Production | `../.clasp.production.json` | automation@uuclv.org |

Every environment's script and spreadsheet are owned by automation@uuclv.org,
so triggers and calendar writes don't depend on any one volunteer's account.

## Deploying

Run these from `uuclv-events/`, logged in to clasp as automation@uuclv.org
(`npx @google/clasp@3 show-authorized-user` shows which account):

```sh
npm run push:staging           # = scripts/push.sh staging
scripts/push.sh production     # asks for confirmation; test in staging first
```

Always deploy with `scripts/push.sh`, never bare `clasp push`. The script:

- Writes `apps-script/Version.js` (generated, gitignored) stamping the git
  commit. `ping` logs it, so you can always tell what's deployed.
- Passes `--force`. Without it, clasp asks for confirmation whenever
  `appsscript.json` changed, and a non-interactive shell skips the push
  silently ("Skipping push.").
- Works around a clasp 3.4.1 bug: a push whose *only* change is a deleted
  file is skipped as "already up to date", so the deleted file lingers in
  the remote project. The version stamp always changes, so the push always
  goes through, and a push replaces the whole remote project.
- Asks for confirmation before pushing to production.

If `appsscript.json` adds scopes or services, open the script editor, run
`ping` once, and approve the permission prompt as automation@uuclv.org.
Triggers keep failing until someone does.

## Running functions remotely (`clasp run`)

```sh
npx @google/clasp@3.4.1 -P .clasp.staging.json run ping
npx @google/clasp@3.4.1 -P .clasp.staging.json run someFunction -p '["arg1", 2]'
```

This runs the latest *pushed* code (dev mode), as automation@uuclv.org. It
needs everything from the one-time setup to stay in place:

- The script is linked to the `uuclv-events` Google Cloud project (no
  billing account; keep it that way).
- `appsscript.json` has `executionApi.access = MYSELF`, so only the owner
  can call it.
- An API-executable deployment exists (`clasp create-deployment`).
- Google asks for a fresh login now and then (`invalid_rapt`).
- clasp is logged in with the project's own OAuth client
  (`~/.config/uuclv-events/client_secret.json`, never committed) using
  `--use-project-scopes --include-clasp-scopes`. When `appsscript.json` adds
  a scope, log in again the same way.

`clasp run` prints only the function's **return value**, not its log. So
every function meant to be run by hand ends with `return report_(summary)`,
which both logs the summary and returns it.

## Publishing the guides to Google Docs

```sh
scripts/publish-docs.sh staging
```

Guides are written as Markdown in `../docs/` and published one way to
Google Docs in the Admin "Automation" folder (automation@ is Content Manager
there). The first run creates the Doc and stores its ID in Config
(`Doc ID: admin-guide`); later runs replace its content, keeping the same
file and link. Drive converts the Markdown itself. Nobody should edit the Doc:
the office comments on it, and changes go into the Markdown.

This needs the full `drive` scope and the Drive API enabled in the
`uuclv-events` Cloud project. The narrower `drive.file` can't create files in
a folder the script didn't create. Consent is per Cloud project, so
approving it in `clasp login --use-project-scopes` also covers the script
editor and triggers.

## Backups and one-time jobs

`node scripts/backup-calendars.js production "UUCLV Public Events" …` saves
every event of the named calendars to the gitignored `backups/` folder. Do
this before any script edits a live calendar. `node scripts/backup-sheet.js
production` does the same for the spreadsheet. `Import.js` and
`scripts/import-*.js` carried out the 2026-12-22 cutover and are not part of
normal running.

## Previewing the website lists

```sh
npx @google/clasp@3.4.1 -P .clasp.staging.json run rebuildEventCache   # prints the feed URL
node scripts/preview-website.js <feed URL>                             # then open http://localhost:8765/
```

Shows all six lists using the real `events.js`, reading the feed signed out,
as website visitors do.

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

## Alerts

`checkHealth` (`Health.js`) runs every 30 minutes and emails the Config
"Alert emails" when something breaks. `sendTestAlert` proves the emails
arrive. Leave "Alert emails" blank in staging, so alerts go to its Admin email
(automation@) and not to the office. After a change to the checks, run
`rebuildEventCache` and then `checkHealth`.

## The office's Tuesday and Thursday email

`Digest.js`, sent between 6 and 7 AM. `previewDigest` shows what Tuesday's email
would say now without sending it. Running `sendTuesdayDigest` by hand emails the
office and resets what Thursday's email compares against.

## Changing the live form

`updateForm` brings the existing form up to `formSpec_`: same link, same answers,
same Intake tab. It adds new pages at the end and refreshes help text and choices,
and refuses anything else. `rebuildForm` is for staging only. Question titles are
Intake column headers, so don't reword them.

## Conventions

- Files are `.js` locally. clasp pushes them as `.gs`. All files share one
  global scope in Apps Script: no `import`/`export`.
- Trailing underscore (`foo_`) marks a private helper. Names without one are
  trigger entry points or functions meant to be run by hand from the editor.
- Timezone is `America/Los_Angeles` (Las Vegas), set in `appsscript.json`.
