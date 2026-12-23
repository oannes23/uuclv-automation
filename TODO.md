# TODO

Idea inbox. Unordered, uncommitted: anything worth not forgetting goes here.
When something is picked up, move it to `PROGRESS.md`.

- **Remind groups before their series ends.** New repeating events are booked
  for up to 12 months (D5). An email about 30 days before the last date would
  keep a group from vanishing off the calendar unnoticed.
- **Website lists stop at 10 or 20 events** without saying so. A "see the full
  calendar" link under the list would cover the rest.
- **Loading state in `events.js`.** The list is empty until the feed arrives,
  which looks broken on a slow connection.
- **Stop copy-pasting `events.js` per embed.** Load it from one place instead,
  if the website allows external scripts.
- **One calendar per event** means an event can't be listed as both Member and
  Public. Fine so far.
- **Remove the one-time import code** (`Import.js`, `scripts/import-*.js`, its
  test) once the cutover has clearly settled.
