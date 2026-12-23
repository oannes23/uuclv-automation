# UUCLV Events

Members ask for an event with one form. The office approves it in a
spreadsheet. The event goes on the church's Google Calendar with its rooms
booked, and the website lists update by themselves. Live since 2026-12-22.

```
Event Request form -> Intake tab -> Approved -> Google Calendar (Member / Public / Private)
                                                     |  the office edits events here
                                                     v
                             website feed spreadsheet (rebuilt every 15 minutes)
                                                     |
                                               events.js on uuclv.org
```

**Google Calendar is the record.** The spreadsheet is only the inbox: after
approval, changing a row does nothing to the event.

## Where to look

| You want to | Go to |
|---|---|
| Approve requests or manage events | [`docs/admin-guide.md`](docs/admin-guide.md), published as a Google Doc in the Admin "Automation" folder |
| Change or deploy the code | [`apps-script/README.md`](apps-script/README.md) |
| Set up a room | [`docs/setup-room-resources.md`](docs/setup-room-resources.md) |
| Know why it works this way | [`../PLAN.md`](../PLAN.md) |

## What's in Google Drive

| File | Purpose |
|---|---|
| UUCLV Events | The private working spreadsheet: Intake, Config, Rooms, Event Cache, Website |
| UUCLV Events – Website Feed (KEEP PUBLIC) | What the website reads. Restricting it takes the website lists down. |
| UUCLV Event Request | The form |
| STAGING – … | The test copies |
| OLD – … | The systems this one replaced |

## The website embed

`events.js` is pasted into an embed block on the website's Upcoming Events
page, once per list. In each copy, set `sheetId` (the feed spreadsheet),
`sheetTab` (such as `Public` or `Members`) and `targetSelector`. After
changing `events.js`, paste it into every embed again. To see all the lists
before touching the site, use `scripts/preview-website.js`.
