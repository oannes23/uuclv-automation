# One-time setup: building rooms as bookable Calendar resources

Done once, by a Google Workspace administrator (james@uuclv.org), in the
Google Admin console. This turns each part of the building into a "room" that
Google Calendar can book, so one calendar event can reserve the Worship Hall
and Google shows when that room is busy.

Plan reference: `PLAN.md` decision D15, Phase 1.

Google moves Admin console menus around now and then. If a label below doesn't
match, type the name of the page into the **search box at the top of the Admin
console**. That always works.

---

## Part 1 — Turn off automatic room replacement

When a room turns down a booking (because it's already taken), Google can
quietly swap in a "similar" room. For us that would mean an event moving from
the Worship Hall to the Library without anyone deciding it. Turn it off.

1. Go to https://admin.google.com and sign in as **james@uuclv.org**.
2. In the search box at the top, type **Global room settings** and open it.
3. Find **Allow automatic room replacement** and turn it **off**.
4. Click **Save**.

## Part 2 — Create the buildings

Every room has to belong to a building. We make two: the real one, and a
clearly labelled test building so test rooms never get mixed up with real ones.

1. Menu (☰, top left) → **Directory** → **Buildings and resources**.
2. Under **Resource management**, click **Open** (or **Manage resources**).
3. Click the **Buildings** tab (or **Manage buildings**), then **Add building**.
4. Fill in:
   - Building name: `UUCLV`
   - Building ID: `uuclv`
   - Floors: `1`
   - Address: the church's street address (optional)
5. Click **Add building**.
6. Click **Add building** again and fill in:
   - Building name: `STAGING (test only)`
   - Building ID: `staging`
   - Floors: `1`
7. Click **Add building**.

## Part 3 — Create the real rooms

Go back to the **Resources** tab and click **Add resource** once for each row
below. Leave anything not listed blank.

| Resource name | Building | Category     | Type    | Floor |
|---------------|----------|--------------|---------|-------|
| Worship Hall  | UUCLV    | Meeting space | Hall   | 1     |
| Social Hall   | UUCLV    | Meeting space | Hall   | 1     |
| Library       | UUCLV    | Meeting space | Room   | 1     |
| Multigen Area | UUCLV    | Meeting space | Room   | 1     |
| Parking Lot   | UUCLV    | Other         | Outdoor | 1    |

- **Capacity** is optional. If you know a room's rough capacity, enter it;
  Calendar shows it when someone picks a room.
- Spell the names **exactly** as above. The script matches form answers to
  rooms by these names.

## Part 4 — Create the test rooms

Two test rooms are enough to check what happens when two events want the same
room versus different rooms.

| Resource name        | Building            | Category      | Type | Floor |
|----------------------|---------------------|---------------|------|-------|
| STAGING Worship Hall | STAGING (test only) | Meeting space | Hall | 1     |
| STAGING Social Hall  | STAGING (test only) | Meeting space | Hall | 1     |

## Part 5 — Copy each room's email address

Every room gets a long, auto-generated email address that looks like
`c_1888abc…@resource.calendar.google.com`. The script books rooms by these
addresses.

1. In the **Resources** list, click a room's name.
2. Copy the **Resource email** shown on its details page.
3. Repeat for all 7 rooms. Paste the list (room name + email) back to Claude,
   or into the `Config` tab of the matching spreadsheet once that tab exists.

These addresses aren't passwords, but like calendar IDs they stay out of the
git repo and live only in each spreadsheet's `Config` tab.

## Part 6 — Wait, then check

New rooms usually show up in Google Calendar within a few minutes, but Google
says it can take up to 24 hours.

To check: open Google Calendar as automation@uuclv.org, create a test event,
open its details, and click **Rooms**. All 7 should be listed. Close the event
without saving.
