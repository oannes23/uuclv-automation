# UUCLV Events: Admin Guide

*How to review, approve and manage event requests and the church calendar.*

> **Please don't edit this document.** It is published automatically from the system's own documentation, and any edits here are replaced the next time it is updated. To suggest a change or ask a question, add a comment (select the text, then **Insert › Comment**).

> **The new event system went live on December 22, 2026.** If you used the old one, read "What changed" first.

## Quick start

**To handle a new request:**

1. Open the **UUCLV Events** spreadsheet and go to the **Intake** tab.
2. Read the row's **Preview**. Check that the date, time and room look right.
3. Set **Approval** to **Approved** or **Rejected**.
4. Wait about 20 seconds, then read **Notes** to see what happened.

**To change, skip or cancel something already approved:** do it in **Google Calendar**, never in the spreadsheet.

**To add an event yourself:** put it straight on the calendar and add a room. You don't need the form.

## What changed

| Before | Now |
|---|---|
| Two forms, one for single events and one for repeating events | One form for everything: [UUCLV Event Request](https://docs.google.com/forms/d/e/1FAIpQLSflSNoRqBFDqJDZmfvKxFlalXRHXCPCRz-UD66KeiDt-4lauw/viewform) |
| Approving in the old spreadsheet | Approving in the new **UUCLV Events** spreadsheet, on the **Intake** tab |
| A separate Building Reservations calendar | Rooms are booked on the event itself, and a room says no if it's already taken |
| The website read the spreadsheet | The website reads the calendars, so changes made in Calendar show up on the site |
| Repeating events had to be set up again every January | Existing groups carry on into 2027 by themselves |

- **Please don't approve anything in the old spreadsheet.** It can still put events on the calendar, but without booking a room, and you can end up with the same event twice.
- **Please don't add to the Building Reservations calendar.** Nothing reads it anymore.
- **Events already on the calendars were moved over,** with their rooms booked. Nobody needs to submit them again for 2027.

## 1. How it all fits together

1. A member fills out the **UUCLV Event Request** form.
2. Their answers arrive as a new row on the **Intake** tab of the **UUCLV Events** spreadsheet, marked **Pending**, with a **Preview** that explains the request and points out any problems.
3. You review the row and set it to **Approved** (or **Rejected**).
4. Approving puts the event on the church's Google Calendar, books the rooms, and emails the person who asked.
5. The website reads the calendar, so the event appears there automatically.

**The calendar is the real record.** The spreadsheet is only the inbox. After an event is approved, make every change (new time, skipped date, different room, cancellation) in **Google Calendar**, not in the spreadsheet. You can also add events straight to the calendar without a form.

## 2. Reviewing a new request

Open the **UUCLV Events** spreadsheet and go to the **Intake** tab. Each row is one request. The columns that matter most:

| Column | What it is |
|---|---|
| **Approval** | Pending, Approved or Rejected. This is the one you change. |
| **Approved by** | Filled in for you when the event is created. |
| The form's questions | Exactly what the person answered. |
| **Submission ID** | A short code like R261205-3F9A, for reference. |
| **Preview** | The system's summary of the request. Read this first. |
| **Notes** | What the system did, and anything that needs your attention. |
| **Event link** | A link to the calendar event, once it exists. |

### Reading the Preview

The Preview describes the request in plain words, such as *"The first and third Sunday of each month, 10:00 AM - 11:30 AM"*, followed by the dates. Lines that start with a symbol need a look:

- **✖ means a problem that blocks approval.** For example, *"The end time is not after the start time."* Fix the answer (see section 3) or contact the person. If you set a row with a ✖ to Approved, it goes back to Pending and Notes says why.
- **⚠ means something for you to judge.** Approval still works. For example:
  - *"Social Hall is already booked on Sun, Feb 7. If approved, the room will turn down that date only."* The room's own calendar already has something then. You can approve anyway and sort out that date with the person, or ask them to pick another time or room.
  - *"Asked for extra time to set up or clean up."* See section 6.
  - *"The first date has already passed."*

**Room conflicts only count bookings that are already on the calendar.** Two requests that are both still Pending don't warn about each other. Once you approve one, the room will turn the other down.

## 3. Fixing a request before approving it

You can correct a Pending row by typing in its cells, for example a mistyped date or a missing room. The Preview updates on its own within a few seconds.

- **Dates:** type them like `1/15/2027`.
- **Times:** type them like `7:00 PM` or `7pm`. A bare `7` won't work, because it could be morning or evening.
- **Rooms:** use the room names exactly as they appear on the **Rooms** tab, separated by commas.
- **Days of the week:** full names separated by commas, like `Monday, Wednesday`.

For bigger changes (a different kind of event, or a completely different schedule), it's usually easier to approve what they sent and then change the event in Google Calendar. Or ask them to fill out the form again.

## 4. Approving

Click the row's **Approval** cell and choose **Approved**. Within about 20 seconds:

- The event is created on the right calendar (see section 7), with the rooms booked.
- **Event link** and **Approved by** fill in, and **Notes** records what happened. For example, *"Approved by admin@uuclv.org. Booked Social Hall. Emailed member@example.org."*
- The person who asked gets an email from the church office saying the event is approved, with its dates and room. Replies to that email come to the office.

**To approve several rows at once,** copy a cell that says Approved and paste it into the other rows' Approval cells.

**Only the approvers can approve:** admin@, james@ and automation@uuclv.org. The list is on the **Config** tab. If anyone else sets a row to Approved, it goes back to Pending.

### If a room says no

Each room has its own calendar and turns down any time it's already booked. After approval, Notes tells you if that happened:

- *"Social Hall turned down Fri, Jan 15 (already booked). Its other dates are booked."* The event is on the calendar for every date, but the room isn't reserved on Jan 15. The approval email tells the person the office will contact them about that date.
- *"Social Hall turned this down (already booked)."* The event is on the calendar without that room.

In Google Calendar, a room that said no appears **crossed out** in the event's guest list. To fix it, pick another room or time for that date (see section 8).

## 5. Rejecting

Choose **Rejected**. **No email is sent.** Please contact the person yourself, so you can explain why and suggest another option. Nothing is put on the calendar.

## 6. Setup and cleanup time

The form asks whether the person needs extra time before or after the event. If they answer yes:

- The Preview says so before you approve.
- When you approve, the office gets an email: *"Setup time requested: (event name)"*.

Contact them to agree on the times. Then either lengthen the event in Google Calendar, or add a separate booking for the room.

## 7. The three calendars

Where an event lives decides who sees it:

| Calendar | Who sees it | On the website? |
|---|---|---|
| **UUCLV Member Events** | Members and friends | Yes, in the members' listings |
| **UUCLV Public Events** | Everyone | Yes |
| **UUCLV Private Events** | The office, and organizers the office has shared it with | **Never** |

The form's "Who is this event for?" answer picks the calendar. To change who sees an event later, move it to another calendar (see section 8).

**Advertising** is controlled by tags on the last line of the event's description:

- `#flash`: the Friday Flash email newsletter
- `#sunday`: Sunday service announcements
- `#social`: Facebook and Instagram

Add or remove a tag by editing the description. The website's event lists hide these tags, but they do show in the event's details on the calendar itself.

**Regular groups that were moved over have no end date.** They keep repeating until someone ends them. When a group stops meeting, end its series (see section 8) so its room is free again. Groups that sign up with the new form are booked for up to 12 months, then need to fill it out again.

## 8. Making changes in Google Calendar

Open **calendar.google.com** signed in as the office account. For any change, click the event, then click the **pencil** to edit it, and click **Save** when done.

When you change one meeting of a **repeating event**, Calendar asks what to change:

- **This event:** only the meeting you clicked.
- **This and following events:** that meeting and every one after it.
- **All events:** the whole series.

Common tasks:

- **Change the time or date:** edit the times and save.
- **Skip one date**, such as a holiday: click that date's meeting, click the **trash can**, and choose **This event**.
- **Cancel the event:** click it, click the trash can, and for a repeating event choose **All events**.
- **End a repeating event early:** click the first meeting that should *not* happen, click the trash can, and choose **This and following events**.
- **Add or change a room:** in the edit screen, open the **Rooms** tab on the right and choose a room. Remove a room with the **X** next to its name in the guest list. If a room appears crossed out, it's already booked then. The **Location** box is only text: typing a room there doesn't book it. If you change the room, correct the Location too.
- **Move an event to another calendar:** in the edit screen, change the calendar name shown under the event details (for example, from UUCLV Member Events to UUCLV Public Events).
- **Add an event without a form:** click the date, choose **More options**, pick one of the three calendars, add a room, and add any advertising tags to the description.

**Changing the spreadsheet never changes the calendar.** If you set an approved row back to Pending or Rejected, the Notes column reminds you that the event is still on the calendar. Delete it in Calendar if it's cancelled.

## 9. Seeing what's booked in each room

In Google Calendar, next to **Other calendars** on the left, click **+**, then **Browse resources**. Tick the rooms you want to see. Their bookings then show alongside the church calendars, each in its own color.

## 10. The website

The website's event lists come from the **UUCLV Member Events** and **UUCLV Public Events** calendars, covering the next 12 months. Events on **UUCLV Private Events** never appear.

- **Updates are automatic, about every 15 minutes.** To update right away, open the **Website** tab of the UUCLV Events spreadsheet and tick **Refresh the website now**. The box unticks itself when it's done, and **Last refreshed** changes.
- **A repeating event shows once,** at its next date, so a weekly group doesn't fill the list.
- **Where** shows the rooms that accepted the booking. A room that said no isn't shown for that date. For an off-site event with no room, it shows the event's **Location**, such as an address.
- **The lists:**
  - **All Upcoming:** the next 20 events.
  - **Members** and **Public:** the next 10 from each calendar.
  - **Flash**, **Worship** and **Socials:** the next 20 events tagged `#flash`, `#sunday` and `#social`.

**Things to check:** the **Website** tab lists anything that looks wrong. For example, a tag that isn't one of the three (*"#flsh is not a known tag"*), or a room that said no to a date. Fix these in Google Calendar, and the list clears at the next refresh. Some are fine to leave, such as a room that said no when you already know about the overlap.

## 11. Announcements with no event

Someone can ask for an announcement without an event, such as *"We need volunteers"*. On the request form they choose **No event, just an announcement**, and pick the first and last day to run it and where: the Friday Flash, the Sunday service or social media.

- **It arrives on the Intake tab like any request.** The Preview starts with *"Announcement only, no event."* Check the wording and dates, then set it to **Approved** or **Rejected**.
- **Once approved, it goes on the UUCLV Announcements calendar,** as an all-day item covering the days it should run. It never appears on the website. You'll see it at the top of the announcements in your Tuesday and Thursday emails until its last day.
- **To change or stop one,** edit or delete it on that calendar. To run it longer, move its end date.
- **To add one yourself,** create an all-day event on the UUCLV Announcements calendar and put `#flash`, `#sunday` or `#social` in the description.

## 12. The Tuesday and Thursday emails

**Tuesday morning** you get a list of everything from that day through the next Tuesday:

- **Waiting for your approval:** requests you haven't approved or rejected yet. They aren't in the rest of the list until you approve them.
- **In the building:** what's happening, when, and in which room. A ⚠ means a room said no, or no room was booked.
- **Not in the building:** Zoom and off-site events, such as the BOT meeting.
- **Announcements:** announcements with no event come first, then the next 4 weeks of events tagged for the Friday Flash, the Sunday service or social media, with their text ready to copy. Later ones are listed by name at the end.

**Thursday morning** you get the same list as it stands then, in time for the Friday Flash. Anything added or changed since Tuesday is marked **NEW** or **CHANGED**, and anything cancelled is named at the top.

The list includes private events, marked *private, do not announce*, so please don't forward the whole email. To send it to more people in the office, add them to **Digest emails** on the Config tab.

## 13. When something goes wrong

The system checks itself every 30 minutes. If something breaks, such as the website lists going blank or a request getting stuck, it emails the office and James. **The email says what happened and what to do.** If the problem lasts, you get one reminder after 3 days, and an email when it's working again. There is never more than one of these emails a day.

Messages in **Notes**, and what to do about them:

| Message | What to do |
|---|---|
| **Not approved:** (a reason) | The row went back to Pending. Fix what the reason says, then choose Approved again. |
| **Not approved:** … is not on the Approvers list | Only the approvers on the Config tab can approve. |
| **Not approved:** could not tell who set it to Approved | Choose Approved again. |
| (Room) **had not answered yet** | The room took longer than usual. Open the event link and check that the room isn't crossed out. |
| **Could not email** (address) | Let the person know yourself. |
| **Could not process this request**, or **Something went wrong** | Contact the automation volunteer (james@uuclv.org) and mention the Submission ID. |

For anything else, or if a form answer doesn't look right, contact james@uuclv.org.
