/**
 * TEMPORARY: Phase 1 experiment (PLAN.md risk R1). Delete after Phase 1.
 *
 * Finds out how Workspace room resources respond to double bookings, so we
 * know whether "warn, don't block" is achievable. Books the two STAGING rooms
 * on automation@'s own calendar, about 9 weeks out, then logs what each room
 * answered.
 *
 *   A  one-off, Worship Hall, 10:00-11:00                     (baseline)
 *   B  one-off, Worship Hall, 10:30-11:30, overlaps A          same room
 *   C  one-off, Social Hall,  10:30-11:30, overlaps A          different room
 *   D  weekly x10, Worship Hall 10:00-11:00, week 1 hits A     1 of 10 conflicts
 *   E  weekly x10, Social Hall 14:00-15:00                     (baseline series)
 *   F  weekly x10, Social Hall 14:30-15:30, every week hits E  10 of 10 conflict
 *
 * Run spikeRoomConflicts() from the editor, read the log, then look at the
 * STAGING rooms in Google Calendar if you like. spikeCleanup() deletes every
 * event this created.
 */

const SPIKE_TAG_ = 'uuclvSpike';

function spikeRoomConflicts() {
  const rooms = readRooms_(SpreadsheetApp.getActive());
  const worship = findRoomEmail_(rooms, 'STAGING Worship Hall');
  const social = findRoomEmail_(rooms, 'STAGING Social Hall');
  const day = spikeMonday_(new Date(), 63);

  const plan = [
    ['A', worship, day, '10:00', '11:00', null],
    ['B', worship, day, '10:30', '11:30', null],
    ['C', social, day, '10:30', '11:30', null],
    ['D', worship, day, '10:00', '11:00', 'RRULE:FREQ=WEEKLY;COUNT=10'],
    ['E', social, day, '14:00', '15:00', 'RRULE:FREQ=WEEKLY;COUNT=10'],
    ['F', social, day, '14:30', '15:30', 'RRULE:FREQ=WEEKLY;COUNT=10'],
  ];

  const created = plan.map(function (p) {
    const ev = Calendar.Events.insert(spikeEvent_(p[0], p[1], p[2], p[3], p[4], p[5]),
      'primary', { sendUpdates: 'none' });
    // Give the room time to answer before the next booking competes with it.
    Utilities.sleep(5000);
    return { label: p[0], id: ev.id, recurring: !!p[5] };
  });

  Utilities.sleep(20000);

  const lines = ['Spike results for week of ' + day + ' (room response per event):'];
  created.forEach(function (c) {
    const ev = Calendar.Events.get('primary', c.id);
    lines.push(c.label + ' series/event: ' + roomStatus_(ev));
    if (c.recurring) {
      const inst = Calendar.Events.instances('primary', c.id, { maxResults: 20 }).items || [];
      lines.push('   instances: ' + inst.map(function (i, n) {
        return 'w' + (n + 1) + '=' + roomStatus_(i);
      }).join(' '));
    }
  });
  Logger.log(lines.join('\n'));
}

function spikeCleanup() {
  const items = Calendar.Events.list('primary', {
    privateExtendedProperty: SPIKE_TAG_ + '=1', maxResults: 250,
  }).items || [];
  // Without singleEvents, list() returns each series' master *and* its
  // exception occurrences (e.g. a date the room declined) as separate items.
  // Deleting the master removes its exceptions, so skip them; and tolerate
  // anything already gone from an earlier, interrupted run.
  const masters = items.filter(function (ev) { return !ev.recurringEventId; });
  let deleted = 0;
  masters.forEach(function (ev) {
    try {
      Calendar.Events.remove('primary', ev.id, { sendUpdates: 'none' });
      deleted++;
    } catch (err) {
      if (!/deleted|not found/i.test(String(err))) throw err;
    }
  });
  Logger.log('Deleted ' + deleted + ' spike event(s); skipped ' +
    (items.length - masters.length) + ' exception occurrence(s) removed with their series.');
}

function findRoomEmail_(rooms, name) {
  const hit = rooms.filter(function (r) { return r.name === name; })[0];
  if (!hit) throw new Error('No room named "' + name + '" in the Rooms tab.');
  return hit.email;
}

/** 'YYYY-MM-DD' of the first Monday at least `daysOut` days after `from`. */
function spikeMonday_(from, daysOut) {
  const d = new Date(from.getFullYear(), from.getMonth(), from.getDate() + daysOut);
  while (d.getDay() !== 1) d.setDate(d.getDate() + 1);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function spikeEvent_(label, roomEmail, day, start, end, rrule) {
  const tz = Session.getScriptTimeZone();
  const ev = {
    summary: 'SPIKE ' + label + ' (test, safe to delete)',
    start: { dateTime: day + 'T' + start + ':00', timeZone: tz },
    end: { dateTime: day + 'T' + end + ':00', timeZone: tz },
    attendees: [{ email: roomEmail, resource: true }],
    extendedProperties: { private: {} },
  };
  ev.extendedProperties.private[SPIKE_TAG_] = '1';
  if (rrule) ev.recurrence = [rrule];
  return ev;
}

function roomStatus_(ev) {
  const room = (ev.attendees || []).filter(function (a) { return a.resource; })[0];
  return room ? room.responseStatus : 'no-room-attendee';
}
