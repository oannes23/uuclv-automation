/**
 * One-time cutover import (PLAN.md Phase 5): bring the events already on the
 * live calendars into the new system.
 *
 * The plan is made and reviewed on a laptop (scripts/import-events.js);
 * importStep() carries out one line of it, given as JSON:
 *
 *   { key, op: 'update', calendar, eventId, expectUpdated, rooms, tags }
 *   { key, op: 'create', calendar, resource, rooms, tags }
 *   { key, op: 'remove', calendar, eventId, expectUpdated }
 *
 * calendar is 'member', 'public' or 'private'; rooms are Rooms-tab names.
 * Every step is safe to repeat, and an event changed since the plan was made
 * is refused rather than overwritten. No one is emailed.
 */

const IMPORT_WINDOW_MONTHS_ = 12;

function importStep(stepJson) {
  const step = JSON.parse(stepJson);
  const ss = SpreadsheetApp.getActive();
  const calendarId = readConfig_(ss)[AUDIENCE_CALENDAR_SETTING_[step.calendar]];
  if (!calendarId) throw new Error('Config has no ' + step.calendar + ' calendar ID.');
  const rooms = importRooms_(step.rooms || [], readRooms_(ss));

  let ev;
  if (step.op === 'create') {
    ev = (Calendar.Events.list(calendarId, { privateExtendedProperty: 'uuclvImportKey=' + step.key }).items || [])
      .filter(function (e) { return !e.recurringEventId; })[0];
    if (ev) return report_('ALREADY DONE ' + step.key);
    ev = Calendar.Events.insert(importPatch_(step.resource, step, rooms), calendarId, { sendUpdates: 'none' });
  } else {
    const current = Calendar.Events.get(calendarId, step.eventId);
    if (step.op === 'remove' && current.status === 'cancelled') return report_('ALREADY DONE ' + step.key);
    const props = (current.extendedProperties && current.extendedProperties.private) || {};
    if (step.op === 'update' && props.uuclvImportKey === step.key) return report_('ALREADY DONE ' + step.key);
    if (current.updated !== step.expectUpdated) {
      return report_('REFUSED ' + step.key + ': changed in Google Calendar since the plan was made. Make a new plan.');
    }
    if (step.op === 'remove') {
      Calendar.Events.remove(calendarId, step.eventId, { sendUpdates: 'none' });
      return report_('REMOVED ' + step.key);
    }
    if (step.op !== 'update') throw new Error('Unknown op ' + step.op);
    const patch = importPatch_(current, step, rooms);
    ev = Calendar.Events.patch({
      description: patch.description, attendees: patch.attendees, extendedProperties: patch.extendedProperties,
    }, calendarId, step.eventId, { sendUpdates: 'none' });
  }

  const now = new Date();
  const until = addMonths_(formatInZone_(now, 'yyyy-MM-dd'), IMPORT_WINDOW_MONTHS_);
  const res = awaitRoomAnswers_(calendarId, ev, rooms,
    { timeMin: now.toISOString(), timeMax: new Date(localToMs_(until, '00:00')).toISOString() });
  return report_('OK ' + step.key + (rooms.length ? ': ' + roomOutcomeNotes_(res.outcomes).join(' ') : ''));
}

/** Room names -> [{ name, email }]. Throws on a name the Rooms tab doesn't have. */
function importRooms_(names, rooms) {
  return names.map(function (n) {
    const room = rooms.filter(function (r) { return r.name === n; })[0];
    if (!room) throw new Error('The Rooms tab has no "' + n + '".');
    return room;
  });
}

/** The event with rooms, missing hashtags and the import key added, and everything else kept. */
function importPatch_(ev, step, rooms) {
  const have = {};
  (ev.attendees || []).forEach(function (a) { have[String(a.email).toLowerCase()] = true; });
  const tagged = parseHashtags_(htmlToText_(ev.description)).tags;
  const missing = (step.tags || []).filter(function (t) { return tagged.indexOf(t) === -1; });
  const props = Object.assign({}, ev.extendedProperties && ev.extendedProperties.private, { uuclvImportKey: step.key });
  return Object.assign({}, ev, {
    description: appendTags_(ev.description, missing),
    attendees: (ev.attendees || []).concat(rooms
      .filter(function (r) { return !have[r.email.toLowerCase()]; })
      .map(function (r) { return { email: r.email, resource: true }; })),
    extendedProperties: Object.assign({}, ev.extendedProperties, { private: props }),
  });
}
