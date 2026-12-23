/**
 * Declarative trigger configuration.
 *
 * setupTriggers() makes this project's installable triggers match
 * TRIGGER_SPECS_ exactly: it deletes every trigger the running user owns in
 * this project, then installs the list below. Running it twice is harmless.
 *
 * Run it from the Apps Script editor *as automation@uuclv.org*. Triggers
 * belong to whoever installs them, and getProjectTriggers() only sees the
 * running user's triggers, so running it as anyone else leaves a second set
 * installed under their account.
 *
 * Add an entry here when a phase adds a handler (see PLAN.md).
 *
 * Spec shapes:
 *   { handler: 'name', type: 'formSubmit' }
 *   { handler: 'name', type: 'edit' }
 *   { handler: 'name', type: 'everyMinutes', minutes: 1 | 5 | 10 | 15 | 30 }
 *   { handler: 'name', type: 'weekly', day: 'TUESDAY', hour: 6 }  (some time in that hour)
 */
const TRIGGER_SPECS_ = [
  { handler: 'onIntakeSubmit', type: 'formSubmit' }, // Phase 2
  { handler: 'onSpreadsheetEdit', type: 'edit' }, // Phase 3 approvals, Phase 4 refresh checkbox
  { handler: 'rebuildEventCache', type: 'everyMinutes', minutes: 15 }, // Phase 4
  { handler: 'checkHealth', type: 'everyMinutes', minutes: 30 }, // D27 alerts
  { handler: 'sendTuesdayDigest', type: 'weekly', day: 'TUESDAY', hour: 6 }, // D28
  { handler: 'sendThursdayDigest', type: 'weekly', day: 'THURSDAY', hour: 6 }, // D28
];

const ALLOWED_TRIGGER_MINUTES_ = [1, 5, 10, 15, 30];

function setupTriggers() {
  const summary = installTriggers_(
    TRIGGER_SPECS_, ScriptApp, SpreadsheetApp.getActive(), globalThis);
  return report_(summary.join('\n'));
}

/**
 * Validate every spec first and throw before touching anything if any are
 * wrong, so a typo can never leave the project with no triggers at all.
 * Returns human-readable summary lines.
 */
function installTriggers_(specs, scriptApp, spreadsheet, scope) {
  const errors = validateTriggerSpecs_(specs, scope);
  if (errors.length) {
    throw new Error('setupTriggers: nothing changed, fix these first:\n- ' +
      errors.join('\n- '));
  }

  const existing = scriptApp.getProjectTriggers();
  existing.forEach(function (t) { scriptApp.deleteTrigger(t); });
  const summary = ['Removed ' + existing.length + ' existing trigger(s).'];

  specs.forEach(function (spec) {
    const builder = scriptApp.newTrigger(spec.handler);
    if (spec.type === 'formSubmit') {
      builder.forSpreadsheet(spreadsheet).onFormSubmit().create();
    } else if (spec.type === 'edit') {
      builder.forSpreadsheet(spreadsheet).onEdit().create();
    } else if (spec.type === 'everyMinutes') {
      builder.timeBased().everyMinutes(spec.minutes).create();
    } else if (spec.type === 'weekly') {
      builder.timeBased().onWeekDay(scriptApp.WeekDay[spec.day]).atHour(spec.hour).create();
    }
    summary.push('Installed ' + describeTriggerSpec_(spec) + '.');
  });

  summary.push(specs.length + ' trigger(s) now installed.');
  return summary;
}

function validateTriggerSpecs_(specs, scope) {
  const errors = [];
  const seen = {};
  specs.forEach(function (spec, i) {
    const label = 'spec ' + i + ' (' + (spec && spec.handler) + ')';
    if (!spec || typeof spec.handler !== 'string' || !spec.handler) {
      errors.push(label + ': missing handler name');
      return;
    }
    if (typeof scope[spec.handler] !== 'function') {
      errors.push(label + ': no function named ' + spec.handler);
    }
    if (['formSubmit', 'edit', 'everyMinutes', 'weekly'].indexOf(spec.type) === -1) {
      errors.push(label + ': unknown type ' + spec.type);
    }
    if (spec.type === 'everyMinutes' &&
        ALLOWED_TRIGGER_MINUTES_.indexOf(spec.minutes) === -1) {
      errors.push(label + ': minutes must be one of ' +
        ALLOWED_TRIGGER_MINUTES_.join(', '));
    }
    if (spec.type === 'weekly' && (DAY_NAMES_.map(function (d) { return d.toUpperCase(); }).indexOf(spec.day) === -1 ||
        !(spec.hour >= 0 && spec.hour <= 23))) {
      errors.push(label + ': needs a day such as TUESDAY and an hour from 0 to 23');
    }
    const key = spec.handler + '|' + spec.type;
    if (seen[key]) errors.push(label + ': duplicate of an earlier spec');
    seen[key] = true;
  });
  return errors;
}

function describeTriggerSpec_(spec) {
  if (spec.type === 'everyMinutes') {
    return spec.handler + ' every ' + spec.minutes + ' min';
  }
  if (spec.type === 'weekly') return spec.handler + ' on ' + spec.day + ' in the ' + spec.hour + ':00 hour';
  return spec.handler + ' on ' + spec.type;
}
