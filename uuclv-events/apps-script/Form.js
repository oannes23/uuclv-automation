/**
 * The event request form (PLAN.md D1-D7, D22), defined as data.
 *
 * formSpec_() describes every page, question and branch. buildForm()
 * turns the spec into a real Google Form, links it to this spreadsheet, and
 * sets up the Intake tab. Question titles double as the Intake column
 * headers, and the rest of the code finds columns by these titles (Q_),
 * never by position.
 *
 * Written for members with little computer experience: one short page per
 * kind of event, plain words, and every page shows only what applies to it.
 */

const FORM_TITLE_ = 'UUCLV Event Request';
const INTAKE_SHEET_ = 'Intake';
const OFFICE_EMAIL_ = 'admin@uuclv.org';

/** Question titles. These are also the Intake sheet's column headers. */
const Q_ = {
  name: 'Event name',
  description: 'Event description',
  kind: 'What kind of event is this?',
  date: 'Date of the event',
  start: 'What time does it start?',
  end: 'What time does it end?',
  firstDay: 'First day of the event',
  multiDay: 'Does the event last more than one day?',
  lastDay: 'Last day of the event',
  days: 'On which day(s) of the week?',
  freq: 'How often does it repeat?',
  weeks: 'Which week(s) of the month?',
  firstMeeting: 'Date of the first meeting',
  meetingStart: 'What time does each meeting start?',
  meetingEnd: 'What time does each meeting end?',
  repeatLength: 'How long should it keep repeating?',
  lastMeeting: 'Date of the last meeting',
  rooms: 'Which part(s) of the building will you use?',
  setupTime: 'Do you need extra time before or after your event to set up or clean up?',
  support: 'Do you need either of these?',
  audience: 'Who is this event for?',
  advertise: 'Where should we advertise it?',
  graphic: 'Would you like someone to make a graphic (a flyer image) for this event?',
};

const KIND_ANSWERS_ = {
  single: 'A single event on one day',
  allday: 'An all-day event, or one that lasts several days',
  repeating: 'A repeating event (weekly or monthly)',
};

const FREQ_ANSWERS_ = {
  weekly: 'Every week',
  biweekly: 'Every other week',
  monthly: 'Certain weeks of each month (like the 1st and 3rd Sunday)',
};

/*
 * No date question is ever optional. Safari shows today's date in grey inside
 * an empty date box, so "leave this blank" reads as "it's already filled in".
 * Instead a required choice decides whether a (required) date page appears.
 */
const MULTIDAY_ANSWERS_ = { yes: 'Yes', no: 'No, just one day' };
const REPEAT_LENGTH_ANSWERS_ = { year: 'For one year (the longest allowed)', until: 'Until a date I choose' };

const AUDIENCE_ANSWERS_ = {
  member: 'Members and Friends',
  public: 'General Public',
  private: 'Private Event',
};

const NO_ROOM_ANSWER_ = 'None. The event is off-site or online.';
const WEEK_ANSWERS_ = ['First', 'Second', 'Third', 'Fourth', 'Fifth', 'Last'];

/** Script-owned Intake columns: two before the form's columns, the rest after. */
const COL_ = {
  approval: 'Approval', approvedBy: 'Approved by',
  id: 'Submission ID', preview: 'Preview', notes: 'Notes', link: 'Event link',
};
const INTAKE_LEFT_COLUMNS_ = [COL_.approval, COL_.approvedBy];
const INTAKE_RIGHT_COLUMNS_ = [COL_.id, COL_.preview, COL_.notes, COL_.link];
/** Columns Google Forms adds itself (collectEmail is on). */
const FORM_COL_ = { timestamp: 'Timestamp', email: 'Email Address' };
const APPROVAL_STATES_ = ['Pending', 'Approved', 'Rejected'];

/** Data validation for the Approval column: a dropdown of APPROVAL_STATES_. */
function approvalRule_() {
  return SpreadsheetApp.newDataValidation().requireValueInList(APPROVAL_STATES_, true)
    .setAllowInvalid(false).build();
}

/**
 * The whole form as data. `next` on a page names the page to go to after it;
 * `goTo` on a choice sends the person to a page based on their answer.
 */
function formSpec_(roomNames) {
  const yesNo = ['Yes', 'No'];
  return {
    title: FORM_TITLE_,
    description:
      'Use this form to put an event on the church calendar or to reserve space in the building. ' +
      'The church office reviews every request, and you will get an email when yours is approved.\n\n' +
      'Questions? Email ' + OFFICE_EMAIL_ + '.',
    confirmation:
      'Thank you! Your request has been sent to the church office. ' +
      'You will get an email once it is approved.',
    pages: [
      {
        id: 'main',
        items: [
          { type: 'text', title: Q_.name, required: true },
          { type: 'paragraph', title: Q_.description, required: true,
            help: 'Tell people what the event is about. Please include a contact name and a phone number or email. ' +
              'If you have a graphic or flyer, email it to ' + OFFICE_EMAIL_ + '.' },
          { type: 'choice', title: Q_.kind, required: true, choices: [
            { value: KIND_ANSWERS_.single, goTo: 'single' },
            { value: KIND_ANSWERS_.allday, goTo: 'allday' },
            { value: KIND_ANSWERS_.repeating, goTo: 'repeat' },
          ] },
        ],
      },
      {
        id: 'single', title: 'Single event', next: 'common',
        items: [
          { type: 'date', title: Q_.date, required: true },
          { type: 'time', title: Q_.start, required: true },
          { type: 'time', title: Q_.end, required: true },
        ],
      },
      {
        id: 'allday', title: 'All-day event',
        help: 'All-day events take up the whole day, so there is no start or end time to fill in.',
        items: [
          { type: 'date', title: Q_.firstDay, required: true },
          { type: 'choice', title: Q_.multiDay, required: true, choices: [
            { value: MULTIDAY_ANSWERS_.yes, goTo: 'alldayLast' },
            { value: MULTIDAY_ANSWERS_.no, goTo: 'common' },
          ] },
        ],
      },
      {
        id: 'alldayLast', title: 'Last day', next: 'common',
        items: [
          { type: 'date', title: Q_.lastDay, required: true },
        ],
      },
      {
        id: 'repeat', title: 'Repeating event',
        help: 'If your group meets at different times on different days, please fill out this form once for each time.\n\n' +
          'Need to skip a date or cancel a meeting later? Email ' + OFFICE_EMAIL_ + '.',
        items: [
          { type: 'checkbox', title: Q_.days, required: true, options: DAY_NAMES_.slice() },
          { type: 'choice', title: Q_.freq, required: true, choices: [
            { value: FREQ_ANSWERS_.weekly, goTo: 'times' },
            { value: FREQ_ANSWERS_.biweekly, goTo: 'times' },
            { value: FREQ_ANSWERS_.monthly, goTo: 'monthly' },
          ] },
        ],
      },
      {
        id: 'monthly', title: 'Which weeks?',
        items: [
          { type: 'checkbox', title: Q_.weeks, required: true, options: WEEK_ANSWERS_.slice(),
            help: 'For example, choose First and Third for "the 1st and 3rd Sunday of each month."' },
        ],
      },
      {
        id: 'times', title: 'Dates and times',
        items: [
          { type: 'date', title: Q_.firstMeeting, required: true },
          { type: 'time', title: Q_.meetingStart, required: true },
          { type: 'time', title: Q_.meetingEnd, required: true },
          { type: 'choice', title: Q_.repeatLength, required: true, choices: [
            { value: REPEAT_LENGTH_ANSWERS_.year, goTo: 'common' },
            { value: REPEAT_LENGTH_ANSWERS_.until, goTo: 'repeatUntil' },
          ], help: 'Repeating events can be scheduled up to 12 months at a time. ' +
            'To keep going after that, fill out this form again.' },
        ],
      },
      {
        id: 'repeatUntil', title: 'Last meeting',
        items: [
          { type: 'date', title: Q_.lastMeeting, required: true },
        ],
      },
      {
        id: 'common', title: 'Rooms and advertising',
        items: [
          { type: 'checkbox', title: Q_.rooms, required: true, options: roomNames.concat([NO_ROOM_ANSWER_]) },
          { type: 'choice', title: Q_.setupTime, required: true, choices: yesNo.map(function (v) { return { value: v }; }),
            help: 'If yes, the church office will contact you to arrange it.' },
          { type: 'checkbox', title: Q_.support, required: false,
            options: ['A key holder to open and lock the building', 'Help with the audio and video equipment'] },
          { type: 'choice', title: Q_.audience, required: true, choices: [
            { value: AUDIENCE_ANSWERS_.member }, { value: AUDIENCE_ANSWERS_.public }, { value: AUDIENCE_ANSWERS_.private },
          ], help: 'Private events are not shown on the website or advertised.' },
          { type: 'checkbox', title: Q_.advertise, required: false,
            options: ADVERTISE_TAGS_.map(function (t) { return t.option; }),
            help: 'Skip this for private events.' },
          { type: 'choice', title: Q_.graphic, required: true, choices: yesNo.map(function (v) { return { value: v }; }),
            help: 'If you already have one, please email it to ' + OFFICE_EMAIL_ + '.' },
        ],
      },
    ],
  };
}

/** Structural problems in a spec, as messages. Empty means it can be built. */
function validateFormSpec_(spec) {
  const errors = [];
  const pageIds = spec.pages.map(function (p) { return p.id; });
  const titles = {};
  spec.pages.forEach(function (page, i) {
    if (page.next && pageIds.indexOf(page.next) === -1) errors.push(page.id + ': next page "' + page.next + '" does not exist');
    if (page.next && i === spec.pages.length - 1) errors.push(page.id + ': the last page cannot have a next page');
    page.items.forEach(function (item) {
      if (titles[item.title]) errors.push('Duplicate question title: "' + item.title + '"');
      titles[item.title] = true;
      (item.choices || []).forEach(function (c) {
        if (c.goTo && pageIds.indexOf(c.goTo) === -1) errors.push(item.title + ': choice goes to missing page "' + c.goTo + '"');
      });
      if (item.type === 'checkbox') {
        if (!item.options || !item.options.length) errors.push(item.title + ': checkbox has no options');
        (item.options || []).forEach(function (o) {
          if (o.indexOf(',') !== -1) errors.push(item.title + ': option "' + o + '" contains a comma, which breaks reading answers back');
        });
      }
    });
  });
  INTAKE_LEFT_COLUMNS_.concat(INTAKE_RIGHT_COLUMNS_).forEach(function (h) {
    if (titles[h]) errors.push('Question title "' + h + '" collides with a script-owned Intake column');
  });
  return errors;
}

/**
 * Create the event request form, link it to this spreadsheet, and set up the
 * Intake tab. Refuses if a form already exists (see Config "Form ID"); in
 * staging, use rebuildForm() to start over.
 */
function buildForm() {
  setupSheets();
  const ss = SpreadsheetApp.getActive();
  if (readConfig_(ss)['form id']) {
    throw new Error('A form already exists (Config "Form ID"). In staging, run rebuildForm to replace it.');
  }
  const rooms = readRooms_(ss);
  if (!rooms.length) throw new Error('The Rooms tab is empty. Add the rooms first.');
  const spec = formSpec_(rooms.map(function (r) { return r.name; }));
  const errors = validateFormSpec_(spec);
  if (errors.length) throw new Error('Form spec problems:\n- ' + errors.join('\n- '));

  const form = createFormFromSpec_(spec);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  const intake = setupIntakeSheet_(ss, form);
  setConfigValue_(ss, 'Form ID', form.getId());

  return report_([
    'Built "' + spec.title + '" and linked it to the "' + intake.getName() + '" tab.',
    'Share this link with members: ' + form.getPublishedUrl(),
    'Edit the form: ' + form.getEditUrl(),
  ].join('\n'));
}

/**
 * STAGING ONLY. Unlink and close the current form, rename its Intake tab to
 * "OLD Intake <time>" (delete it by hand when done with it), and build a
 * fresh one. The old form stays in automation@'s Drive, renamed
 * "OLD - ...", because deleting files would need a broader Drive permission.
 */
function rebuildForm() {
  const ss = SpreadsheetApp.getActive();
  if (!/^staging\b/i.test(ss.getName().trim())) {
    throw new Error('rebuildForm only runs in a STAGING spreadsheet. It replaces the form and the Intake tab.');
  }
  const oldId = readConfig_(ss)['form id'];
  if (oldId) {
    const old = FormApp.openById(oldId);
    old.removeDestination();
    old.setAcceptingResponses(false);
    old.setTitle('OLD - ' + old.getTitle());
    SpreadsheetApp.flush();
    const sheet = ss.getSheetByName(INTAKE_SHEET_);
    if (sheet) sheet.setName('OLD ' + INTAKE_SHEET_ + ' ' + Utilities.formatDate(new Date(), TIME_ZONE_, 'yyyy-MM-dd HH:mm'));
    setConfigValue_(ss, 'Form ID', '');
  }
  return buildForm();
}

function createFormFromSpec_(spec) {
  const form = FormApp.create(spec.title);
  form.setDescription(spec.description)
    .setConfirmationMessage(spec.confirmation)
    .setCollectEmail(true)
    .setRequireLogin(false)
    .setAllowResponseEdits(false)
    .setProgressBar(true);

  const breaks = {};
  const pendingChoices = []; // choices with navigation need every page break to exist first
  spec.pages.forEach(function (page, i) {
    if (i > 0) {
      const pb = form.addPageBreakItem().setTitle(page.title || '');
      if (page.help) pb.setHelpText(page.help);
      breaks[page.id] = pb;
    }
    page.items.forEach(function (it) {
      let item;
      if (it.type === 'text') item = form.addTextItem();
      else if (it.type === 'paragraph') item = form.addParagraphTextItem();
      else if (it.type === 'date') item = form.addDateItem().setIncludesYear(true);
      else if (it.type === 'time') item = form.addTimeItem();
      else if (it.type === 'checkbox') item = form.addCheckboxItem().setChoiceValues(it.options);
      else if (it.type === 'choice') { item = form.addMultipleChoiceItem(); pendingChoices.push([item, it]); }
      else throw new Error('Unknown item type ' + it.type);
      item.setTitle(it.title).setRequired(!!it.required);
      if (it.help) item.setHelpText(it.help);
    });
  });

  pendingChoices.forEach(function (pair) {
    const item = pair[0];
    item.setChoices(pair[1].choices.map(function (c) {
      return c.goTo ? item.createChoice(c.value, breaks[c.goTo]) : item.createChoice(c.value);
    }));
  });

  // A page break's go-to applies when leaving the page *before* it.
  spec.pages.forEach(function (page, i) {
    if (page.next) breaks[spec.pages[i + 1].id].setGoToPage(breaks[page.next]);
  });
  return form;
}

/** Find the tab the form writes to, rename it Intake, and add the script's columns. */
function setupIntakeSheet_(ss, form) {
  const sheet = ss.getSheets().filter(function (sh) {
    const url = sh.getFormUrl();
    return url && FormApp.openByUrl(url).getId() === form.getId();
  })[0];
  if (!sheet) throw new Error('Could not find the tab linked to the new form.');
  sheet.setName(INTAKE_SHEET_);

  sheet.insertColumnsBefore(1, INTAKE_LEFT_COLUMNS_.length);
  sheet.getRange(1, 1, 1, INTAKE_LEFT_COLUMNS_.length).setValues([INTAKE_LEFT_COLUMNS_]);
  const right = sheet.getLastColumn() + 1;
  sheet.getRange(1, right, 1, INTAKE_RIGHT_COLUMNS_.length).setValues([INTAKE_RIGHT_COLUMNS_]);

  sheet.getRange(2, 1, sheet.getMaxRows() - 1, 1).setDataValidation(approvalRule_());
  sheet.setFrozenRows(1);
  sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold');
  return sheet;
}
