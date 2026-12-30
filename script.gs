/**
 * __NAME__ hunt form. Built from config.json by build.py.
 * Run setUpDuckLog once from the group's own Duck Log sheet.
 * It builds the form, sends every answer to the Hunt Log tab, and writes the
 * form address and entry IDs to a Setup tab for the phone page.
 * Question titles match the Hunt Log column headers. If you rename one, rename both.
 */
const LOG_TAB = 'Hunt Log';
const HEADER_ROW = 2;
const NAME = __NAME_JSON__;
const TIMEZONE = __TZ__;
const PAGES = __PAGES__;
const FORMULAS = __FORMULAS__;

function setUpDuckLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('FORM_ID')) {
    console.log('The form is already set up: ' + props.getProperty('FORM_URL'));
    return;
  }
  const log = ss.getSheetByName(LOG_TAB);
  if (!log) throw new Error('No Hunt Log tab. Open this script from the Duck Log sheet.');
  const headers = log.getRange(HEADER_ROW, 1, 1, log.getLastColumn()).getDisplayValues()[0];
  const missing = [];
  PAGES.forEach(p => p.items.forEach(q => { if (headers.indexOf(q.title) < 0) missing.push(q.title); }));
  if (missing.length) throw new Error('Hunt Log has no column for: ' + missing.join(', '));

  ss.setSpreadsheetTimeZone(TIMEZONE);   // an uploaded file can arrive in the wrong time zone
  FORMULAS.forEach(([tab, cell, f]) => ss.getSheetByName(tab).getRange(cell).setFormula(f));

  const form = FormApp.create(NAME + ' hunt');
  form.setDescription('One entry per day for the whole group.');
  form.setConfirmationMessage('Logged. Thanks.');

  const made = [];                 // [key, item, a sample answer]
  const pageItems = [null];
  let dayType;
  PAGES.forEach((page, n) => {
    if (n > 0) pageItems.push(form.addPageBreakItem().setTitle(page.title));
    page.items.forEach(q => {
      const key = (n === 4 ? 'off:' : '') + q.title;
      let item, sample = '1';
      if (q.type === 'date') { item = form.addDateItem(); sample = new Date(2026, 0, 15); }
      else if (q.type === 'time') { item = form.addTimeItem(); }
      else if (q.type === 'pick' || q.type === 'dayType') { item = form.addMultipleChoiceItem(); sample = q.choices[0]; }
      else if (q.type === 'paragraph') { item = form.addParagraphTextItem(); }
      else item = form.addTextItem();
      item.setTitle(q.title).setRequired(!!q.required);
      if (q.type === 'dayType') dayType = [item, q.choices];
      if (q.type === 'pick') item.setChoiceValues(q.choices);
      if (q.type === 'whole') item.setValidation(FormApp.createTextValidation()
          .setHelpText('Enter a whole number, 0 or more.').requireTextMatchesPattern('[0-9]+').build());
      if (q.type === 'number') item.setValidation(FormApp.createTextValidation()
          .setHelpText('Enter a number, 0 or more.').requireNumberGreaterThanOrEqualTo(0).build());
      made.push([key, item, sample, q.type]);
    });
  });
  // Days not hunted skip to the last page. Submitting the page before it skips that page.
  pageItems[4].setGoToPage(FormApp.PageNavigationType.SUBMIT);
  dayType[0].setChoices(dayType[1].map(c => dayType[0].createChoice(c, pageItems[c === 'Not hunted' ? 4 : 1])));

  try { form.setPublished(true); } catch (e) { console.log('Publish the form by hand: ' + e); }
  try { form.setRequireLogin(false); } catch (e) { console.log('Sign-in setting not changed: ' + e); }

  ScriptApp.newTrigger('logHunt').forForm(form).onFormSubmit().create();
  props.setProperty('FORM_ID', form.getId());
  props.setProperty('FORM_URL', form.getPublishedUrl());

  // A prefilled link is the only place Google shows the entry ID the phone page needs.
  const entries = {};
  made.forEach(([key, item, sample, type]) => {
    const answer = type === 'time' ? item.createResponse(7, 0) : item.createResponse(sample);
    const m = form.createResponse().withItemResponse(answer).toPrefilledUrl().match(/entry\.(\d+)/);
    if (!m) throw new Error('No entry ID found for ' + key);
    entries[key] = Number(m[1]);
  });
  const setup = ss.getSheetByName('Setup') || ss.insertSheet('Setup');
  setup.getRange(1, 1, 4, 2).setValues([
    ['Form action', form.getPublishedUrl().replace(/\/viewform.*$/, '/formResponse')],
    ['Form settings', form.getEditUrl()],
    ['Entry IDs', JSON.stringify(entries)],
    ['Finished', 'Leave this tab here. The phone page was built from it.'],
  ]);
  console.log('DONE. Next, open Form settings and let anyone with the link respond: ' + form.getEditUrl());
}

/** Runs by itself each time someone submits the form. */
function logHunt(e) {
  const answers = {};
  e.response.getItemResponses().forEach(r => {
    const v = r.getResponse();
    if (v !== null && String(v).trim() !== '') answers[r.getItem().getTitle()] = String(v).trim();
  });

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SpreadsheetApp.getActiveSpreadsheet().getId());
    writeHunt_(ss.getSheetByName(LOG_TAB), answers, ss.getSpreadsheetTimeZone());
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function writeHunt_(sheet, answers, zone) {
  const headers = sheet.getRange(HEADER_ROW, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const first = HEADER_ROW + 1;
  const dates = sheet.getRange(first, 1, sheet.getMaxRows() - HEADER_ROW, 1).getValues().map(r => r[0]);
  const asDay = d => d instanceof Date ? Utilities.formatDate(d, zone, 'yyyy-MM-dd') : String(d);

  let last = -1;
  let same = -1;
  dates.forEach((d, i) => {
    if (d === '') return;
    last = i;
    if (asDay(d) === answers['Date']) same = i;
  });

  const row = first + (same >= 0 ? same : last + 1);
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 100);

  // A second entry for the same day fills blanks only. Anything that disagrees goes in Notes.
  const current = sheet.getRange(row, 1, 1, headers.length).getDisplayValues()[0];
  const differs = [];
  Object.keys(answers).forEach(title => {
    const c = headers.indexOf(title);
    if (c < 0 || title === 'Notes') return;
    if (current[c] === '') {
      sheet.getRange(row, c + 1).setValue(toCell_(title, answers[title]));
    } else if (same >= 0 && title !== 'Date' && !sameValue_(title, current[c], answers[title])) {
      differs.push(title + ' ' + answers[title]);
    }
  });

  const n = headers.indexOf('Notes');
  const notes = [current[n], answers['Notes'],
    differs.length ? 'Second entry said: ' + differs.join('; ') : ''].filter(x => x);
  if (notes.length && notes.join(' | ') !== current[n]) {
    sheet.getRange(row, n + 1).setValue(toCell_('Notes', notes.join(' | ')));
  }
}

/** Numbers go in as numbers. Text that starts like a formula is kept as text. */
function toCell_(title, value) {
  if (title === 'Date' || title === 'Start time' || title === 'Stop time') return value;
  if (/^-?\d*\.?\d+$/.test(value)) return Number(value);
  return /^[=+\-@]/.test(value) ? "'" + value : value;
}

function sameValue_(title, shown, value) {
  if (title === 'Start time' || title === 'Stop time') return minutes_(shown) === minutes_(value);
  if (/^-?\d*\.?\d+$/.test(value)) return Number(String(shown).replace(/,/g, '')) === Number(value);
  return shown === value;
}

function minutes_(t) {
  const m = String(t).match(/(\d+):(\d+)\s*(AM|PM)?/i);
  if (!m) return t;
  let h = Number(m[1]);
  if (m[3]) h = h % 12 + (/pm/i.test(m[3]) ? 12 : 0);
  return h * 60 + Number(m[2]);
}
