/**
 * WTM Ethiopia · Talent Roadmap Scoreboard
 *
 * One click builds: a weekly check-in Google Form, a Responses sheet,
 * a red/yellow/green hours board, totals with "call within 48h" alerts, and a reps leaderboard.
 *
 * Setup (5 minutes):
 *   1. Create a blank Google Sheet. Extensions → Apps Script. Paste this file. Save.
 *   2. Run setupScoreboard. Allow the permissions it asks for.
 *   3. Add your students to the "Students" sheet (name + track), then
 *      menu "WTM Scoreboard" → "Update student list in form".
 *   4. Share the form link (Settings sheet) in the pod chat. Done.
 */

const CONFIG = {
  programStart: '2027-01-04',   // Monday of Week 01
  weeks: 21,
  maxStudents: 150,
  green: 10,                    // hours: 10+ green, 7–9.9 yellow, under 7 red
  yellow: 7,
};

const C = { blue: '#0076CE', sky: '#4FC2F8', mint: '#1DE9B6', teal: '#01BFA5', navy: '#0B2A4A',
            green: '#C8F7E8', yellow: '#FFF1C2', red: '#FFD3D3' };

// Responses columns (the order of the form questions, after the timestamp)
const COL = { name: 'B', track: 'C', week: 'D', learn: 'E', build: 'F', ship: 'G', link: 'H',
              shipped: 'I', reps: 'J', reviews: 'K', posted: 'L', stuck: 'M', goal: 'N' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('WTM Scoreboard')
    .addItem('Update student list in form', 'refreshNames')
    .addItem('Open the check-in form', 'showFormLink')
    .addToUi();
}

function setupScoreboard() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Africa/Addis_Ababa');
  const props = PropertiesService.getDocumentProperties();
  if (props.getProperty('FORM_ID')) {
    SpreadsheetApp.getUi().alert('The scoreboard is already set up. Use the "WTM Scoreboard" menu.');
    return;
  }

  const students = sheet_(ss, 'Students');
  students.clear();
  students.getRange('A1:C1').setValues([['Name', 'Track', 'Pod']]);
  students.getRange('A2:C4').setValues([['Example Student 1', 'A', 'Pod 1'],
                                        ['Example Student 2', 'B', 'Pod 1'],
                                        ['Example Student 3', 'C', 'Pod 2']]);
  header_(students.getRange('A1:C1'));
  students.setFrozenRows(1);
  students.setColumnWidth(1, 220);

  const form = buildForm_(ss.getName());
  props.setProperty('FORM_ID', form.getId());
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
  SpreadsheetApp.flush();
  const responses = ss.getSheets().find(s => s.getFormUrl());
  responses.setName('Responses');

  buildSettings_(ss, form);
  buildBoard_(ss);
  buildTotals_(ss);
  buildLeaderboard_(ss);
  refreshNames();

  const order = ['Leaderboard', 'Board', 'Totals', 'Students', 'Responses', 'Settings'];
  order.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(ss.getSheetByName('Students'));
  SpreadsheetApp.getUi().alert('Scoreboard ready.\n\n1. Add your students in "Students".\n' +
    '2. Menu "WTM Scoreboard" → "Update student list in form".\n3. Share the form link from "Settings".');
}

function buildForm_(title) {
  const form = FormApp.create('WTM Ethiopia · Weekly Check-in');
  form.setDescription('Every Saturday. One minute. Honest numbers.\nVolume beats talent. No zero weeks.')
      .setCollectEmail(false).setProgressBar(false).setShowLinkToRespondAgain(false)
      .setConfirmationMessage('Logged. See you next week. 🚀');
  const hours = FormApp.createTextValidation().requireNumberBetween(0, 40)
                .setHelpText('A number, like 3 or 2.5').build();
  const count = FormApp.createTextValidation().requireWholeNumber()
                .setHelpText('A whole number, like 25').build();

  form.addListItem().setTitle('Your name').setRequired(true).setChoiceValues(['(set up students first)']);
  form.addMultipleChoiceItem().setTitle('Track').setRequired(true).setChoiceValues(['A', 'B', 'C']);
  form.addListItem().setTitle('Week').setRequired(true)
      .setChoiceValues(Array.from({ length: CONFIG.weeks }, (_, i) => weekLabel_(i + 1)));
  form.addTextItem().setTitle('Hours: Learn').setRequired(true).setValidation(hours);
  form.addTextItem().setTitle('Hours: Build').setRequired(true).setValidation(hours);
  form.addTextItem().setTitle('Hours: Ship').setRequired(true).setValidation(hours);
  form.addTextItem().setTitle('What I shipped (link)');
  form.addMultipleChoiceItem().setTitle('Did you ship this week?').setRequired(true)
      .setChoiceValues(['Yes', 'Partial', 'No']);
  form.addTextItem().setTitle('Track reps this week').setHelpText('Commits, queries or screens. Your track\'s rep.')
      .setRequired(true).setValidation(count);
  form.addTextItem().setTitle('Reviews I gave').setRequired(true).setValidation(count);
  form.addMultipleChoiceItem().setTitle('Did you post your work publicly?').setRequired(true)
      .setChoiceValues(['Yes', 'No']);
  form.addParagraphTextItem().setTitle('Where I got stuck');
  form.addTextItem().setTitle('Next week\'s one goal');
  return form;
}

function buildSettings_(ss, form) {
  const s = sheet_(ss, 'Settings');
  s.clear();
  s.getRange('A1:B6').setValues([
    ['Program start (Monday of Week 01)', new Date(CONFIG.programStart + 'T00:00:00')],
    ['Current week', ''],
    ['Check-in form (share this)', form.getPublishedUrl()],
    ['Form editor', form.getEditUrl()],
    ['Green from (hours)', CONFIG.green],
    ['Yellow from (hours)', CONFIG.yellow],
  ]);
  s.getRange('B2').setFormula('=MAX(1, MIN(' + CONFIG.weeks + ', INT((TODAY()-B1)/7)+1))');
  s.getRange('A1:A6').setFontWeight('bold');
  s.setColumnWidth(1, 260);
  s.setColumnWidth(2, 420);
}

function buildBoard_(ss) {
  const b = sheet_(ss, 'Board');
  b.clear();
  const weeks = Array.from({ length: CONFIG.weeks }, (_, i) => weekLabel_(i + 1));
  b.getRange(1, 1, 1, 2 + CONFIG.weeks).setValues([['Name', 'Track'].concat(weeks)]);
  header_(b.getRange(1, 1, 1, 2 + CONFIG.weeks));

  const n = CONFIG.maxStudents;
  const nameF = [], weekF = [];
  for (let r = 2; r <= n + 1; r++) {
    nameF.push(['=IF(Students!A' + r + '="","",Students!A' + r + ')', '=IF(Students!A' + r + '="","",Students!B' + r + ')']);
  }
  b.getRange(2, 1, n, 2).setFormulas(nameF);
  // One formula per cell: total hours for that student and week, blank if no check-in.
  const crit = (col) => 'SUMIFS(Responses!$' + col + ':$' + col + ',Responses!$B:$B,$A{r},Responses!$D:$D,{h}$1)';
  for (let r = 2; r <= n + 1; r++) {
    const row = [];
    for (let w = 0; w < CONFIG.weeks; w++) {
      const h = colLetter_(3 + w);
      const f = '=IF($A{r}="","",IF(COUNTIFS(Responses!$B:$B,$A{r},Responses!$D:$D,{h}$1)=0,"",' +
                crit(COL.learn) + '+' + crit(COL.build) + '+' + crit(COL.ship) + '))';
      row.push(f.split('{r}').join(r).split('{h}').join(h));
    }
    weekF.push(row);
  }
  b.getRange(2, 3, n, CONFIG.weeks).setFormulas(weekF);

  const grid = b.getRange(2, 3, n, CONFIG.weeks);
  b.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThanOrEqualTo(CONFIG.green)
      .setBackground(C.green).setRanges([grid]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(CONFIG.yellow, CONFIG.green - 0.01)
      .setBackground(C.yellow).setRanges([grid]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(CONFIG.yellow)
      .setBackground(C.red).setRanges([grid]).build(),
  ]);
  b.setFrozenRows(1);
  b.setFrozenColumns(2);
  b.setColumnWidth(1, 200);
  b.setColumnWidths(3, CONFIG.weeks, 70);
  b.getRange(2, 3, n, CONFIG.weeks).setHorizontalAlignment('center');
}

function buildTotals_(ss) {
  const t = sheet_(ss, 'Totals');
  t.clear();
  const head = ['Name', 'Track', 'Check-ins', 'Hours', 'Weeks shipped', 'Reps', 'Reviews given', 'Public posts', 'Alert'];
  t.getRange(1, 1, 1, head.length).setValues([head]);
  header_(t.getRange(1, 1, 1, head.length));
  const last = colLetter_(2 + CONFIG.weeks);
  const rows = [];
  for (let r = 2; r <= CONFIG.maxStudents + 1; r++) {
    const who = 'Responses!$B:$B,$A' + r;
    const sum = (col) => 'SUMIFS(Responses!$' + col + ':$' + col + ',' + who + ')';
    const blank = (f) => '=IF($A' + r + '="","",' + f + ')';
    rows.push([
      '=Board!A' + r,
      '=Board!B' + r,
      blank('COUNTIFS(' + who + ')'),
      blank(sum(COL.learn) + '+' + sum(COL.build) + '+' + sum(COL.ship)),
      blank('COUNTIFS(' + who + ',Responses!$' + COL.shipped + ':$' + COL.shipped + ',"Yes")'),
      blank(sum(COL.reps)),
      blank(sum(COL.reviews)),
      blank('COUNTIFS(' + who + ',Responses!$' + COL.posted + ':$' + COL.posted + ',"Yes")'),
      // Two reds in a row (last two finished weeks; no check-in counts as red) → the Track Lead calls.
      blank('IF(Settings!$B$2<3,"",IF(AND(N(INDEX(Board!$C' + r + ':$' + last + r + ',1,Settings!$B$2-1))<Settings!$B$6,' +
            'N(INDEX(Board!$C' + r + ':$' + last + r + ',1,Settings!$B$2-2))<Settings!$B$6),"Call within 48h",""))'),
    ]);
  }
  t.getRange(2, 1, CONFIG.maxStudents, head.length).setFormulas(rows);
  t.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Call within 48h')
      .setBackground(C.red).setBold(true).setRanges([t.getRange(2, 9, CONFIG.maxStudents, 1)]).build(),
  ]);
  t.setFrozenRows(1);
  t.setColumnWidth(1, 200);
  t.setColumnWidth(9, 150);
}

function buildLeaderboard_(ss) {
  const l = sheet_(ss, 'Leaderboard');
  l.clear();
  l.getRange('A1').setValue('Reps leaderboard · volume beats talent');
  l.getRange('A1').setFontSize(16).setFontWeight('bold').setFontColor(C.navy);
  const head = ['#', 'Name', 'Track', 'Reps', 'Hours', 'Weeks shipped', 'Public posts'];
  l.getRange(3, 1, 1, head.length).setValues([head]);
  header_(l.getRange(3, 1, 1, head.length));
  const n = CONFIG.maxStudents + 1;
  l.getRange('B4').setFormula('=IFERROR(SORT(FILTER({Totals!A2:B' + n + ',Totals!F2:F' + n + ',Totals!D2:D' + n +
    ',Totals!E2:E' + n + ',Totals!H2:H' + n + '},Totals!A2:A' + n + '<>""),3,FALSE,4,FALSE),"")');
  l.getRange('A4').setFormula('=IFERROR(SEQUENCE(COUNTA(FILTER(Totals!A2:A' + n + ',Totals!A2:A' + n + '<>""))),"")');
  l.setFrozenRows(3);
  l.setColumnWidth(2, 220);
  l.getRange('A4:A13').setFontWeight('bold').setFontColor(C.teal);
}

/** Copies the names in "Students" into the form's name dropdown. Run after every change to Students. */
function refreshNames() {
  const ss = SpreadsheetApp.getActive();
  const id = PropertiesService.getDocumentProperties().getProperty('FORM_ID');
  if (!id) { SpreadsheetApp.getUi().alert('Run setupScoreboard first.'); return; }
  const names = ss.getSheetByName('Students').getRange('A2:A').getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
  const item = FormApp.openById(id).getItems(FormApp.ItemType.LIST)[0].asListItem();
  item.setChoiceValues(names.length ? names : ['(set up students first)']);
  ss.toast(names.length + ' students in the form.', 'WTM Scoreboard');
}

function showFormLink() {
  const id = PropertiesService.getDocumentProperties().getProperty('FORM_ID');
  SpreadsheetApp.getUi().alert(id ? FormApp.openById(id).getPublishedUrl() : 'Run setupScoreboard first.');
}

// ---------- helpers
function sheet_(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }
function header_(range) { range.setFontWeight('bold').setBackground(C.navy).setFontColor('#FFFFFF'); }
function weekLabel_(n) { return 'Week ' + (n < 10 ? '0' + n : n); }
function colLetter_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
