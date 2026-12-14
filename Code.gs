/**
 * WTM Ethiopia × GDGoC BITS · Talent Roadmap Tracker
 *
 * One click builds the unified tracker:
 *   - 6 mentor tabs (Pod 1A … Pod 3B), 25 mentees each: attendance per session (P / AE / AU),
 *     weekly lab check (1 / 0.5 / 0), automatic engagement status, attendance %, labs %, eligibility.
 *   - "Monday Review": every mentee who is not Active, across all pods, for the Tracking Coordinator.
 *   - The student weekly check-in form, a red/yellow/green hours board, totals and a reps leaderboard.
 *
 * Setup (5 minutes):
 *   1. Create a blank Google Sheet. Extensions → Apps Script. Paste this file. Save.
 *   2. Run setupScoreboard. Allow the permissions it asks for.
 *   3. Add mentees to "Students" (name, track, pod, Telegram), then
 *      menu "WTM Scoreboard" → "Update pods and form".
 *   4. Share the form link (Settings) in each pod's #Announcements. Done.
 *
 * Weekly loop: mentors fill their pod tab by Saturday 20:00 EAT.
 * The Tracking Coordinator opens "Monday Review" every Monday morning.
 */

const CONFIG = {
  programStart: '2027-01-04',   // Monday of Week 01
  weeks: 21,
  maxStudents: 150,
  green: 10,                    // hours: 10+ green, 7–9.9 yellow, under 7 red
  yellow: 7,
  podSize: 25,
};

const PODS = ['Pod 1A', 'Pod 1B', 'Pod 2A', 'Pod 2B', 'Pod 3A', 'Pod 3B'];
const POD_FIRST_ROW = 3;      // mentee rows 3..27
const WEEK_COL = 8;           // column H: Week 01 · S1
const POD_HEAD = ['Name', 'Pod', 'Attendance', 'Labs', 'Status', 'Triad sprint', 'Eligible'];

const C = { blue: '#0076CE', sky: '#4FC2F8', mint: '#1DE9B6', teal: '#01BFA5', navy: '#0B2A4A',
            green: '#C8F7E8', yellow: '#FFF1C2', red: '#FFD3D3' };

// Responses columns (the order of the form questions, after the timestamp)
const COL = { name: 'B', track: 'C', week: 'D', learn: 'E', build: 'F', ship: 'G', link: 'H',
              shipped: 'I', reps: 'J', reviews: 'K', posted: 'L', stuck: 'M', goal: 'N' };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('WTM Scoreboard')
    .addItem('Update pods and form', 'refreshNames')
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
  students.getRange('A1:D1').setValues([['Name', 'Track', 'Pod', 'Telegram']]);
  students.getRange('A2:D4').setValues([['Example Student 1', 'A', 'Pod 1A', '@example1'],
                                        ['Example Student 2', 'B', 'Pod 2A', '@example2'],
                                        ['Example Student 3', 'C', 'Pod 3B', '@example3']]);
  students.getRange('C2:C' + (CONFIG.maxStudents + 1)).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(PODS).build());
  header_(students.getRange('A1:D1'));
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
  PODS.forEach(p => buildPod_(ss, p));
  buildReview_(ss);
  refreshNames();

  const order = ['Monday Review'].concat(PODS, ['Leaderboard', 'Board', 'Totals', 'Students', 'Responses', 'Settings']);
  order.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(ss.getSheetByName('Students'));
  SpreadsheetApp.getUi().alert('Tracker ready.\n\n1. Add mentees in "Students" (name, track, pod, Telegram).\n' +
    '2. Menu "WTM Scoreboard" → "Update pods and form".\n3. Share the form link from "Settings".');
}

function buildForm_(title) {
  const form = FormApp.create('WTM Ethiopia · Weekly Check-in');
  form.setDescription('Every Saturday, after Session 2. One minute. Honest numbers.\nVolume beats talent. No zero weeks.')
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
  s.getRange('A1:B7').setValues([
    ['Program start (Monday of Week 01)', new Date(CONFIG.programStart + 'T00:00:00')],
    ['Current week', ''],
    ['Check-in form (share this)', form.getPublishedUrl()],
    ['Form editor', form.getEditUrl()],
    ['Green from (hours)', CONFIG.green],
    ['Yellow from (hours)', CONFIG.yellow],
    ['Report week (Mon–Fri: last week · Sat–Sun: this week)', ''],
  ]);
  s.getRange('B2').setFormula('=MAX(1, MIN(' + CONFIG.weeks + ', INT((TODAY()-B1)/7)+1))');
  s.getRange('B7').setFormula('=MAX(1, MIN(' + CONFIG.weeks + ', INT((TODAY()-B1)/7)+1-IF(WEEKDAY(TODAY(),2)<6,1,0)))');
  s.getRange('A1:A7').setFontWeight('bold');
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
      // Two reds in a row (last two finished weeks; no check-in counts as red) → Monday check-in.
      blank('IF(Settings!$B$2<3,"",IF(AND(N(INDEX(Board!$C' + r + ':$' + last + r + ',1,Settings!$B$2-1))<Settings!$B$6,' +
            'N(INDEX(Board!$C' + r + ':$' + last + r + ',1,Settings!$B$2-2))<Settings!$B$6),"Check in Monday",""))'),
    ]);
  }
  t.getRange(2, 1, CONFIG.maxStudents, head.length).setFormulas(rows);
  t.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Check in Monday')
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

function buildPod_(ss, pod) {
  const t = sheet_(ss, pod);
  t.clear();
  const nW = CONFIG.weeks * 3;
  const last = colLetter_(WEEK_COL + nW - 1);
  t.getRange('A1').setValue(pod + ' · fill by Saturday 20:00 EAT · S1 = mid-week session, S2 = Saturday lab, Lab = 1 / 0.5 / 0')
    .setFontWeight('bold').setFontColor(C.navy);
  const head = POD_HEAD.slice();
  for (let w = 1; w <= CONFIG.weeks; w++) {
    const k = (w < 10 ? '0' : '') + w;
    head.push('W' + k + ' S1', 'W' + k + ' S2', 'W' + k + ' Lab');
  }
  t.getRange(2, 1, 1, head.length).setValues([head]);
  header_(t.getRange(2, 1, 1, head.length));

  const n = CONFIG.podSize, f = [];
  for (let r = POD_FIRST_ROW; r < POD_FIRST_ROW + n; r++) {
    const row = '$H' + r + ':$' + last + r;
    const blank = (x) => '=IF($A' + r + '="","",' + x + ')';
    const at = (o) => 'IFERROR(OFFSET($H' + r + ',0,' + o + '),"")';
    f.push([
      blank('"' + pod + '"'),
      blank('IFERROR((COUNTIF(' + row + ',"P")+COUNTIF(' + row + ',"AE"))/(COUNTIF(' + row + ',"P")+COUNTIF(' + row + ',"AE")+COUNTIF(' + row + ',"AU")),"")'),
      blank('IFERROR(SUM(' + row + ')/COUNT(' + row + '),"")'),
      // Rolling 14 days = the report week and the week before.
      blank('LET(off,3*(Settings!$B$7-1),now_s1,' + at('off') + ',now_s2,' + at('off+1') + ',now_lab,' + at('off+2') +
            ',prev_s1,' + at('off-3') + ',prev_s2,' + at('off-2') + ',prev_lab,' + at('off-1') +
            ',IF(AND(now_s1="",now_s2="",now_lab=""),"No data",' +
            'IF(OR(AND(now_s1="AU",now_s2="AU"),AND(prev_s2="AU",now_s1="AU"),AND(prev_s1="AU",prev_s2="AU"),AND(ISNUMBER(now_lab),now_lab=0,ISNUMBER(prev_lab),prev_lab=0)),"At-Risk",' +
            'IF(OR(now_s1="AU",now_s2="AU",prev_s1="AU",prev_s2="AU",AND(ISNUMBER(now_lab),now_lab<1),AND(ISNUMBER(prev_lab),prev_lab<1)),"Needs Check-in","Active"))))'),
    ]);
  }
  t.getRange(POD_FIRST_ROW, 2, n, 4).setFormulas(f);
  const elig = [];
  for (let r = POD_FIRST_ROW; r < POD_FIRST_ROW + n; r++) {
    elig.push(['=IF($A' + r + '="","",IF(AND(N($C' + r + ')>=0.75,N($D' + r + ')>=0.8,$F' + r + '=TRUE),"Yes","Not yet"))']);
  }
  t.getRange(POD_FIRST_ROW, 7, n, 1).setFormulas(elig);
  t.getRange(POD_FIRST_ROW, 6, n, 1).insertCheckboxes();
  t.getRange(POD_FIRST_ROW, 3, n, 2).setNumberFormat('0%');

  const attend = SpreadsheetApp.newDataValidation().requireValueInList(['P', 'AE', 'AU']).build();
  const lab = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 1)
    .setHelpText('1 = complete, 0.5 = partial, 0 = missing').build();
  for (let w = 0; w < CONFIG.weeks; w++) {
    t.getRange(POD_FIRST_ROW, WEEK_COL + 3 * w, n, 2).setDataValidation(attend);
    t.getRange(POD_FIRST_ROW, WEEK_COL + 3 * w + 2, n, 1).setDataValidation(lab);
  }
  const status = t.getRange(POD_FIRST_ROW, 5, n, 1);
  const grid = t.getRange(POD_FIRST_ROW, WEEK_COL, n, nW);
  t.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('At-Risk').setBackground(C.red).setBold(true).setRanges([status]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Needs Check-in').setBackground(C.yellow).setRanges([status]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Active').setBackground(C.green).setRanges([status]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('AU').setBackground(C.red).setRanges([grid]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberEqualTo(0).setBackground(C.red).setRanges([grid]).build(),
  ]);
  t.setFrozenRows(2);
  t.setFrozenColumns(1);
  t.setColumnWidth(1, 200);
  t.setColumnWidths(WEEK_COL, nW, 58);
  grid.setHorizontalAlignment('center');
}

function buildReview_(ss) {
  const v = sheet_(ss, 'Monday Review');
  v.clear();
  v.getRange('A1').setValue('Monday Review · everyone who is not Active in the report week (Settings!B7)')
    .setFontSize(14).setFontWeight('bold').setFontColor(C.navy);
  v.getRange('A3:E3').setValues([['Name', 'Pod', 'Attendance', 'Labs', 'Status']]);
  header_(v.getRange('A3:E3'));
  const all = PODS.map(p => "'" + p + "'!A" + POD_FIRST_ROW + ':E' + (POD_FIRST_ROW + CONFIG.podSize - 1)).join(';');
  v.getRange('A4').setFormula('=IFERROR(QUERY({' + all + '},"select Col1,Col2,Col3,Col4,Col5 where Col1 is not null and Col5 <> \'Active\' order by Col5, Col2",0),"Everyone is Active.")');
  v.getRange('G3:K3').setValues([['Pod', 'Mentees', 'At-Risk', 'Needs Check-in', 'Eligible']]);
  header_(v.getRange('G3:K3'));
  const rows = PODS.map((p, i) => {
    const r = "'" + p + "'!";
    const span = (c) => r + c + POD_FIRST_ROW + ':' + c + (POD_FIRST_ROW + CONFIG.podSize - 1);
    return [p, '=COUNTA(' + span('A') + ')', '=COUNTIF(' + span('E') + ',"At-Risk")',
            '=COUNTIF(' + span('E') + ',"Needs Check-in")', '=COUNTIF(' + span('G') + ',"Yes")'];
  });
  v.getRange(4, 7, PODS.length, 5).setValues(rows);
  v.getRange(4, 3, 200, 2).setNumberFormat('0%');
  v.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('At-Risk').setBackground(C.red).setBold(true)
      .setRanges([v.getRange('E4:E400')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Needs Check-in').setBackground(C.yellow)
      .setRanges([v.getRange('E4:E400')]).build(),
  ]);
  v.setFrozenRows(3);
  v.setColumnWidth(1, 200);
}

/** Adds new mentees from "Students" to their pod tab and to the form's name list. Never moves or deletes rows. */
function refreshNames() {
  const ss = SpreadsheetApp.getActive();
  const id = PropertiesService.getDocumentProperties().getProperty('FORM_ID');
  if (!id) { SpreadsheetApp.getUi().alert('Run setupScoreboard first.'); return; }
  const roster = ss.getSheetByName('Students').getRange('A2:C').getValues()
    .map(r => [String(r[0]).trim(), String(r[2]).trim()]).filter(r => r[0]);
  const full = [];
  PODS.forEach(p => {
    const t = ss.getSheetByName(p);
    const cells = t.getRange(POD_FIRST_ROW, 1, CONFIG.podSize, 1);
    const have = cells.getValues().map(r => String(r[0]).trim());
    roster.filter(r => r[1] === p && have.indexOf(r[0]) < 0).forEach(r => {
      const free = have.indexOf('');
      if (free < 0) { full.push(r[0] + ' (' + p + ' is full)'); return; }
      have[free] = r[0];
    });
    cells.setValues(have.map(x => [x]));
  });
  const names = roster.map(r => r[0]);
  const item = FormApp.openById(id).getItems(FormApp.ItemType.LIST)[0].asListItem();
  item.setChoiceValues(names.length ? names : ['(set up students first)']);
  ss.toast(names.length + ' mentees in the form.' + (full.length ? ' Not placed: ' + full.join(', ') : ''), 'WTM Scoreboard', 10);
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
