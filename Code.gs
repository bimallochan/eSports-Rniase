/**
 * Radhanath IASE, Kataka
 * Annual Athletic Meet 2027 & Indoor Games (Session 2026-2027)
 * Google Apps Script Backend + Admin Dashboard + Live Controls
 * -----------------------------------------------------------
 * Notice No: 2040 | Dated: 21.12.2026
 * Vercel (doPost) + Google Sites (doGet) Ready
 */

const CONFIG = {
  REG_SHEET: 'Registrations',
  DASH_SHEET: 'Dashboard',
  CTRL_SHEET: 'Admin_Control',
  EVENT_SHEET: 'Event_Wise_List',
  REG_PREFIX: 'RIASE-2027-',
  DEFAULT_MAX_OUTDOOR: 4,
  DEFAULT_MAX_INDOOR: 4,
  DEFAULT_DEADLINE: '2027-01-05 23:59'
};

const OUTDOOR_EVENTS = [
  { name: '100 mtr. Run', gender: 'Both' },
  { name: '200 mtr. Run', gender: 'Both' },
  { name: '400 mtr run', gender: 'Both' },
  { name: '800 mtr run', gender: 'Men' },
  { name: 'Long Jump', gender: 'Both' },
  { name: 'High Jump', gender: 'Both' },
  { name: 'Standing Broad Jump', gender: 'Both' },
  { name: 'Throwing Discus', gender: 'Both' },
  { name: 'Throwing Javelin', gender: 'Both' },
  { name: 'Putting the Shot', gender: 'Both' },
  { name: 'Overhead Throw', gender: 'Both' },
  { name: 'Spoon Marble', gender: 'Both' },
  { name: 'Musical Chair', gender: 'Women' }
];

const INDOOR_EVENTS = [
  'Carom Single',
  'Carom Double',
  'Carom Mix Double',
  'Chess',
  'Badminton : Single',
  'Badminton : Double',
  'Skipping'
];

const DOUBLES_EVENTS = [
  'Carom Double',
  'Carom Mix Double',
  'Badminton : Double'
];

const HEADERS = [
  'Timestamp',
  'Registration ID',
  'Full Name',
  'Roll Number',
  'Gender',
  'Course / Class',
  'Year / Semester',
  'Mobile Number',
  'Outdoor Events (Max 4)',
  'Outdoor Count',
  'Indoor Events (Max 4)',
  'Indoor Count',
  'Partner Details (Doubles)',
  'Declaration Accepted'
];

/**
 * Custom Admin Menu inside Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Athletic Meet Admin')
    .addItem('1. Build / Refresh Dashboard', 'setupAll')
    .addItem('2. Generate Event-Wise List', 'generateEventWiseList')
    .addSeparator()
    .addItem('Toggle Registration (OPEN / CLOSED)', 'toggleRegistration')
    .addItem('Format Registrations Sheet', 'formatRegistrationsSheet')
    .addToUi();
}

/**
 * Run once from Apps Script editor (or Admin Menu) to build everything
 */
function setupAll() {
  setupSheet();
  setupAdminControl();
  setupDashboard();
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Radhanath IASE — Annual Athletic Meet 2027')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Handles POST requests from Vercel / external static hosting (CORS-safe)
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const result = submitForm(payload);
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, message: 'Invalid request: ' + err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Creates & formats the Registrations tab
 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.REG_SHEET);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  formatRegistrationsSheet();
  return sheet;
}

function formatRegistrationsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!sheet) return;

  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  headerRange
    .setFontWeight('bold')
    .setFontFamily('Arial')
    .setFontSize(10)
    .setBackground('#09090b')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 32);
  sheet.setFrozenRows(1);

  if (sheet.getLastRow() > 1) {
    const body = sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length);
    body.setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
    sheet.getRange(2, 9, sheet.getLastRow() - 1, 1).setWrap(true);
    sheet.getRange(2, 11, sheet.getLastRow() - 1, 1).setWrap(true);
    sheet.getRange(2, 13, sheet.getLastRow() - 1, 1).setWrap(true);
    sheet.getRange(2, 10, sheet.getLastRow() - 1, 1).setHorizontalAlignment('center');
    sheet.getRange(2, 12, sheet.getLastRow() - 1, 1).setHorizontalAlignment('center');
  }

  // Filter for admin sorting/searching
  if (!sheet.getFilter()) {
    sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 2), HEADERS.length).createFilter();
  }

  // Clean column widths
  const widths = [150, 125, 175, 115, 80, 100, 95, 115, 250, 90, 230, 85, 220, 110];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

/**
 * Live Admin Control tab (no code edits needed!)
 */
function setupAdminControl() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ctrl = ss.getSheetByName(CONFIG.CTRL_SHEET);
  if (!ctrl) {
    ctrl = ss.insertSheet(CONFIG.CTRL_SHEET);
  }
  if (ctrl.getLastRow() === 0) {
    ctrl.getRange('A1:C1').merge().setValue('ADMIN CONTROL PANEL — Annual Athletic Meet 2027')
      .setBackground('#09090b').setFontColor('#ffffff').setFontWeight('bold').setFontSize(12)
      .setHorizontalAlignment('center').setVerticalAlignment('middle');
    ctrl.setRowHeight(1, 36);

    ctrl.getRange('A2:C2').setValues([['Setting', 'Value (Edit Here)', 'Description']])
      .setBackground('#f4f4f5').setFontWeight('bold').setFontSize(10);

    const rows = [
      ['Registration Status', 'OPEN', 'Use OPEN or CLOSED (blocks new form submissions instantly)'],
      ['Deadline (YYYY-MM-DD HH:MM)', CONFIG.DEFAULT_DEADLINE, 'Auto-closes registration after this IST date & time'],
      ['Enforce Deadline', 'YES', 'YES or NO'],
      ['Max Outdoor Events', CONFIG.DEFAULT_MAX_OUTDOOR, 'Maximum Track & Field events allowed per student'],
      ['Max Indoor Events', CONFIG.DEFAULT_MAX_INDOOR, 'Maximum Indoor Games allowed per student'],
      ['Block Duplicate Roll No', 'YES', 'YES or NO'],
      ['Block Duplicate Mobile', 'NO', 'YES or NO'],
      ['Closed Message', 'Registration is currently closed by Athletic Society, Radhanath IASE.', 'Shown to students if closed']
    ];
    ctrl.getRange(3, 1, rows.length, 3).setValues(rows).setFontSize(10);

    // Dropdown validations for admin convenience
    const statusRule = SpreadsheetApp.newDataValidation().requireValueInList(['OPEN', 'CLOSED'], true).build();
    const yesNoRule = SpreadsheetApp.newDataValidation().requireValueInList(['YES', 'NO'], true).build();
    ctrl.getRange('B3').setDataValidation(statusRule).setBackground('#ecfdf5').setFontWeight('bold').setFontColor('#065f46');
    ctrl.getRange('B5').setDataValidation(yesNoRule);
    ctrl.getRange('B8').setDataValidation(yesNoRule);
    ctrl.getRange('B9').setDataValidation(yesNoRule);
    ctrl.getRange('B4').setBackground('#fffbeb');
    ctrl.getRange('B6:B7').setBackground('#eff6ff').setHorizontalAlignment('center');
    ctrl.getRange('B10').setWrap(true);

    ctrl.setColumnWidth(1, 230);
    ctrl.setColumnWidth(2, 230);
    ctrl.setColumnWidth(3, 390);
    ctrl.setRowHeights(3, rows.length, 28);
    ctrl.getRange('A2:C10').setBorder(true, true, true, true, true, true, '#e4e4e7', SpreadsheetApp.BorderStyle.SOLID);
  }
  return ctrl;
}

function getControlSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ctrl = ss.getSheetByName(CONFIG.CTRL_SHEET);
  if (!ctrl || ctrl.getLastRow() < 10) {
    return {
      status: 'OPEN',
      deadline: CONFIG.DEFAULT_DEADLINE,
      enforceDeadline: true,
      maxOutdoor: CONFIG.DEFAULT_MAX_OUTDOOR,
      maxIndoor: CONFIG.DEFAULT_MAX_INDOOR,
      blockDupRoll: true,
      blockDupPhone: false,
      closedMsg: 'Registration is currently closed.'
    };
  }
  const vals = ctrl.getRange('B3:B10').getDisplayValues().map(r => String(r[0] || '').trim());
  return {
    status: (vals[0] || 'OPEN').toUpperCase(),
    deadline: vals[1] || CONFIG.DEFAULT_DEADLINE,
    enforceDeadline: (vals[2] || 'YES').toUpperCase() === 'YES',
    maxOutdoor: parseInt(vals[3], 10) || CONFIG.DEFAULT_MAX_OUTDOOR,
    maxIndoor: parseInt(vals[4], 10) || CONFIG.DEFAULT_MAX_INDOOR,
    blockDupRoll: (vals[5] || 'YES').toUpperCase() === 'YES',
    blockDupPhone: (vals[6] || 'NO').toUpperCase() === 'YES',
    closedMsg: vals[7] || 'Registration is currently closed.'
  };
}

/**
 * 1-click toggle from the custom Admin menu
 */
function toggleRegistration() {
  const ctrl = setupAdminControl();
  const cell = ctrl.getRange('B3');
  const current = String(cell.getDisplayValue() || 'OPEN').toUpperCase();
  const next = current === 'OPEN' ? 'CLOSED' : 'OPEN';
  cell.setValue(next);
  cell.setBackground(next === 'OPEN' ? '#ecfdf5' : '#fef2f2');
  cell.setFontColor(next === 'OPEN' ? '#065f46' : '#991b1b');
  SpreadsheetApp.getUi().alert('Registration status is now: ' + next);
}

/**
 * Builds clean Excel-grade Dashboard with KPI cards, Course/Year matrix,
 * Outdoor & Indoor live event counts, and a Bar Chart
 */
function setupDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let dash = ss.getSheetByName(CONFIG.DASH_SHEET);
  if (!dash) {
    dash = ss.insertSheet(CONFIG.DASH_SHEET, 0); // Place first tab
  }
  dash.clear();
  dash.getCharts().forEach(c => dash.removeChart(c));
  dash.setHiddenGridlines(true);

  const R = CONFIG.REG_SHEET;

  // Title Banner
  dash.getRange('A1:G1').merge()
    .setValue('RADHANATH IASE, KATAKA  ·  ANNUAL ATHLETIC MEET 2027 DASHBOARD')
    .setBackground('#09090b').setFontColor('#ffffff').setFontWeight('bold')
    .setFontSize(13).setHorizontalAlignment('left').setVerticalAlignment('middle');
  dash.getRange('A2:G2').merge()
    .setValue('Notice No. 2040  |  Session 2026–2027  |  Live Auto-Updating Summary  |  Inauguration: 11 Jan · Meet: 12–13 Jan 2027')
    .setBackground('#f4f4f5').setFontColor('#52525b').setFontSize(9.5)
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  dash.setRowHeight(1, 38);
  dash.setRowHeight(2, 24);
  dash.setRowHeight(3, 12);

  // KPI Cards Row (Rows 4-5)
  const kpis = [
    ['A', 'TOTAL ENTRIES', `=COUNTA(${R}!B2:B)`, '#09090b', '#f4f4f5'],
    ['B', 'MEN', `=COUNTIF(${R}!E2:E,"Men")`, '#1d4ed8', '#eff6ff'],
    ['C', 'WOMEN', `=COUNTIF(${R}!E2:E,"Women")`, '#be123c', '#fff1f2'],
    ['D', 'B.Ed.', `=COUNTIF(${R}!F2:F,"B.Ed.")`, '#ea580c', '#fff7ed'],
    ['E', 'M.Ed.', `=COUNTIF(${R}!F2:F,"M.Ed.")`, '#0d9488', '#f0fdfa'],
    ['F', 'STATUS', `=${CONFIG.CTRL_SHEET}!B3`, '#065f46', '#ecfdf5']
  ];
  kpis.forEach(([col, label, formula, fg, bg]) => {
    dash.getRange(`${col}4`).setValue(label)
      .setFontSize(9).setFontWeight('bold').setFontColor('#71717a')
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('bottom');
    dash.getRange(`${col}5`).setFormula(formula)
      .setFontSize(20).setFontWeight('bold').setFontColor(fg)
      .setBackground(bg).setHorizontalAlignment('center').setVerticalAlignment('middle');
    dash.getRange(`${col}4:${col}5`).setBorder(true, true, true, true, false, false, '#e4e4e7', SpreadsheetApp.BorderStyle.SOLID);
  });
  dash.setRowHeight(4, 22);
  dash.setRowHeight(5, 42);
  dash.setRowHeight(6, 14);

  // Course x Year x Gender Matrix (Rows 7-12)
  dash.getRange('A7:E7').merge().setValue('COURSE & YEAR BREAKDOWN')
    .setBackground('#09090b').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange('A8:E8').setValues([['Course / Year', 'Men', 'Women', 'Total', 'Avg Events/Student']])
    .setBackground('#f4f4f5').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  const cyRows = [
    ['B.Ed. — 1st Year', 'B.Ed.', '1st Year'],
    ['B.Ed. — 2nd Year', 'B.Ed.', '2nd Year'],
    ['M.Ed. — 1st Year', 'M.Ed.', '1st Year'],
    ['M.Ed. — 2nd Year', 'M.Ed.', '2nd Year']
  ];
  cyRows.forEach(([lbl, crs, yr], idx) => {
    const r = 9 + idx;
    dash.getRange(`A${r}`).setValue(lbl).setFontWeight('bold').setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(`=COUNTIFS(${R}!F2:F,"${crs}",${R}!G2:G,"${yr}",${R}!E2:E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(`=COUNTIFS(${R}!F2:F,"${crs}",${R}!G2:G,"${yr}",${R}!E2:E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
    dash.getRange(`E${r}`).setFormula(`=IF(D${r}=0,0,ROUND((SUMIFS(${R}!J2:J,${R}!F2:F,"${crs}",${R}!G2:G,"${yr}")+SUMIFS(${R}!L2:L,${R}!F2:F,"${crs}",${R}!G2:G,"${yr}"))/D${r},1))`).setHorizontalAlignment('center');
  });
  dash.getRange('A13').setValue('Grand Total').setFontWeight('bold');
  dash.getRange('B13').setFormula('=SUM(B9:B12)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('C13').setFormula('=SUM(C9:C12)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('D13').setFormula('=SUM(D9:D12)').setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('E13').setFormula(`=IF(D13=0,0,ROUND((SUM(${R}!J2:J)+SUM(${R}!L2:L))/D13,1))`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange('A13:E13').setBackground('#f4f4f5');
  dash.getRange('A7:E13').setBorder(true, true, true, true, true, true, '#e4e4e7', SpreadsheetApp.BorderStyle.SOLID);

  dash.setRowHeight(7, 26);
  dash.setRowHeight(14, 14);

  // Outdoor Events Breakdown (Rows 15-29)
  dash.getRange('A15:D15').merge().setValue('OUTDOOR — TRACK & FIELD EVENTS (LIVE COUNT)')
    .setBackground('#ea580c').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange('A16:D16').setValues([['Event Name', 'Men', 'Women', 'Total']])
    .setBackground('#fff7ed').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  OUTDOOR_EVENTS.forEach((ev, idx) => {
    const r = 17 + idx;
    dash.getRange(`A${r}`).setValue(ev.name).setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(ev.gender === 'Women' ? '=0' : `=COUNTIFS(${R}!$I$2:$I,"*"&A${r}&"*",${R}!$E$2:$E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(ev.gender === 'Men' ? '=0' : `=COUNTIFS(${R}!$I$2:$I,"*"&A${r}&"*",${R}!$E$2:$E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
  });
  const outEnd = 17 + OUTDOOR_EVENTS.length - 1;
  dash.getRange(`A${outEnd + 1}`).setValue('Total Outdoor Slots').setFontWeight('bold');
  dash.getRange(`B${outEnd + 1}`).setFormula(`=SUM(B17:B${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`C${outEnd + 1}`).setFormula(`=SUM(C17:C${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`D${outEnd + 1}`).setFormula(`=SUM(D17:D${outEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`A${outEnd + 1}:D${outEnd + 1}`).setBackground('#fff7ed');
  dash.getRange(`A15:D${outEnd + 1}`).setBorder(true, true, true, true, true, true, '#fed7aa', SpreadsheetApp.BorderStyle.SOLID);
  dash.setRowHeight(15, 26);

  // Indoor Games Breakdown (Right side next to Outdoor or clean below)
  const inStart = outEnd + 3;
  dash.getRange(`A${inStart}:D${inStart}`).merge().setValue('INDOOR GAMES (LIVE COUNT)')
    .setBackground('#0d9488').setFontColor('#ffffff').setFontWeight('bold').setFontSize(10).setVerticalAlignment('middle');
  dash.getRange(`A${inStart + 1}:D${inStart + 1}`).setValues([['Event Name', 'Men', 'Women', 'Total']])
    .setBackground('#f0fdfa').setFontWeight('bold').setFontSize(9.5).setHorizontalAlignment('center');

  INDOOR_EVENTS.forEach((evName, idx) => {
    const r = inStart + 2 + idx;
    dash.getRange(`A${r}`).setValue(evName).setFontSize(9.5);
    dash.getRange(`B${r}`).setFormula(`=COUNTIFS(${R}!$K$2:$K,"*"&A${r}&"*",${R}!$E$2:$E,"Men")`).setHorizontalAlignment('center');
    dash.getRange(`C${r}`).setFormula(`=COUNTIFS(${R}!$K$2:$K,"*"&A${r}&"*",${R}!$E$2:$E,"Women")`).setHorizontalAlignment('center');
    dash.getRange(`D${r}`).setFormula(`=B${r}+C${r}`).setFontWeight('bold').setHorizontalAlignment('center');
  });
  const inEnd = inStart + 2 + INDOOR_EVENTS.length - 1;
  dash.getRange(`A${inEnd + 1}`).setValue('Total Indoor Slots').setFontWeight('bold');
  dash.getRange(`B${inEnd + 1}`).setFormula(`=SUM(B${inStart + 2}:B${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`C${inEnd + 1}`).setFormula(`=SUM(C${inStart + 2}:C${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`D${inEnd + 1}`).setFormula(`=SUM(D${inStart + 2}:D${inEnd})`).setFontWeight('bold').setHorizontalAlignment('center');
  dash.getRange(`A${inEnd + 1}:D${inEnd + 1}`).setBackground('#f0fdfa');
  dash.getRange(`A${inStart}:D${inEnd + 1}`).setBorder(true, true, true, true, true, true, '#99f6e4', SpreadsheetApp.BorderStyle.SOLID);
  dash.setRowHeight(inStart, 26);

  // Column widths
  dash.setColumnWidth(1, 210);
  dash.setColumnWidth(2, 100);
  dash.setColumnWidth(3, 100);
  dash.setColumnWidth(4, 100);
  dash.setColumnWidth(5, 130);
  dash.setColumnWidth(6, 115);
  dash.setColumnWidth(7, 25);

  // Live Bar Chart for Outdoor Events
  const outChart = dash.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(dash.getRange(`A16:C${outEnd}`))
    .setOption('title', 'Outdoor Events — Men vs Women')
    .setOption('colors', ['#1d4ed8', '#be123c'])
    .setOption('isStacked', true)
    .setOption('legend', { position: 'top' })
    .setOption('backgroundColor', '#ffffff')
    .setPosition(15, 5, 10, 0)
    .build();
  dash.insertChart(outChart);

  return dash;
}

/**
 * Generates a clean, printable Event-Wise Participant Sheet for referees on the ground
 */
function generateEventWiseList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const reg = ss.getSheetByName(CONFIG.REG_SHEET);
  if (!reg || reg.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('No registrations found yet!');
    return;
  }

  let out = ss.getSheetByName(CONFIG.EVENT_SHEET);
  if (!out) {
    out = ss.insertSheet(CONFIG.EVENT_SHEET);
  }
  out.clear();

  const data = reg.getRange(2, 1, reg.getLastRow() - 1, HEADERS.length).getValues();
  const rows = [['Type', 'Event Name', 'Reg ID', 'Name', 'Roll No', 'Gender', 'Course & Year', 'Mobile', 'Partner Details']];

  const pushEvent = (type, evName, colIdx) => {
    data.forEach(r => {
      const listStr = String(r[colIdx] || '');
      if (listStr && listStr !== 'None' && listStr.indexOf(evName) !== -1) {
        const isDouble = DOUBLES_EVENTS.indexOf(evName) !== -1;
        rows.push([
          type,
          evName,
          r[1], // Reg ID
          r[2], // Name
          r[3], // Roll No
          r[4], // Gender
          r[5] + ' (' + r[6] + ')',
          r[7], // Mobile
          isDouble ? r[12] : ''
        ]);
      }
    });
  };

  OUTDOOR_EVENTS.forEach(e => pushEvent('Outdoor', e.name, 8));
  INDOOR_EVENTS.forEach(e => pushEvent('Indoor', e, 10));

  out.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  out.getRange(1, 1, 1, rows[0].length)
    .setBackground('#09090b').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
  out.setFrozenRows(1);
  out.autoResizeColumns(1, rows[0].length);
  if (!out.getFilter()) {
    out.getRange(1, 1, rows.length, rows[0].length).createFilter();
  }
  SpreadsheetApp.getUi().alert('Event-wise list generated with ' + (rows.length - 1) + ' total event entries!');
}

/**
 * Handles form submission (uses live Admin_Control settings)
 */
function submitForm(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const ctrl = getControlSettings();

    if (ctrl.status !== 'OPEN') {
      return { success: false, message: ctrl.closedMsg };
    }

    if (ctrl.enforceDeadline) {
      const parsed = new Date(ctrl.deadline.replace(' ', 'T') + ':00+05:30');
      if (!isNaN(parsed.getTime()) && Date.now() > parsed.getTime()) {
        return { success: false, message: 'Registration closed! Last date was ' + ctrl.deadline + ' IST.' };
      }
    }

    const fullName = String(payload.fullName || '').trim();
    const rollNo = String(payload.rollNo || '').trim().toUpperCase();
    const gender = String(payload.gender || '').trim();
    const course = String(payload.course || '').trim();
    const year = String(payload.year || '').trim();
    const phone = String(payload.phone || '').replace(/\D/g, '');
    const outdoorEvents = Array.isArray(payload.outdoorEvents) ? payload.outdoorEvents : [];
    const indoorEvents = Array.isArray(payload.indoorEvents) ? payload.indoorEvents : [];
    const partnerDetails = String(payload.partnerDetails || '').trim();
    const declaration = Boolean(payload.declaration);

    if (!fullName || !rollNo || !gender || !course || !year) {
      return { success: false, message: 'Please fill in all required student details.' };
    }
    if (gender !== 'Men' && gender !== 'Women') {
      return { success: false, message: 'Please select a valid gender (Men or Women).' };
    }
    if (!/^[6-9]\d{9}$/.test(phone)) {
      return { success: false, message: 'Please enter a valid 10-digit mobile number.' };
    }
    if (outdoorEvents.length === 0 && indoorEvents.length === 0) {
      return { success: false, message: 'Please select at least 1 event (Outdoor or Indoor).' };
    }
    if (outdoorEvents.length > ctrl.maxOutdoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxOutdoor + ' Outdoor events allowed.' };
    }
    if (indoorEvents.length > ctrl.maxIndoor) {
      return { success: false, message: 'Maximum ' + ctrl.maxIndoor + ' Indoor games allowed.' };
    }
    if (gender === 'Men' && outdoorEvents.indexOf('Musical Chair') !== -1) {
      return { success: false, message: 'Musical Chair is only for Women.' };
    }
    if (gender === 'Women' && outdoorEvents.indexOf('800 mtr run') !== -1) {
      return { success: false, message: '800 mtr run is only for Men.' };
    }

    const hasDoubles = indoorEvents.some(ev => DOUBLES_EVENTS.indexOf(ev) !== -1);
    if (hasDoubles && !partnerDetails) {
      return { success: false, message: 'Please enter Partner Name & Roll No for selected Double / Mix Double event(s).' };
    }
    if (!declaration) {
      return { success: false, message: 'Please accept the declaration before submitting.' };
    }

    const sheet = setupSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow > 1 && (ctrl.blockDupRoll || ctrl.blockDupPhone)) {
      const existingData = sheet.getRange(2, 4, lastRow - 1, 5).getValues();
      for (let i = 0; i < existingData.length; i++) {
        const existingRoll = String(existingData[i][0] || '').trim().toUpperCase();
        const existingPhone = String(existingData[i][4] || '').replace(/\D/g, '');
        if (ctrl.blockDupRoll && existingRoll === rollNo) {
          return {
            success: false,
            message: 'Roll Number "' + rollNo + '" is already registered! Contact Secretary, Athletic Society for any change.'
          };
        }
        if (ctrl.blockDupPhone && existingPhone === phone) {
          return {
            success: false,
            message: 'Mobile Number "' + phone + '" is already registered!'
          };
        }
      }
    }

    const serial = String(lastRow).padStart(4, '0');
    const regId = CONFIG.REG_PREFIX + serial;
    const timestamp = new Date();

    const row = [
      timestamp,
      regId,
      fullName,
      rollNo,
      gender,
      course,
      year,
      phone,
      outdoorEvents.length ? outdoorEvents.join(', ') : 'None',
      outdoorEvents.length,
      indoorEvents.length ? indoorEvents.join(', ') : 'None',
      indoorEvents.length,
      hasDoubles ? partnerDetails : 'N/A',
      'Yes'
    ];

    sheet.appendRow(row);

    return {
      success: true,
      regId: regId,
      timestamp: Utilities.formatDate(timestamp, Session.getScriptTimeZone() || 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
      summary: {
        fullName, rollNo, gender, course, year, phone,
        outdoorEvents, indoorEvents,
        partnerDetails: hasDoubles ? partnerDetails : ''
      }
    };
  } catch (err) {
    return { success: false, message: 'Server error: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}
