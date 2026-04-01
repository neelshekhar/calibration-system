// ─────────────────────────────────────────────────────────────
//  SheetSetup.gs  –  Creates / resets all sheet tabs
//  Phase 1: Foundation
//
//  Run via:  Calibration Tools → Admin: Setup / Reset Sheets
//  Safe to re-run: existing data sheets are never deleted;
//  only structural tabs (Config, Access_Control, Distribution)
//  are recreated if they are empty or missing.
// ─────────────────────────────────────────────────────────────

function setupAllSheets() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const ui  = SpreadsheetApp.getUi();

  const result = ui.alert(
    '⚙️ Setup Calibration Sheets',
    'This will create any missing sheet tabs and populate Config + Access_Control with default values.\n\n' +
    'Existing employee/ratings/audit data will NOT be deleted.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  if (result !== ui.Button.YES) return;

  _ensureSheet(ss, SHEETS.CONFIG,          _setupConfig);
  _ensureSheet(ss, SHEETS.ACCESS_CONTROL,  _setupAccessControl);
  _ensureSheet(ss, SHEETS.EMPLOYEE_MASTER, _setupEmployeeMaster);
  _ensureSheet(ss, SHEETS.EMPLOYEES,       _setupEmployees);
  _ensureSheet(ss, SHEETS.RATINGS,         _setupRatings);
  _ensureSheet(ss, SHEETS.AUDIT_LOG,       _setupAuditLog);
  _ensureSheet(ss, SHEETS.DISTRIBUTION,    _setupDistribution);
  _ensureSheet(ss, SHEETS.IMPORT_STAGING,  _setupImportStaging);

  // Move sheets into logical order
  _reorderSheets(ss);

  ui.alert('✅ Setup Complete', 'All sheets are ready. Start by filling in Config and Access_Control, then import employee data.', ui.ButtonSet.OK);
}

// ── Helper: get or create a sheet, then run setup fn if new/empty ──
function _ensureSheet(ss, name, setupFn) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    setupFn(sheet);
    return;
  }
  // Only re-run setup if sheet has no data (row 1 empty)
  if (sheet.getLastRow() === 0) {
    setupFn(sheet);
  }
}

// ── Logical tab order ──────────────────────────────────────────
function _reorderSheets(ss) {
  const order = [
    SHEETS.CONFIG, SHEETS.ACCESS_CONTROL,
    SHEETS.EMPLOYEES, SHEETS.EMPLOYEE_MASTER,
    SHEETS.RATINGS, SHEETS.AUDIT_LOG,
    SHEETS.DISTRIBUTION, SHEETS.IMPORT_STAGING
  ];
  order.forEach((name, idx) => {
    const sheet = ss.getSheetByName(name);
    if (sheet) ss.setActiveSheet(sheet) && ss.moveActiveSheet(idx + 1);
  });
}

// ─────────────────────────────────────────────────────────────
//  CONFIG SHEET
// ─────────────────────────────────────────────────────────────
function _setupConfig(sheet) {
  sheet.clearContents();
  const rows = [
    // Section: Meta
    ['CALIBRATION SYSTEM CONFIG', '', ''],
    ['Setting',                   'Value', 'Notes'],
    ['Cycle_Name',                'Annual Calibration 2025', 'Name of this calibration cycle'],
    ['Cycle_Status',              'SETUP', 'SETUP | L1_OPEN | L2_OPEN | L3_OPEN | LOCKED'],
    ['Enforcement_Mode',          'SOFT',  'SOFT = warnings only (no hard blocks)'],
    ['', '', ''],

    // Section: Calibration Dates
    ['CALIBRATION DATES', '', ''],
    ['Setting',         'Value', 'Notes'],
    ['L1_Open',         '',      'Date L1 submission opens (dd/mm/yyyy)'],
    ['L1_Close',        '',      'Date L1 submission closes'],
    ['L2_Open',         '',      'Date L2 review opens'],
    ['L2_Close',        '',      'Date L2 review closes'],
    ['L3_Open',         '',      'Date L3 final review opens'],
    ['L3_Close',        '',      'Date L3 locks (cycle end)'],
    ['', '', ''],

    // Section: Rating Scale
    ['RATING SCALE', '', ''],
    ['Code', 'Label', 'Tier Group'],
    ['OP',   'Outstanding Performer',    'Top'],
    ['EE',   'Exceeds Expectations',     'Top'],
    ['ME',   'Meets Expectations',       'Core'],
    ['MSE',  'Meets Some Expectations',  'Low'],
    ['DNME', 'Does Not Meet Expectations','Low'],
    ['', '', ''],

    // Section: Distribution Targets (Soft)
    ['DISTRIBUTION TARGETS (SOFT — warnings only)', '', ''],
    ['Tier Group', 'Target %', 'Notes'],
    ['Top',   '30', 'OP + EE combined; soft upper bound'],
    ['Core',  '60', 'ME; centre band target'],
    ['Low',   '10', 'MSE + DNME combined; soft upper bound'],
    ['', '', ''],

    // Section: Active Designations (auto-populated after import)
    ['ACTIVE DESIGNATIONS (auto-populated on import)', '', ''],
    ['Designation', 'Count', 'Last Updated'],
    ['(run import to populate)', '', '']
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  _styleConfigSheet(sheet, rows.length);
}

function _styleConfigSheet(sheet, totalRows) {
  // Section header rows (identified by value pattern)
  const sectionRows = [1, 7, 15, 23, 30];
  sectionRows.forEach(r => {
    if (r <= totalRows) {
      sheet.getRange(r, 1, 1, 3)
        .setBackground(COLOURS.headerBg)
        .setFontColor(COLOURS.headerFg)
        .setFontWeight('bold')
        .setFontSize(10);
    }
  });

  // Column header rows (row after each section header)
  const colHeaderRows = [2, 8, 16, 24, 31];
  colHeaderRows.forEach(r => {
    if (r <= totalRows) {
      sheet.getRange(r, 1, 1, 3)
        .setBackground(COLOURS.sectionBg)
        .setFontWeight('bold');
    }
  });

  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 280);
  sheet.setFrozenRows(0);
  sheet.setTabColor(COLOURS.orange);
}

// ─────────────────────────────────────────────────────────────
//  ACCESS CONTROL SHEET
// ─────────────────────────────────────────────────────────────
function _setupAccessControl(sheet) {
  sheet.clearContents();

  const header = [['ACCESS CONTROL — Authorised Panelists']];
  sheet.getRange(1, 1, 1, ACCESS_LEVELS.length).setValues([header[0].concat(Array(ACCESS_LEVELS.length - 1).fill(''))]);
  sheet.getRange(1, 1, 1, ACCESS_LEVELS.length)
    .merge()
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center');

  // Column headers
  sheet.getRange(2, 1, 1, ACCESS_LEVELS.length)
    .setValues([ACCESS_LEVELS])
    .setBackground(COLOURS.sectionBg)
    .setFontWeight('bold');

  // Placeholder rows
  const placeholders = [
    ['manager@company.com', 'director@company.com', 'vp@company.com', 'hrbp@company.com', 'hradmin@company.com'],
    ['(add L1 managers below)', '(add L2 directors below)', '(add L3 VPs below)', '(add HR BPs below)', '(add HR Admins below)']
  ];
  sheet.getRange(3, 1, placeholders.length, ACCESS_LEVELS.length)
    .setValues(placeholders)
    .setFontColor('#9CA3AF')
    .setFontStyle('italic');

  // Format
  ACCESS_LEVELS.forEach((_, i) => sheet.setColumnWidth(i + 1, 220));
  sheet.setFrozenRows(2);
  sheet.setTabColor('#6366F1');
}

// ─────────────────────────────────────────────────────────────
//  EMPLOYEE_MASTER_RAW SHEET
// ─────────────────────────────────────────────────────────────
function _setupEmployeeMaster(sheet) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, MASTER_HEADERS.length)
    .setValues([MASTER_HEADERS])
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold');

  // Annotate key columns with notes
  const notes = {
    0:  'Primary key. Must be unique per cycle.',
    10: 'Auto-set by importEmployeeData()',
    11: 'Batch label: e.g. "Import_2025-11-15"',
    12: 'ACTIVE | SUPERSEDED. Superseded rows are previous entries for the same Employee ID.'
  };
  Object.entries(notes).forEach(([col, note]) => {
    sheet.getRange(1, parseInt(col) + 1).setNote(note);
  });

  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 120);  // Employee ID
  sheet.setColumnWidth(2, 160);  // Name
  sheet.setColumnWidth(3, 140);  // Department
  sheet.setColumnWidth(4, 200);  // Designation
  sheet.setColumnWidths(5, MASTER_HEADERS.length - 4, 150);
  sheet.setTabColor('#6B7280');
}

// ─────────────────────────────────────────────────────────────
//  EMPLOYEES SHEET  (clean, active data derived from master)
// ─────────────────────────────────────────────────────────────
function _setupEmployees(sheet) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, EMPLOYEES_HEADERS.length)
    .setValues([EMPLOYEES_HEADERS])
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold');

  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, EMPLOYEES_HEADERS.length, 150);
  sheet.setTabColor('#10B981');
}

// ─────────────────────────────────────────────────────────────
//  RATINGS SHEET
// ─────────────────────────────────────────────────────────────
function _setupRatings(sheet) {
  if (sheet.getLastRow() > 0) return; // Never wipe existing ratings

  sheet.clearContents();

  // Two-row header: group labels + column names
  const groupRow = _buildRatingsGroupRow();
  sheet.getRange(1, 1, 1, RATINGS_HEADERS.length).setValues([groupRow]);
  sheet.getRange(2, 1, 1, RATINGS_HEADERS.length).setValues([RATINGS_HEADERS]);

  // Style group header
  sheet.getRange(1, 1, 1, RATINGS_HEADERS.length)
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold')
    .setFontSize(9);

  // Style column name row
  sheet.getRange(2, 1, 1, RATINGS_HEADERS.length)
    .setBackground(COLOURS.sectionBg)
    .setFontWeight('bold')
    .setFontSize(9);

  // Colour-code column groups
  _colourRatingsGroups(sheet);

  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(2);  // Freeze EmpID + Name
  sheet.setColumnWidth(1, 110);   // EmpID
  sheet.setColumnWidth(2, 160);   // Name
  sheet.setColumnWidths(3, 6, 130);  // Identity cols
  sheet.setColumnWidths(9, RATINGS_HEADERS.length - 8, 140);  // Rating cols
  sheet.setTabColor(COLOURS.orange);
}

function _buildRatingsGroupRow() {
  // Maps column index (0-based) → group label
  const groups = [
    { start: 0,  end: 7,  label: 'EMPLOYEE IDENTITY' },
    { start: 8,  end: 8,  label: 'HRIS BASELINE' },
    { start: 9,  end: 12, label: 'L1 CALIBRATION' },
    { start: 13, end: 16, label: 'L2 CALIBRATION' },
    { start: 17, end: 20, label: 'L3 CALIBRATION' },
    { start: 21, end: 21, label: 'FINAL' }
  ];
  const row = new Array(RATINGS_HEADERS.length).fill('');
  groups.forEach(g => { row[g.start] = g.label; });
  return row;
}

function _colourRatingsGroups(sheet) {
  const groupColours = [
    { start: 1,  span: 8,  bg: '#F1F5F9' },  // Identity
    { start: 9,  span: 1,  bg: '#F0FDF4' },  // HRIS
    { start: 10, span: 4,  bg: '#EFF6FF' },  // L1
    { start: 14, span: 4,  bg: '#FFF7ED' },  // L2
    { start: 18, span: 4,  bg: '#FDF2F8' },  // L3
    { start: 22, span: 1,  bg: '#F0FDF4' }   // Final
  ];
  groupColours.forEach(g => {
    sheet.getRange(1, g.start, 1, g.span).setBackground(COLOURS.headerBg); // group row stays dark
    sheet.getRange(2, g.start, 1, g.span).setBackground(g.bg);
  });
}

// ─────────────────────────────────────────────────────────────
//  AUDIT LOG SHEET
// ─────────────────────────────────────────────────────────────
function _setupAuditLog(sheet) {
  sheet.clearContents();
  sheet.getRange(1, 1, 1, AUDIT_HEADERS.length)
    .setValues([AUDIT_HEADERS])
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold');

  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 180);  // Timestamp
  sheet.setColumnWidth(2, 200);  // Editor Email
  sheet.setColumnWidth(3, 100);  // Role
  sheet.setColumnWidths(4, AUDIT_HEADERS.length - 3, 150);
  sheet.setTabColor('#DC2626');
}

// ─────────────────────────────────────────────────────────────
//  DISTRIBUTION SHEET  (computed; refreshed by getDistribution())
// ─────────────────────────────────────────────────────────────
function _setupDistribution(sheet) {
  sheet.clearContents();

  const rows = [
    ['LIVE RATING DISTRIBUTION', '', '', '', '', ''],
    ['Last Refreshed:', '(auto-updated)', '', 'Filter:', '(all employees)', ''],
    ['', '', '', '', '', ''],
    ['Tier Group', 'Rating', 'Count', 'Actual %', 'Target %', 'Status'],
    ['Top',  'OP',   0, '0.0%', '—', ''],
    ['Top',  'EE',   0, '0.0%', '—', ''],
    ['Top',  '(Total Top)', 0, '0.0%', '30%', '⬜ No data'],
    ['Core', 'ME',   0, '0.0%', '60%', '⬜ No data'],
    ['Low',  'MSE',  0, '0.0%', '—', ''],
    ['Low',  'DNME', 0, '0.0%', '—', ''],
    ['Low',  '(Total Low)', 0, '0.0%', '10%', '⬜ No data'],
    ['', '', '', '', '', ''],
    ['Total Rated', '', 0, '', '', ''],
    ['Total Unrated', '', 0, '', '', ''],
    ['Total Employees', '', 0, '', '', '']
  ];

  sheet.getRange(1, 1, rows.length, 6).setValues(rows);

  // Style
  sheet.getRange(1, 1, 1, 6)
    .merge()
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold')
    .setFontSize(12)
    .setHorizontalAlignment('center');

  sheet.getRange(4, 1, 1, 6)
    .setBackground(COLOURS.sectionBg)
    .setFontWeight('bold');

  sheet.setColumnWidths(1, 6, 130);
  sheet.setTabColor('#8B5CF6');
}

// ─────────────────────────────────────────────────────────────
//  IMPORT STAGING SHEET
// ─────────────────────────────────────────────────────────────
function _setupImportStaging(sheet) {
  sheet.clearContents();
  sheet.getRange(1, 1).setValue('IMPORT STAGING — Temporary. Cleared after each import run.');
  sheet.getRange(1, 1)
    .setBackground(COLOURS.amber)
    .setFontWeight('bold');
  sheet.setColumnWidth(1, 400);
  sheet.setTabColor(COLOURS.amber);
}
