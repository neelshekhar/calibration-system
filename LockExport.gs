// ─────────────────────────────────────────────────────────────
//  LockExport.gs  –  Phase 4: Lock workflow & export
//
//  Lock hierarchy:
//    L3 panelist → locks their org subtree
//    HR Admin    → locks everything (Lock All)
//    HR BP       → can unlock individual employees post-lock
//
//  Export:
//    Creates a timestamped sheet with Final_Rating per employee
// ─────────────────────────────────────────────────────────────

// ── Open lock dialog ──────────────────────────────────────────

function openLockDialog() {
  const role = getCurrentUserRole();
  if (!role) {
    SpreadsheetApp.getUi().alert('Not authorised. Your email is not in the Access_Control list.');
    return;
  }
  if (role !== 'HR_BP' && role !== 'HR_Admin') {
    SpreadsheetApp.getUi().alert('Only HR BPs and HR Admins can lock ratings.');
    return;
  }
  const html = HtmlService.createHtmlOutputFromFile('LockDialog')
    .setTitle('Lock Ratings')
    .setWidth(9999)
    .setHeight(9999);
  SpreadsheetApp.getUi().showModalDialog(html, '🔒 Lock Calibration Ratings');
}

// ─────────────────────────────────────────────────────────────
//  Called from LockDialog.html on load
//  Returns data needed to render the lock confirmation UI
// ─────────────────────────────────────────────────────────────

function getLockDialogData() {
  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  const role  = getCurrentUserRole();
  if (!role || (role !== 'HR_BP' && role !== 'HR_Admin')) {
    return { error: 'Not authorised.' };
  }

  // HR sees all employees
  const scopeEmployees = getAllActiveEmployees();

  const empIds = scopeEmployees.map(e => String(e['Employee ID']).trim());

  // Pull rating state for scoped employees
  const ratingsMap = _getRatingsSnapshot(empIds);

  // Build per-department summary
  const deptMap = {};
  scopeEmployees.forEach(emp => {
    const dept   = emp['Department'] || 'Unknown';
    const id     = String(emp['Employee ID']).trim();
    const snap   = ratingsMap[id] || {};
    const locked = snap.L3_Locked === true || snap.L3_Locked === 'TRUE';
    const rated  = !!(snap.Final_Rating);

    if (!deptMap[dept]) deptMap[dept] = { dept, total: 0, rated: 0, unrated: 0, locked: 0 };
    deptMap[dept].total++;
    if (locked) deptMap[dept].locked++;
    else if (rated) deptMap[dept].rated++;
    else deptMap[dept].unrated++;
  });

  const depts = Object.values(deptMap).sort((a,b) => a.dept.localeCompare(b.dept));

  return {
    role, email,
    depts,
    totalEmployees: empIds.length,
    cycleStatus: getConfigValue('Cycle_Status') || 'SETUP'
  };
}

// ─────────────────────────────────────────────────────────────
//  Execute the lock for selected departments
//  Called from LockDialog.html
//  selectedDepts: string[]  (empty = lock all in scope)
// ─────────────────────────────────────────────────────────────

function executeLock(selectedDepts) {
  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  const role  = getCurrentUserRole();
  if (!role || (role !== 'HR_BP' && role !== 'HR_Admin')) {
    return { success: false, error: 'Not authorised to lock ratings.' };
  }

  try {
    const allEmps = getAllActiveEmployees();

    // Filter to selected departments
    const deptSet    = new Set(selectedDepts);
    const targetEmps = allEmps.filter(e => deptSet.has(e['Department'] || 'Unknown'));

    if (targetEmps.length === 0) {
      return { success: false, error: 'No employees found for the selected department(s).' };
    }

    const empIds = targetEmps.map(e => String(e['Employee ID']).trim());
    const locked = _applyLock(empIds, email, role);

    // Notify affected managers that their employees are locked
    if (locked > 0) {
      try { _notifyManagersOnLock(targetEmps, email); }
      catch(notifyErr) { Logger.log('Lock notification error: ' + notifyErr.message); }
    }

    return { success: true, locked, total: empIds.length };

  } catch(e) {
    return { success: false, error: e.message };
  }
}

// ─────────────────────────────────────────────────────────────
//  Lock All  –  HR Admin menu action (locks every employee)
// ─────────────────────────────────────────────────────────────

function lockAllRatings() {
  const role = getCurrentUserRole();
  if (role !== 'HR_Admin') {
    SpreadsheetApp.getUi().alert('Only HR Admins can run Lock All.');
    return;
  }

  const ui     = SpreadsheetApp.getUi();
  const allEmps = getAllActiveEmployees();
  const total   = allEmps.length;

  const confirm = ui.alert(
    '🔒 Lock All Ratings',
    `This will lock ALL ${total} employee ratings, preventing any further edits by managers.\n\n` +
    `HR BPs will still be able to make overrides after locking.\n\nContinue?`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const email  = Session.getActiveUser().getEmail().toLowerCase().trim();
  const empIds = allEmps.map(e => String(e['Employee ID']).trim());
  const locked = _applyLock(empIds, email, role);

  setConfigValue('Cycle_Status', 'LOCKED');
  ui.alert('✅ Done', `${locked} of ${total} employee ratings locked.\nCycle status set to LOCKED.`, ui.ButtonSet.OK);
}

// ─────────────────────────────────────────────────────────────
//  Unlock a single employee  –  HR BP only
// ─────────────────────────────────────────────────────────────

function unlockEmployee(empId) {
  const role = getCurrentUserRole();
  if (role !== 'HR_BP' && role !== 'HR_Admin') {
    return { success: false, error: 'Only HR BPs and HR Admins can unlock employees.' };
  }

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.RATINGS);
  if (!sheet) return { success: false, error: 'Ratings sheet not found.' };

  const data   = sheet.getDataRange().getValues();
  const colHdr = data[1];
  const empIdC = colHdr.indexOf('EmpID');
  const lockC  = colHdr.indexOf('L3_Locked');

  if (lockC === -1) return { success: false, error: 'L3_Locked column not found.' };

  for (let r = 2; r < data.length; r++) {
    if (String(data[r][empIdC]).trim() === String(empId).trim()) {
      sheet.getRange(r + 1, lockC + 1).setValue(false);
      const email   = Session.getActiveUser().getEmail().toLowerCase().trim();
      const empName = data[r][colHdr.indexOf('Name')]        || '';
      const desig   = data[r][colHdr.indexOf('Designation')] || '';
      appendAuditLog(email, role, empId, empName, desig, 'UNLOCK', 'LOCKED', 'UNLOCKED', 'HR BP manual unlock');
      return { success: true };
    }
  }
  return { success: false, error: `Employee ${empId} not found in Ratings sheet.` };
}

// ─────────────────────────────────────────────────────────────
//  Export Final Ratings
// ─────────────────────────────────────────────────────────────

function exportFinalRatings() {
  const role = getCurrentUserRole();
  if (!role) {
    SpreadsheetApp.getUi().alert('Not authorised.');
    return;
  }

  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const ui        = SpreadsheetApp.getUi();
  const sheetName = `Final_Ratings_${formatDate(new Date())}`;

  // Remove existing export sheet with same name if it exists
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);

  const exportSheet = ss.insertSheet(sheetName);

  // Columns to export
  const EXPORT_COLS = [
    'EmpID', 'Name', 'Department', 'Band', 'Designation', 'Location',
    'Manager Name', 'Manager Email', 'HRIS_Rating',
    'L1_Rating', 'L1_Status', 'L1_Submitter',
    'L2_Rating', 'L2_Override_Flag', 'L2_Submitter',
    'L3_Rating', 'L3_Locked', 'L3_Submitter',
    'Final_Rating'
  ];

  const ratingsSheet = ss.getSheetByName(SHEETS.RATINGS);
  if (!ratingsSheet || ratingsSheet.getLastRow() < 3) {
    ui.alert('No ratings data found. Import employees and submit ratings first.');
    ss.deleteSheet(exportSheet);
    return;
  }

  const data   = ratingsSheet.getDataRange().getValues();
  const colHdr = data[1];   // row 2 = column names

  // Build export rows
  const exportRows = [];
  for (let r = 2; r < data.length; r++) {
    const row = EXPORT_COLS.map(col => {
      const c = colHdr.indexOf(col);
      return c !== -1 ? data[r][c] : '';
    });
    exportRows.push(row);
  }

  // Sort by Department → Name
  const deptC = EXPORT_COLS.indexOf('Department');
  const nameC = EXPORT_COLS.indexOf('Name');
  exportRows.sort((a, b) => {
    const d = String(a[deptC]).localeCompare(String(b[deptC]));
    return d !== 0 ? d : String(a[nameC]).localeCompare(String(b[nameC]));
  });

  // Write header
  exportSheet.getRange(1, 1, 1, EXPORT_COLS.length)
    .setValues([EXPORT_COLS])
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold');

  // Write data
  if (exportRows.length > 0) {
    exportSheet.getRange(2, 1, exportRows.length, EXPORT_COLS.length)
      .setValues(exportRows);
  }

  // Colour-code the Final_Rating column
  const finalC = EXPORT_COLS.indexOf('Final_Rating') + 1;
  const ratingColours = {
    OP:   { bg: '#FFF3E0', fg: '#E65100' },
    EE:   { bg: '#E8F5E9', fg: '#1B5E20' },
    ME:   { bg: '#E3F2FD', fg: '#0D47A1' },
    MSE:  { bg: '#FFF8E1', fg: '#827717' },
    DNME: { bg: '#FFEBEE', fg: '#B71C1C' }
  };
  for (let r = 0; r < exportRows.length; r++) {
    const rating = String(exportRows[r][EXPORT_COLS.indexOf('Final_Rating')] || '').trim().toUpperCase();
    const cols   = ratingColours[rating];
    if (cols) {
      exportSheet.getRange(r + 2, finalC)
        .setBackground(cols.bg)
        .setFontColor(cols.fg)
        .setFontWeight('bold');
    }
    // Grey out locked rows lightly
    if (exportRows[r][EXPORT_COLS.indexOf('L3_Locked')] === true) {
      exportSheet.getRange(r + 2, 1, 1, EXPORT_COLS.length)
        .setBackground('#F8F9FA');
    }
  }

  // Format + freeze
  exportSheet.setFrozenRows(1);
  exportSheet.setColumnWidths(1, EXPORT_COLS.length, 140);
  exportSheet.setColumnWidth(2, 180);  // Name
  exportSheet.setColumnWidth(5, 200);  // Designation
  exportSheet.setTabColor(COLOURS.green);

  // Auto-filter
  exportSheet.getRange(1, 1, 1, EXPORT_COLS.length).createFilter();

  // Summary row at top (insert before data)
  const totalRows   = exportRows.length;
  const ratedRows   = exportRows.filter(r => r[EXPORT_COLS.indexOf('Final_Rating')]).length;
  const lockedRows  = exportRows.filter(r => r[EXPORT_COLS.indexOf('L3_Locked')] === true).length;

  // Navigate to export sheet
  ss.setActiveSheet(exportSheet);

  ui.alert(
    '✅ Export Complete',
    `Sheet "${sheetName}" created.\n\n` +
    `Total employees: ${totalRows}\n` +
    `With Final Rating: ${ratedRows}\n` +
    `Locked (L3): ${lockedRows}\n` +
    `Unrated: ${totalRows - ratedRows}`,
    ui.ButtonSet.OK
  );
}

// ─────────────────────────────────────────────────────────────
//  Internal helpers
// ─────────────────────────────────────────────────────────────

/**
 * Set L3_Locked = TRUE, write L3_Submitter + L3_Timestamp
 * for every empId in the list that isn't already locked.
 * Returns count of rows actually locked.
 */
function _applyLock(empIds, lockerEmail, lockerRole) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName(SHEETS.RATINGS);
  if (!sheet || sheet.getLastRow() < 3) return 0;

  const data    = sheet.getDataRange().getValues();
  const colHdr  = data[1];
  const empIdC  = colHdr.indexOf('EmpID');
  const lockC   = colHdr.indexOf('L3_Locked');
  const submC   = colHdr.indexOf('L3_Submitter');
  const tsC     = colHdr.indexOf('L3_Timestamp');
  const nameC   = colHdr.indexOf('Name');
  const desigC  = colHdr.indexOf('Designation');

  const idSet = new Set(empIds.map(String));
  const ts    = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');

  // Batch updates as array of { rowNum, cols } to minimise API calls
  const lockUpdates  = [];
  let   lockedCount  = 0;

  for (let r = 2; r < data.length; r++) {
    const id     = String(data[r][empIdC] || '').trim();
    const locked = data[r][lockC];
    if (!idSet.has(id)) continue;
    if (locked === true || locked === 'TRUE') continue;  // already locked

    lockUpdates.push({ rowNum: r + 1, name: data[r][nameC], desig: data[r][desigC], id });
    lockedCount++;
  }

  // Write in batches
  lockUpdates.forEach(u => {
    if (lockC !== -1)  sheet.getRange(u.rowNum, lockC + 1).setValue(true);
    if (submC !== -1)  sheet.getRange(u.rowNum, submC + 1).setValue(lockerEmail);
    if (tsC   !== -1)  sheet.getRange(u.rowNum, tsC   + 1).setValue(ts);
    appendAuditLog(lockerEmail, lockerRole, u.id, u.name, u.desig, 'L3', '', 'LOCKED', 'Rating locked');
  });

  return lockedCount;
}

/**
 * Email each unique L1 manager whose employees were just locked.
 * Groups employees by their Manager Email and sends one email per manager.
 */
function _notifyManagersOnLock(lockedEmployees, lockerEmail) {
  const cycleName = getConfigValue('Cycle_Name') || 'Calibration';

  // Group by manager email
  const mgrMap = {};
  lockedEmployees.forEach(emp => {
    const mgrEmail = normaliseEmail(emp['Manager Email'] || '');
    if (!mgrEmail) return;
    if (!mgrMap[mgrEmail]) {
      mgrMap[mgrEmail] = { mgrName: emp['Manager Name'] || mgrEmail, employees: [] };
    }
    mgrMap[mgrEmail].employees.push(emp['Name'] || String(emp['Employee ID']));
  });

  Object.entries(mgrMap).forEach(([mgrEmail, info]) => {
    const empList = info.employees.map(n => `  • ${n}`).join('\n');
    const subject = `[Calibration] Ratings Locked — ${cycleName}`;
    const body =
`Hi ${info.mgrName},

This is to inform you that the calibration ratings for the following employee(s) have been locked for the ${cycleName} cycle:

${empList}

No further changes can be made by managers for these employees. If you need a correction, please contact your HR BP.

This is an automated notification from the Calibration System.`;

    try {
      MailApp.sendEmail({ to: mgrEmail, subject, body });
    } catch(e) {
      Logger.log(`Failed to notify manager ${mgrEmail}: ${e.message}`);
    }
  });
}

/**
 * Read a lightweight snapshot of L3_Locked + Final_Rating for a set of empIds.
 */
function _getRatingsSnapshot(empIds) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.RATINGS);
  if (!sheet || sheet.getLastRow() < 3) return {};

  const data   = sheet.getDataRange().getValues();
  const colHdr = data[1];
  const idC    = colHdr.indexOf('EmpID');
  const lockC  = colHdr.indexOf('L3_Locked');
  const finalC = colHdr.indexOf('Final_Rating');

  const idSet = new Set(empIds.map(String));
  const snap  = {};

  for (let r = 2; r < data.length; r++) {
    const id = String(data[r][idC] || '').trim();
    if (!idSet.has(id)) continue;
    snap[id] = {
      L3_Locked:    data[r][lockC]  || false,
      Final_Rating: data[r][finalC] || ''
    };
  }
  return snap;
}
