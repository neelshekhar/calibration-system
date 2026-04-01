// ─────────────────────────────────────────────────────────────
//  AccessControl.gs  –  Phase 6: Access Control Admin
//
//  openAccessControlAdmin() → opens AccessControlAdmin.html
//  getAccessControlData()   → returns current whitelist per level
//  saveAccessControl(data)  → overwrites Access_Control rows
// ─────────────────────────────────────────────────────────────

function openAccessControlAdmin() {
  try {
    const role = getCurrentUserRole();
    if (role !== 'HR_Admin') {
      SpreadsheetApp.getUi().alert(
        'Access Denied',
        'Only HR Admins can manage the access control list.',
        SpreadsheetApp.getUi().ButtonSet.OK
      );
      return;
    }
    const html = HtmlService.createHtmlOutputFromFile('AccessControlAdmin')
      .setTitle('Manage Access Control')
      .setWidth(9999)
      .setHeight(9999);
    SpreadsheetApp.getUi().showModalDialog(html, '👥 Manage Access Control');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Error', e.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// ─────────────────────────────────────────────────────────────
//  Read current Access_Control state
//  Returns: { levels: { L1_Panelists: [...], ... }, role }
// ─────────────────────────────────────────────────────────────

function getAccessControlData() {
  try {
    const role = getCurrentUserRole();
    if (role !== 'HR_Admin') return { error: 'Access denied. HR Admin role required.' };

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCESS_CONTROL);
    if (!sheet) return { error: 'Access_Control sheet not found.' };

    const data = sheet.getDataRange().getValues();
    // Row 1 = group label, Row 2 = column headers, Row 3+ = data
    if (data.length < 2) return { levels: _emptyLevels(), role };

    const headers = data[1].map(h => String(h).trim());
    const levels  = {};

    ACCESS_LEVELS.forEach(col => {
      const idx = headers.indexOf(col);
      if (idx === -1) { levels[col] = []; return; }
      levels[col] = data.slice(2)
        .map(row => String(row[idx] || '').trim().toLowerCase())
        .filter(e => e && isValidEmail(e));
    });

    return { levels, role };
  } catch (e) {
    return { error: e.message };
  }
}

// ─────────────────────────────────────────────────────────────
//  Write updated whitelist back to Access_Control
//  updatedLevels: { L1_Panelists: [...emails], ... }
//  Returns: { success, saved, error }
// ─────────────────────────────────────────────────────────────

function saveAccessControl(updatedLevels) {
  try {
    const editorEmail = Session.getActiveUser().getEmail().toLowerCase().trim();
    const role        = getCurrentUserRole();
    if (role !== 'HR_Admin') return { success: false, error: 'Access denied.' };

    // Validate all emails
    const allEmails = Object.values(updatedLevels).flat().filter(Boolean);
    const invalid   = allEmails.filter(e => !isValidEmail(e));
    if (invalid.length > 0) {
      return { success: false, error: `Invalid email format: ${invalid.join(', ')}` };
    }

    // Must keep at least one HR Admin
    const admins = (updatedLevels['HR_Admin'] || []).filter(e => e);
    if (admins.length === 0) {
      return { success: false, error: 'You must keep at least one HR Admin in the list.' };
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCESS_CONTROL);
    if (!sheet) return { success: false, error: 'Access_Control sheet not found.' };

    // Read header rows so we know column positions
    const topData = sheet.getRange(1, 1, 2, sheet.getLastColumn()).getValues();
    const headers = topData[1].map(h => String(h).trim());
    const numCols = headers.length;

    // Build colMap: level name → column index (0-based)
    const colMap = {};
    ACCESS_LEVELS.forEach(col => { colMap[col] = headers.indexOf(col); });

    // Determine how many data rows we need
    const maxRows = Math.max(1, ...ACCESS_LEVELS.map(col => (updatedLevels[col] || []).length));

    // Clear existing data rows (row 3 onward)
    const lastRow = sheet.getLastRow();
    if (lastRow > 2) {
      sheet.getRange(3, 1, lastRow - 2, numCols).clearContent();
    }

    // Build and write new data block
    const newRows = Array.from({ length: maxRows }, () => Array(numCols).fill(''));
    ACCESS_LEVELS.forEach(col => {
      const ci = colMap[col];
      if (ci === -1) return;
      (updatedLevels[col] || []).forEach((email, ri) => {
        if (email) newRows[ri][ci] = email.toLowerCase().trim();
      });
    });
    sheet.getRange(3, 1, maxRows, numCols).setValues(newRows);

    appendAuditLog(
      editorEmail, 'HR_Admin',
      'SYSTEM', 'Access Control Update', '',
      'ADMIN', '', '',
      `Updated access list: ${allEmails.length} total entries`
    );

    return { success: true, saved: allEmails.length };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

function _emptyLevels() {
  const levels = {};
  ACCESS_LEVELS.forEach(col => { levels[col] = []; });
  return levels;
}
