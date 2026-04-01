// ─────────────────────────────────────────────────────────────
//  ImportData.gs  –  Phase 2: Employee data import & master DB
// ─────────────────────────────────────────────────────────────

// ── Entry point (called from menu) ───────────────────────────

function importEmployeeData() {
  const html = HtmlService.createHtmlOutputFromFile('FileUpload')
    .setTitle('Upload Employee Data')
    .setWidth(9999)
    .setHeight(9999);
  SpreadsheetApp.getUi().showModalDialog(html, '📂 Import Employee Data');
}

// ─────────────────────────────────────────────────────────────
//  Called from FileUpload.html after client-side parse
//  payload = {
//    headers: [...],          // raw header row from file
//    rows:    [[...], ...],   // data rows (parallel arrays)
//    fileName: '...',
//  }
//  Returns a result object that FileUpload.html renders as a summary.
// ─────────────────────────────────────────────────────────────

function processImportData(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // ── 1. Use explicit mapping from UI; fall back to auto-detect ─
    // payload.columnMapping: { 'canonical name': columnIndex, ... }
    const colMap = (payload.columnMapping && Object.keys(payload.columnMapping).length > 0)
      ? payload.columnMapping
      : resolveColumns(payload.headers);

    // Validate all required fields are mapped
    const missing = REQUIRED_IMPORT_COLS.filter(
      col => colMap[col.toLowerCase()] === undefined
    );
    if (missing.length > 0) {
      return {
        success: false,
        error: `Required fields not mapped: ${missing.join(', ')}.\n\n` +
               `Please go back and map these fields before importing.`
      };
    }

    // ── 2. Parse, validate and normalise rows ─────────────────
    const { records, warnings, rowErrors, skipped } = _parseRows(payload.rows, colMap);

    if (records.length === 0) {
      return { success: false, error: 'No valid records found after validation. Check warnings.' };
    }

    // ── 3. Deduplicate within the uploaded batch (last row wins) ─
    const seen       = new Map();  // empId → record index
    const batchDupes = [];
    records.forEach((rec, i) => {
      const id = rec['employee id'];
      if (seen.has(id)) batchDupes.push(id);
      seen.set(id, i);
    });
    const uniqueRecords = Array.from(seen.values()).map(i => records[i]);

    // ── 4. Mark existing ACTIVE rows in master as SUPERSEDED ──
    const masterSheet   = ss.getSheetByName(SHEETS.EMPLOYEE_MASTER);
    const newIds        = new Set(uniqueRecords.map(r => r['employee id']));
    const supersededCnt = _markSuperseded(masterSheet, newIds);

    // ── 5. Append new rows to Employee_Master_Raw ─────────────
    const batchLabel  = `Import_${formatBatchLabel(new Date())}`;
    const importTs    = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    _appendToMaster(masterSheet, uniqueRecords, batchLabel, importTs);

    // ── 6. Refresh Employees (clean active-only view) ─────────
    _refreshEmployeesSheet(ss, masterSheet);

    // ── 7. Initialise Ratings rows for new employees ──────────
    const { added: ratingsAdded, updated: ratingsUpdated } = _initRatingsRows(ss, uniqueRecords);

    // ── 8. Auto-update Active_Designations in Config ──────────
    _updateActiveDesignations(ss, masterSheet);

    // ── 9. Audit log ──────────────────────────────────────────
    appendAuditLog(
      Session.getActiveUser().getEmail(), 'HR_Admin',
      '—', '—', '—',
      'IMPORT',
      '—',
      `${uniqueRecords.length} records`,
      `File: ${payload.fileName} | Batch: ${batchLabel}`
    );

    // Invalidate caches so next dist/analytics load gets fresh data
    invalidateSheetCache(SHEETS.EMPLOYEES);
    invalidateRatingsCache();

    return {
      success:        true,
      fileName:       payload.fileName,
      totalRows:      payload.rows.length,
      imported:       uniqueRecords.length,
      superseded:     supersededCnt,
      batchDupes:     batchDupes.length,
      skipped:        skipped,
      warnings:       warnings,
      rowErrors:      rowErrors || [],
      newRatingsRows:     ratingsAdded,
      updatedRatingsRows: ratingsUpdated,
      batchLabel:     batchLabel
    };

  } catch (e) {
    return { success: false, error: e.message + '\n\n' + e.stack };
  }
}

// ─────────────────────────────────────────────────────────────
//  INTERNAL HELPERS
// ─────────────────────────────────────────────────────────────

/**
 * Parse raw rows into normalised record objects.
 * Returns: { records: [...], warnings: [...strings], skipped: number }
 */
function _parseRows(rows, colMap) {
  const records   = [];
  const rowErrors = [];   // rows skipped due to missing required fields
  const warnings  = [];   // rows accepted but with data quality issues
  let   skipped   = 0;

  const get = (row, canonical) => {
    const idx = colMap[canonical];
    return (idx !== undefined && idx >= 0) ? String(row[idx] || '').trim() : '';
  };

  rows.forEach((row, i) => {
    const lineNo = i + 2; // 1-based (row 1 = header)

    const empId = get(row, 'employee id');
    const name  = get(row, 'name');
    const dept  = get(row, 'department');
    const desig = get(row, 'designation');
    const mgr   = get(row, 'manager email');

    // Silently skip completely blank rows
    if (!empId && !name && !dept && !desig && !mgr) { skipped++; return; }

    // Collect all missing required fields before skipping (better UX)
    const missing = [];
    if (!empId) missing.push('Employee ID');
    if (!name)  missing.push('Name');
    if (!dept)  missing.push('Department');
    if (!desig) missing.push('Designation');
    if (!mgr)   missing.push('Manager Email');

    if (missing.length > 0) {
      rowErrors.push(`Row ${lineNo}${empId ? ` (${empId})` : ''}: missing ${missing.join(', ')} — skipped.`);
      skipped++;
      return;
    }

    // Email format check — accept but warn
    const mgrEmail = normaliseEmail(mgr);
    if (!isValidEmail(mgrEmail)) {
      warnings.push(`Row ${lineNo} (${empId}): Manager Email "${mgr}" does not look like a valid email address.`);
    }

    // Optional fields
    const empEmail  = normaliseEmail(get(row, 'employee email'));
    const band      = get(row, 'band');
    const location  = get(row, 'location');
    const mgrName   = get(row, 'manager name');
    const startDate = get(row, 'start date');
    const team      = get(row, 'team');
    // Manager_Rating: accept 'Manager_Rating', 'Manager Rating', or legacy 'HRIS_Rating' column
    const mgrRtg  = get(row, 'manager_rating') || get(row, 'manager rating') || get(row, 'hris_rating');
    // Self_Rating: employee's self-rating from the appraisal tool
    const selfRtg = get(row, 'self_rating') || get(row, 'self rating');
    // Promotion_Rec: promotion decision (Yes/No) — can be bulk-imported from HR file
    const rawPromo = get(row, 'promotion_rec') || get(row, 'promotion rec') || get(row, 'promotion');
    const promoRtg = rawPromo ? (rawPromo.toLowerCase().startsWith('y') ? 'Yes' : rawPromo.toLowerCase().startsWith('n') ? 'No' : '') : '';
    // Historical / context fields
    const oct25Rtg     = get(row, 'oct_25_rating')  || get(row, 'oct 25 rating');
    const apr25Rtg     = get(row, 'apr_25_rating')  || get(row, 'apr 25 rating');
    const lastPromo    = get(row, 'last_promotion') || get(row, 'last promotion');
    const meScore      = get(row, 'me_score')       || get(row, 'me score');
    const npsScore     = get(row, 'nps_score')      || get(row, 'nps score');

    if (!band)     warnings.push(`Row ${lineNo} (${empId}): Band/Level is empty (optional but recommended).`);
    if (!location) warnings.push(`Row ${lineNo} (${empId}): Location is empty (optional but recommended).`);
    if (empEmail && !isValidEmail(empEmail)) {
      warnings.push(`Row ${lineNo} (${empId}): Employee Email "${empEmail}" does not look valid.`);
    }

    records.push({
      'employee id':    empId,
      'name':           toTitleCase(name),
      'department':     toTitleCase(dept),
      'team':           toTitleCase(team),
      'designation':    toTitleCase(desig),
      'band':           band,
      'location':       toTitleCase(location),
      'employee email': empEmail,
      'manager email':  mgrEmail,
      'manager name':   toTitleCase(mgrName),
      'start date':     startDate,
      'manager_rating': mgrRtg,
      'self_rating':    selfRtg,
      'promotion_rec':  promoRtg,
      'oct_25_rating':  oct25Rtg,
      'apr_25_rating':  apr25Rtg,
      'last_promotion': lastPromo,
      'me_score':       meScore,
      'nps_score':      npsScore
    });
  });

  return { records, rowErrors, warnings, skipped };
}

/**
 * In Employee_Master_Raw, mark any ACTIVE rows whose Employee ID
 * appears in the newIds set as SUPERSEDED.
 * Returns the count of rows marked.
 */
function _markSuperseded(masterSheet, newIds) {
  if (masterSheet.getLastRow() < 2) return 0;

  const data    = masterSheet.getDataRange().getValues();
  const headers = data[0];
  const empIdCol    = headers.indexOf('Employee ID');
  const statusCol   = headers.indexOf('Row_Status');

  if (empIdCol === -1 || statusCol === -1) return 0;

  let count = 0;
  const updates = [];

  for (let r = 1; r < data.length; r++) {
    const empId = String(data[r][empIdCol]).trim();
    const status = String(data[r][statusCol]).trim().toUpperCase();
    if (newIds.has(empId) && status === 'ACTIVE') {
      updates.push({ row: r + 1, col: statusCol + 1 });
      count++;
    }
  }

  // Batch update status cells
  updates.forEach(u => {
    masterSheet.getRange(u.row, u.col).setValue('SUPERSEDED');
  });

  return count;
}

/**
 * Append new records to Employee_Master_Raw as ACTIVE rows.
 * Always ensures the header row matches the current MASTER_HEADERS schema
 * so column-position lookups in _refreshEmployeesSheet stay correct.
 */
function _appendToMaster(masterSheet, records, batchLabel, importTs) {
  if (records.length === 0) return;

  // Keep header row in sync with MASTER_HEADERS (handles schema migrations
  // where a new column was added after the sheet was first created).
  masterSheet.getRange(1, 1, 1, MASTER_HEADERS.length).setValues([MASTER_HEADERS]);

  const rows = records.map(rec => [
    rec['employee id'],
    rec['name'],
    rec['department'],
    rec['team'] || '',
    rec['designation'],
    rec['band'],
    rec['location'],
    rec['employee email'] || '',
    rec['manager email'],
    rec['manager name'],
    rec['start date'],
    rec['self_rating'],
    rec['manager_rating'],
    rec['promotion_rec'] || '',
    rec['oct_25_rating'] || '',
    rec['apr_25_rating'] || '',
    rec['last_promotion'] || '',
    rec['me_score'] || '',
    rec['nps_score'] || '',
    importTs,
    batchLabel,
    'ACTIVE'
  ]);

  const startRow = masterSheet.getLastRow() + 1;
  masterSheet
    .getRange(startRow, 1, rows.length, MASTER_HEADERS.length)
    .setValues(rows);
}

/**
 * Rebuild the Employees sheet from ACTIVE rows in Employee_Master_Raw.
 * Employees always shows only the latest, non-superseded records.
 */
function _refreshEmployeesSheet(ss, masterSheet) {
  const empSheet = ss.getSheetByName(SHEETS.EMPLOYEES);
  if (!empSheet) return;

  if (masterSheet.getLastRow() < 2) return;

  const data    = masterSheet.getDataRange().getValues();
  const headers = data[0];

  const empIdIdx  = headers.indexOf('Employee ID');
  const statusIdx = headers.indexOf('Row_Status');

  // Filter ACTIVE rows only
  const activeRows = data.slice(1).filter(row =>
    String(row[statusIdx] || '').toUpperCase() === 'ACTIVE'
  );

  // Map to Employees columns
  const empColMap = {};
  EMPLOYEES_HEADERS.forEach(h => {
    const idx = headers.indexOf(h);
    empColMap[h] = idx;
  });

  const outRows = activeRows.map(row =>
    EMPLOYEES_HEADERS.map(h => {
      const idx = empColMap[h];
      return idx !== -1 ? row[idx] : '';
    })
  );

  // Clear and rewrite
  empSheet.clearContents();
  empSheet.getRange(1, 1, 1, EMPLOYEES_HEADERS.length)
    .setValues([EMPLOYEES_HEADERS])
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerFg)
    .setFontWeight('bold');

  if (outRows.length > 0) {
    empSheet.getRange(2, 1, outRows.length, EMPLOYEES_HEADERS.length)
      .setValues(outRows);

    // Alternate row shading
    for (let r = 0; r < outRows.length; r++) {
      if (r % 2 === 1) {
        empSheet.getRange(r + 2, 1, 1, EMPLOYEES_HEADERS.length)
          .setBackground(COLOURS.altRow);
      }
    }
  }
}

/**
 * Add rows to the Ratings sheet for employees not already present.
 * Existing rows are never overwritten.
 * Returns count of new rows added.
 */
function _initRatingsRows(ss, records) {
  const ratingsSheet = ss.getSheetByName(SHEETS.RATINGS);
  if (!ratingsSheet) return { added: 0, updated: 0 };

  // Read full Ratings sheet to build empId → sheet row number map
  const existingMap = {};   // empId → 1-based sheet row number
  let updatedCount  = 0;
  if (ratingsSheet.getLastRow() > 2) {
    const data      = ratingsSheet.getDataRange().getValues();
    const colHdr    = data[1];   // row 2 = column headers
    const empIdCol  = colHdr.indexOf('EmpID');
    for (let r = 2; r < data.length; r++) {
      const id = String(data[r][empIdCol] || '').trim();
      if (id) existingMap[id] = r + 1;   // convert to 1-based
    }

    // ── Update Manager_Rating/Self_Rating + demographic fields for existing employees ──
    // Look for renamed column first; fall back to legacy HRIS_Rating for sheets not yet migrated
    const mgrRatingCol  = colHdr.indexOf('Manager_Rating') !== -1
      ? colHdr.indexOf('Manager_Rating') : colHdr.indexOf('HRIS_Rating');
    const selfRatingCol  = colHdr.indexOf('Self_Rating');
    const promoRecCol    = colHdr.indexOf('Promotion_Rec');
    const oct25Col       = colHdr.indexOf('Oct_25_Rating');
    const apr25Col       = colHdr.indexOf('Apr_25_Rating');
    const lastPromoCol   = colHdr.indexOf('Last_Promotion');
    const meScoreCol     = colHdr.indexOf('ME_Score');
    const npsScoreCol    = colHdr.indexOf('NPS_Score');
    const nameCol  = colHdr.indexOf('Name');
    const deptCol  = colHdr.indexOf('Department');
    const teamCol  = colHdr.indexOf('Team');
    const bandCol  = colHdr.indexOf('Band');
    const desigCol = colHdr.indexOf('Designation');
    const locCol   = colHdr.indexOf('Location');
    const mgrNCol  = colHdr.indexOf('Manager Name');
    const mgrECol  = colHdr.indexOf('Manager Email');

    records.forEach(rec => {
      const rowNum = existingMap[rec['employee id']];
      if (!rowNum) return;
      updatedCount++;

      // Always refresh demographic fields from the latest import
      if (nameCol  !== -1) ratingsSheet.getRange(rowNum, nameCol  + 1).setValue(rec['name']);
      if (deptCol  !== -1) ratingsSheet.getRange(rowNum, deptCol  + 1).setValue(rec['department']);
      if (teamCol  !== -1) ratingsSheet.getRange(rowNum, teamCol  + 1).setValue(rec['team'] || '');
      if (bandCol  !== -1) ratingsSheet.getRange(rowNum, bandCol  + 1).setValue(rec['band']);
      if (desigCol !== -1) ratingsSheet.getRange(rowNum, desigCol + 1).setValue(rec['designation']);
      if (locCol   !== -1) ratingsSheet.getRange(rowNum, locCol   + 1).setValue(rec['location']);
      if (mgrNCol  !== -1) ratingsSheet.getRange(rowNum, mgrNCol  + 1).setValue(rec['manager name']);
      if (mgrECol  !== -1) ratingsSheet.getRange(rowNum, mgrECol  + 1).setValue(rec['manager email']);

      // Update optional fields only if the import has a non-empty value
      if (mgrRatingCol !== -1 && rec['manager_rating'])  ratingsSheet.getRange(rowNum, mgrRatingCol + 1).setValue(rec['manager_rating']);
      if (selfRatingCol !== -1 && rec['self_rating'])    ratingsSheet.getRange(rowNum, selfRatingCol + 1).setValue(rec['self_rating']);
      if (promoRecCol !== -1 && rec['promotion_rec'])    ratingsSheet.getRange(rowNum, promoRecCol + 1).setValue(rec['promotion_rec']);
      if (oct25Col !== -1 && rec['oct_25_rating'])       ratingsSheet.getRange(rowNum, oct25Col + 1).setValue(rec['oct_25_rating']);
      if (apr25Col !== -1 && rec['apr_25_rating'])       ratingsSheet.getRange(rowNum, apr25Col + 1).setValue(rec['apr_25_rating']);
      if (lastPromoCol !== -1 && rec['last_promotion'])  ratingsSheet.getRange(rowNum, lastPromoCol + 1).setValue(rec['last_promotion']);
      if (meScoreCol !== -1 && rec['me_score'])          ratingsSheet.getRange(rowNum, meScoreCol + 1).setValue(rec['me_score']);
      if (npsScoreCol !== -1 && rec['nps_score'])        ratingsSheet.getRange(rowNum, npsScoreCol + 1).setValue(rec['nps_score']);
    });
  }

  // ── Append rows for new employees ──
  const newRows = records
    .filter(rec => !existingMap[rec['employee id']])
    .map(rec => {
      const row = new Array(RATINGS_HEADERS.length).fill('');
      row[RATINGS_HEADERS.indexOf('EmpID')]          = rec['employee id'];
      row[RATINGS_HEADERS.indexOf('Name')]           = rec['name'];
      row[RATINGS_HEADERS.indexOf('Department')]     = rec['department'];
      row[RATINGS_HEADERS.indexOf('Team')]           = rec['team'] || '';
      row[RATINGS_HEADERS.indexOf('Band')]           = rec['band'];
      row[RATINGS_HEADERS.indexOf('Designation')]    = rec['designation'];
      row[RATINGS_HEADERS.indexOf('Location')]       = rec['location'];
      row[RATINGS_HEADERS.indexOf('Manager Name')]   = rec['manager name'];
      row[RATINGS_HEADERS.indexOf('Manager Email')]  = rec['manager email'];
      row[RATINGS_HEADERS.indexOf('Manager_Rating')] = rec['manager_rating'];
      row[RATINGS_HEADERS.indexOf('Self_Rating')]    = rec['self_rating'];
      row[RATINGS_HEADERS.indexOf('Promotion_Rec')]  = rec['promotion_rec'] || '';
      row[RATINGS_HEADERS.indexOf('Oct_25_Rating')]  = rec['oct_25_rating'] || '';
      row[RATINGS_HEADERS.indexOf('Apr_25_Rating')]  = rec['apr_25_rating'] || '';
      row[RATINGS_HEADERS.indexOf('Last_Promotion')] = rec['last_promotion'] || '';
      row[RATINGS_HEADERS.indexOf('ME_Score')]       = rec['me_score'] || '';
      row[RATINGS_HEADERS.indexOf('NPS_Score')]      = rec['nps_score'] || '';
      return row;
    });

  if (newRows.length === 0) return { added: 0, updated: updatedCount };

  const startRow = Math.max(ratingsSheet.getLastRow() + 1, 3);
  ratingsSheet
    .getRange(startRow, 1, newRows.length, RATINGS_HEADERS.length)
    .setValues(newRows);

  // Apply alternating row colours for readability
  for (let r = 0; r < newRows.length; r++) {
    const actualRow = startRow + r;
    if (actualRow % 2 === 0) {
      ratingsSheet.getRange(actualRow, 1, 1, RATINGS_HEADERS.length)
        .setBackground(COLOURS.altRow);
    }
  }

  return { added: newRows.length, updated: updatedCount };
}

/**
 * Refresh the Active_Designations block in the Config sheet.
 * Reads unique designations from ACTIVE rows in Employee_Master_Raw.
 */
function _updateActiveDesignations(ss, masterSheet) {
  const configSheet = ss.getSheetByName(SHEETS.CONFIG);
  if (!configSheet || masterSheet.getLastRow() < 2) return;

  const data      = masterSheet.getDataRange().getValues();
  const headers   = data[0];
  const desigIdx  = headers.indexOf('Designation');
  const statusIdx = headers.indexOf('Row_Status');

  // Count designations among ACTIVE rows
  const counts = {};
  data.slice(1).forEach(row => {
    if (String(row[statusIdx] || '').toUpperCase() !== 'ACTIVE') return;
    const d = String(row[desigIdx] || '').trim();
    if (d) counts[d] = (counts[d] || 0) + 1;
  });

  const sorted = Object.entries(counts)
    .sort((a, b) => b[1] - a[1])   // descending by count
    .map(([d, c]) => [d, c, formatDate(new Date())]);

  // Find the Active_Designations section in Config
  const configData = configSheet.getDataRange().getValues();
  let sectionRow = -1;
  for (let i = 0; i < configData.length; i++) {
    if (String(configData[i][0]).toUpperCase().includes('ACTIVE DESIGNATIONS')) {
      sectionRow = i + 1; // 1-based, move past the section header
      break;
    }
  }
  if (sectionRow === -1) return;

  // Clear 2 rows below section header and rewrite
  const writeStart = sectionRow + 2; // skip section header + column labels row
  // Clear old data (up to 100 rows to be safe)
  configSheet.getRange(writeStart, 1, 100, 3).clearContent();

  if (sorted.length > 0) {
    configSheet.getRange(writeStart, 1, sorted.length, 3).setValues(sorted);
  }
}
