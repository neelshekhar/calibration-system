// ─────────────────────────────────────────────────────────────
//  L1Workflow.gs  –  Rating submission, distribution, invite emails
//  Phase 3: L1 Workflow
//  (Extended in Phase 4 for L2/L3 specifics)
// ─────────────────────────────────────────────────────────────

// ── Open the rating submission modal ─────────────────────────

function openRatingSubmission() {
  _openWebApp('sr', '⚖️ Submit Calibration Ratings');
}

// ─────────────────────────────────────────────────────────────
//  Called from RatingForm.html on load + on manager filter change
//  selectedManagerEmails: string[] (only used for HR_BP/HR_Admin)
// ─────────────────────────────────────────────────────────────

// scope:           'direct' (depth 1 only) | 'all' (full subtree per role depth)
// emulateAs:       email string — HR_Admin only; simulate another user's view
// skipManagerData: bool — if true, skip building allManagers/allPanelists
//                  (client already has them from getWebAppSession boot call)
function getSidebarData(selectedManagerEmails, scope, emulateAs, skipManagerData) {
  const callerEmail = Session.getActiveUser().getEmail().toLowerCase().trim();

  // ── Read Access_Control ONCE ──────────────────────────────
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const acSheet = ss.getSheetByName(SHEETS.ACCESS_CONTROL);
  if (!acSheet) return { error: 'Access_Control sheet not found.' };
  const acData = acSheet.getDataRange().getValues();

  // ── Read Employees ONCE (used for manager list + BFS) ─────
  const allRows = cachedSheetToObjects(SHEETS.EMPLOYEES);

  let callerRole = _getRoleFromACData(callerEmail, acData);
  // Fallback: anyone who appears as Manager Email in Employees is a Manager
  if (!callerRole) {
    const isManager = allRows.some(emp => normaliseEmail(emp['Manager Email'] || '') === callerEmail);
    if (isManager) callerRole = 'Manager';
  }
  if (!callerRole) {
    return { error: `Not authorised. ${callerEmail} is not in the Access_Control list.` };
  }

  // ── Build allPanelists — only on first load; skipped when client already has it ──
  let allPanelists = [];
  if (callerRole === 'HR_Admin' && !skipManagerData) {
    const acRoleMap = _buildACEmailRoleMap(acData);
    const mgrMap = new Map();
    allRows.forEach(emp => {
      const me = normaliseEmail(emp['Manager Email'] || '');
      const mn = String(emp['Manager Name'] || '').trim();
      if (me && isValidEmail(me) && !mgrMap.has(me)) mgrMap.set(me, mn || me);
    });
    allPanelists = Array.from(mgrMap.entries()).map(([em, name]) => ({
      email: em,
      name,
      role: acRoleMap[em] || 'Manager'
    })).sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email));
  }

  // ── Emulation ─────────────────────────────────────────────
  let email     = callerEmail;
  let role      = callerRole;
  let emulating = false;

  if (emulateAs && callerRole === 'HR_Admin') {
    const targetEmail = String(emulateAs).toLowerCase().trim();
    // If not registered in AC, treat as Manager (they're a line manager)
    const targetRole = _getRoleFromACData(targetEmail, acData) || 'Manager';
    email = targetEmail; role = targetRole; emulating = true;
  }

  const isHR = (role === 'HR_BP' || role === 'HR_Admin');

  // ── Scope: compute employee list ──────────────────────────
  let employees;
  let allManagers = [];

  if (isHR && !emulating) {
    // Build allManagers only if client doesn't already have it from boot
    if (!skipManagerData) {
      const mgrSeen = new Map();
      allRows.forEach(emp => {
        const me = normaliseEmail(emp['Manager Email'] || '');
        if (me && !mgrSeen.has(me)) mgrSeen.set(me, emp['Manager Name'] || me);
      });
      allManagers = Array.from(mgrSeen.entries())
        .map(([e, n]) => ({ email: e, name: n }))
        .sort((a, b) => a.name.localeCompare(b.name));
    }

    if (selectedManagerEmails && selectedManagerEmails.length > 0) {
      const mgrSet = new Set(selectedManagerEmails.map(normaliseEmail));
      employees = allRows.filter(e => mgrSet.has(normaliseEmail(e['Manager Email'] || '')));
    } else {
      // No manager selected — return empty (skip Ratings read)
      employees = [];
    }
  } else {
    // L1/L2/L3 or emulating any manager — BFS from their email
    const mgrIdx = _buildManagerIndex(allRows);
    // When emulating, always use full depth for 'all' scope —
    // the emulated person may be a line manager with deep hierarchies
    const depth = (scope === 'all') ? 99 : 1;
    employees   = _getSubtreeFromIndex(email, depth, mgrIdx);
  }

  // ── Config ────────────────────────────────────────────────
  const cycleStatus = getConfigValue('Cycle_Status') || 'SETUP';

  if (!employees || employees.length === 0) {
    return {
      role, email, employees: [], ratings: {},
      distribution: _emptyDistribution(),
      allManagers, allPanelists,
      targets:     DEFAULT_TARGETS,
      cycleStatus,
      emulating, emulateEmail: emulating ? email : null, emulateRole: emulating ? role : null,
      callerRole, error: null
    };
  }

  // ── Ratings ───────────────────────────────────────────────
  const empIds       = employees.map(e => String(e['Employee ID']).trim());
  const ratings      = _getRatingsMap(empIds);
  const distribution = _computeDistribution(empIds, ratings);

  return {
    role, email, employees, ratings, distribution,
    allManagers, allPanelists,
    targets:      DEFAULT_TARGETS,
    cycleStatus,
    ratingCodes:  RATING_CODES,
    ratingLabels: RATING_LABELS,
    emulating,
    emulateEmail: emulating ? email : null,
    emulateRole:  emulating ? role  : null,
    callerRole,
    error:        null
  };
}

// ─────────────────────────────────────────────────────────────
//  Submit an array of ratings from the modal
//  submissions: [{ empId, rating }]
//  Returns:     { success, saved, skipped, errors, distribution }
// ─────────────────────────────────────────────────────────────

function submitRatings(submissions, emulateAs) {
  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  const role  = getCurrentUserRole();

  if (!role) return { success: false, error: 'Not authorised.' };

  // Decide which calibration level to write
  const level = _levelForRole(role);   // 'L1' | 'L2' | 'L3' | 'HR_BP'  — used for phase gating

  // When HR_Admin is emulating, write to the emulated manager's column instead
  let writeLevel = level;
  if (emulateAs && role === 'HR_Admin') {
    const acSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCESS_CONTROL);
    if (acSheet) {
      const acData  = acSheet.getDataRange().getValues();
      const emRole  = _getRoleFromACData(String(emulateAs).toLowerCase().trim(), acData) || 'Manager';
      writeLevel = _levelForRole(emRole);
    } else {
      writeLevel = 'L1';
    }
  }

  // Phase gating — HR_BP/HR_Admin (level==='HR_BP') bypass; everyone else gated
  if (level !== 'HR_BP') {
    const cycleStatus = getConfigValue('Cycle_Status') || 'SETUP';
    if (cycleStatus === 'SETUP') {
      return { success: false, error: 'Calibration has not started yet. The cycle is still in SETUP. Contact HR Admin to open the cycle.' };
    }
    if (cycleStatus === 'LOCKED') {
      return { success: false, error: 'Ratings are locked. No further changes are allowed. Contact HR BP if a correction is needed.' };
    }
  }

  const ss           = SpreadsheetApp.getActiveSpreadsheet();
  const ratingsSheet = ss.getSheetByName(SHEETS.RATINGS);
  if (!ratingsSheet) return { success: false, error: 'Ratings sheet not found.' };

  // Add any missing columns (schema migration — e.g. Promotion_Rec, HR_BP_Rating)
  _ensureRatingsColumns(ratingsSheet);

  // Read full Ratings sheet once (batch)
  const data    = ratingsSheet.getDataRange().getValues();
  const colHdr  = data[1];   // Row 2 = column names (Row 1 = group labels)
  const empIdC  = colHdr.indexOf('EmpID');

  // Build empId → row-index map
  const rowMap = {};
  for (let r = 2; r < data.length; r++) {
    const id = String(data[r][empIdC] || '').trim();
    if (id) rowMap[id] = r;
  }

  // ── Hierarchy-based blocking ──────────────────────────────
  // For manager (L1) submissions: prevent a lower manager from overriding
  // a more senior manager who already submitted for the same employee.
  // HR_Admin emulating is trusted and bypasses this check.
  let empEmailToMgr = null;  // employeeEmail → managerEmail
  let empIdToInfo   = null;  // empId → { mgrEmail }

  if (writeLevel === 'L1' && role !== 'HR_Admin' && role !== 'HR_BP') {
    const allEmpRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
    empEmailToMgr = {};
    empIdToInfo   = {};
    allEmpRows.forEach(r => {
      const ee = normaliseEmail(r['Employee Email'] || '');
      const me = normaliseEmail(r['Manager Email'] || '');
      const id = String(r['Employee ID'] || '').trim();
      if (ee) empEmailToMgr[ee] = me;
      if (id) empIdToInfo[id]   = { mgrEmail: me };
    });
  }

  const saved   = [];
  const skipped = [];
  const errors  = [];

  submissions.forEach(sub => {
    const { empId, rating, promotion, notes: subNotes } = sub;

    // Must have at least one of rating or promotion
    if (!rating && (promotion === undefined || promotion === null || promotion === '')) return;

    // Validate rating if provided
    if (rating && !RATING_CODES.includes(rating)) {
      errors.push(`${empId}: invalid rating code "${rating}"`);
      return;
    }

    if (rowMap[empId] === undefined) {
      errors.push(`${empId}: not found in Ratings sheet`);
      return;
    }

    const rowIdx  = rowMap[empId];   // 0-based
    const rowNum  = rowIdx + 1;      // 1-based for Sheets API
    const rowData = data[rowIdx];

    // Locked check (L3_Locked = TRUE blocks everyone except HR_BP/HR_Admin)
    const lockedC = colHdr.indexOf('L3_Locked');
    if (lockedC !== -1 && rowData[lockedC] === true) {
      if (role !== 'HR_BP' && role !== 'HR_Admin') {
        skipped.push(`${empId}: rating is locked (L3)`);
        return;
      }
    }

    // Hierarchy block: a more senior manager's submission cannot be overridden by a junior manager
    if (writeLevel === 'L1' && empIdToInfo && empEmailToMgr) {
      const l1SubC       = colHdr.indexOf('L1_Submitter');
      const prevSubmitter = l1SubC !== -1 ? normaliseEmail(String(rowData[l1SubC] || '')) : '';
      if (prevSubmitter && prevSubmitter !== email) {
        const info  = empIdToInfo[empId] || {};
        const chain = _buildManagerChain(info.mgrEmail, empEmailToMgr);
        const myIdx   = chain.indexOf(email);
        const prevIdx = chain.indexOf(prevSubmitter);
        // prevSubmitter is higher in the chain (farther from employee) → block
        if (myIdx !== -1 && prevIdx !== -1 && prevIdx > myIdx) {
          skipped.push(`${empId}: a more senior manager (${prevSubmitter}) has already submitted. Ask them or HR to make any corrections.`);
          return;
        }
      }
    }

    const ts        = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    const empName   = String(rowData[colHdr.indexOf('Name')]        || '');
    const desig     = String(rowData[colHdr.indexOf('Designation')] || '');
    const parts = [];
    if (emulateAs) parts.push('Emulating: ' + emulateAs);
    if (subNotes)  parts.push(subNotes);
    const auditNote = parts.join(' | ');

    // ── Write rating if provided ──────────────────────────────
    if (rating) {
      const oldRating = _currentFinalRating(rowData, colHdr);
      _writeRatingCols(ratingsSheet, rowNum, colHdr, writeLevel, rating, email, ts, rowData);

      // Recalculate Final_Rating in memory then write
      const newFinal = _computeFinal(rowData, colHdr, writeLevel, rating, ts);
      const finalC   = colHdr.indexOf('Final_Rating');
      if (finalC !== -1) ratingsSheet.getRange(rowNum, finalC + 1).setValue(newFinal);

      appendAuditLog(email, role, empId, empName, desig, writeLevel, oldRating, rating, auditNote);
    }

    // ── Write promotion recommendation if provided ────────────
    if (promotion) {
      const promoC    = colHdr.indexOf('Promotion_Rec');
      const promoSubC = colHdr.indexOf('Promotion_Submitter');
      const promoTsC  = colHdr.indexOf('Promotion_Timestamp');
      const oldPromo  = promoC !== -1 ? String(rowData[promoC] || '') : '';
      if (promoC    !== -1) ratingsSheet.getRange(rowNum, promoC    + 1).setValue(promotion);
      if (promoSubC !== -1) ratingsSheet.getRange(rowNum, promoSubC + 1).setValue(email);
      if (promoTsC  !== -1) ratingsSheet.getRange(rowNum, promoTsC  + 1).setValue(ts);
      appendAuditLog(email, role, empId, empName, desig, 'PROMOTION', oldPromo, promotion, auditNote);
    }

    saved.push(empId);
  });

  // Invalidate ratings cache so next read is fresh
  if (saved.length > 0) invalidateRatingsCache();

  // Return refreshed distribution for the same employee set
  const allIds = submissions.map(s => s.empId);
  const updatedRatings = _getRatingsMap(allIds);
  const distribution   = _computeDistribution(allIds, updatedRatings);

  return { success: true, saved, skipped, errors, distribution };
}

// ─────────────────────────────────────────────────────────────
//  Send invite emails to all L1 panelists
// ─────────────────────────────────────────────────────────────

// ─────────────────────────────────────────────────────────────
//  getEmpAuditLog(empId)
//  Returns the audit trail for a single employee (all changes
//  to their rating and promotion recommendation).
//  Accessible by anyone with a valid role.
// ─────────────────────────────────────────────────────────────

function getEmpAuditLog(empId) {
  const role = getCurrentUserRole();
  if (!role) return { error: 'Not authorised.' };

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.AUDIT_LOG);
  if (!sheet || sheet.getLastRow() < 2) return { entries: [] };

  const data    = sheet.getDataRange().getValues();
  const hdr     = data[0];
  const empIdC  = hdr.indexOf('Employee ID');
  if (empIdC === -1) return { entries: [] };

  const tsC      = hdr.indexOf('Timestamp');
  const editorC  = hdr.indexOf('Editor Email');
  const roleC    = hdr.indexOf('Editor Role');
  const levelC   = hdr.indexOf('Level');
  const oldC     = hdr.indexOf('Old Rating');
  const newC     = hdr.indexOf('New Rating');
  const notesC   = hdr.indexOf('Notes');
  const empNameC = hdr.indexOf('Employee Name');

  const target  = String(empId).trim();
  const entries = [];
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][empIdC] || '').trim() !== target) continue;
    const rawTs = data[r][tsC];
    const tsStr = rawTs instanceof Date
      ? Utilities.formatDate(rawTs, 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss')
      : String(rawTs || '');
    entries.push({
      timestamp:  tsStr,
      editor:     String(data[r][editorC]  || ''),
      editorRole: String(data[r][roleC]    || ''),
      level:      String(data[r][levelC]   || ''),
      oldVal:     String(data[r][oldC]     || ''),
      newVal:     String(data[r][newC]     || ''),
      notes:      String(data[r][notesC]   || ''),
      empName:    String(data[r][empNameC] || '')
    });
  }
  entries.reverse();  // Most recent first
  return { empId: target, entries };
}

function sendL1InviteEmails() {
  const ui = SpreadsheetApp.getUi();

  const confirm = ui.alert(
    '📧 Send L1 Invite Emails',
    'This will email every L1 panelist their personalised instructions and a link to this spreadsheet.\n\nContinue?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const ss          = SpreadsheetApp.getActiveSpreadsheet();
  const ssUrl       = ss.getUrl();
  const cycleName   = getConfigValue('Cycle_Name') || 'Annual Calibration';
  const l1Close     = getConfigValue('L1_Close')   || 'TBD';

  // Get L1 panelists from Access_Control
  const acSheet = ss.getSheetByName(SHEETS.ACCESS_CONTROL);
  if (!acSheet) { ui.alert('Access_Control sheet not found.'); return; }

  const acData    = acSheet.getDataRange().getValues();
  const acHeaders = acData[1];   // Row 2 = column headers
  const l1Col     = acHeaders.indexOf('L1_Panelists');
  if (l1Col === -1) { ui.alert('L1_Panelists column not found in Access_Control.'); return; }

  const l1Emails = acData.slice(2)
    .map(row => String(row[l1Col] || '').trim().toLowerCase())
    .filter(e => isValidEmail(e));

  if (l1Emails.length === 0) {
    ui.alert('No valid L1 panelist emails found in Access_Control.');
    return;
  }

  let sent = 0, failed = 0;

  l1Emails.forEach(managerEmail => {
    const reports = getDirectReports(managerEmail);
    const count   = reports.length;

    const subject = `[Action Required] ${cycleName} — Submit Your Team Ratings`;
    const body    = `Hi,

You have been assigned as an L1 calibration panelist for the ${cycleName} cycle.

Please submit ratings for your ${count} direct report(s) by ${l1Close}.

Steps:
1. Open the calibration spreadsheet: ${ssUrl}
2. Click "⚖️ Calibration Tools" in the menu bar
3. Select "Submit Ratings" to open the rating panel
4. Rate each of your direct reports and click Submit

Rating scale:
  OP  — Outstanding Performer
  EE  — Exceeds Expectations
  ME  — Meets Expectations
  MSE — Meets Some Expectations
  DNME — Does Not Meet Expectations

If you have any questions, contact your HR BP.

This is an automated message from the Calibration System.`;

    try {
      MailApp.sendEmail({ to: managerEmail, subject, body });
      sent++;
    } catch (e) {
      Logger.log(`Failed to email ${managerEmail}: ${e.message}`);
      failed++;
    }
  });

  ui.alert('✅ Emails Sent', `Sent: ${sent}\nFailed: ${failed}\n\nCheck Apps Script logs for any failed addresses.`, ui.ButtonSet.OK);
}

// ─────────────────────────────────────────────────────────────
//  Internal helpers
// ─────────────────────────────────────────────────────────────

/**
 * Ensures the Ratings sheet (row 2 = column headers) has all columns in RATINGS_HEADERS.
 * Appends any missing columns to the end. Handles schema migrations transparently.
 */
function _ensureRatingsColumns(ratingsSheet) {
  if (ratingsSheet.getLastRow() < 2) return;
  const lastCol  = ratingsSheet.getLastColumn();
  const hdrRow   = ratingsSheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const existing = new Set(hdrRow.map(h => String(h).trim()).filter(Boolean));
  const toAdd    = RATINGS_HEADERS.filter(h => h && !existing.has(h));
  if (toAdd.length === 0) return;
  ratingsSheet.getRange(2, lastCol + 1, 1, toAdd.length).setValues([toAdd]);
}

/** Which Ratings column prefix to use for a given role. */
function _levelForRole(role) {
  if (role === 'HR_BP' || role === 'HR_Admin') return 'HR_BP';
  return 'L1';  // All Manager-role users write to L1_Rating
}

/**
 * Reads the Ratings sheet and returns a map of empId → rating snapshot.
 * { L1_Rating, L2_Rating, L3_Rating, Final_Rating, L3_Locked, L1_Status, L2_Override_Flag }
 */
function _getRatingsMap(empIds) {
  const raw = _getCachedRatingsRaw();
  if (!raw) return {};

  const { colHdr, rows } = raw;
  const idSet = new Set(empIds.map(String));
  const map    = {};

  const cols = ['EmpID','L1_Rating','L1_Status','L1_Submitter','L1_Timestamp',
                 'L2_Rating','L2_Override_Flag','L2_Submitter',
                 'L3_Rating','L3_Locked','L3_Submitter',
                 'HR_BP_Rating','HR_BP_Submitter','HR_BP_Timestamp',
                 'Final_Rating','Manager_Rating','HRIS_Rating','Self_Rating',
                 'Promotion_Rec',
                 'Oct_25_Rating','Apr_25_Rating','Last_Promotion','ME_Score','NPS_Score',
                 'Team'];

  const cIdx = {};
  cols.forEach(c => { cIdx[c] = colHdr.indexOf(c); });

  for (let r = 0; r < rows.length; r++) {
    const id = String(rows[r][cIdx['EmpID']] || '').trim();
    if (!idSet.has(id)) continue;
    const snap = {};
    cols.forEach(c => { snap[c] = cIdx[c] !== -1 ? rows[r][cIdx[c]] : ''; });
    map[id] = snap;
  }
  return map;
}

/** Compute distribution stats for a set of empIds using their ratings map. */
function _computeDistribution(empIds, ratingsMap) {
  const counts = { OP: 0, EE: 0, ME: 0, MSE: 0, DNME: 0, Unrated: 0 };
  const total  = empIds.length;

  empIds.forEach(id => {
    const r = ratingsMap[id];
    const finalRating = r ? String(r['Final_Rating'] || '').trim().toUpperCase() : '';
    if (RATING_CODES.includes(finalRating)) {
      counts[finalRating]++;
    } else {
      counts.Unrated++;
    }
  });

  const rated  = total - counts.Unrated;
  const topCnt = counts.OP + counts.EE;
  const lowCnt = counts.MSE + counts.DNME;

  const pct = (n) => rated > 0 ? Math.round((n / rated) * 100) : 0;

  return {
    total, rated, unrated: counts.Unrated,
    counts,
    pct: {
      OP:   pct(counts.OP),   EE:  pct(counts.EE),
      ME:   pct(counts.ME),   MSE: pct(counts.MSE),
      DNME: pct(counts.DNME),
      Top:  pct(topCnt),  Core: pct(counts.ME),  Low: pct(lowCnt)
    },
    targets: DEFAULT_TARGETS,
    status: {
      Top:  _distStatus(pct(topCnt),  DEFAULT_TARGETS.Top),
      Core: _distStatus(pct(counts.ME), DEFAULT_TARGETS.Core),
      Low:  _distStatus(pct(lowCnt),  DEFAULT_TARGETS.Low)
    }
  };
}

/** Returns 'ok' | 'warn' | 'off' for a given actual vs target %. */
function _distStatus(actual, target) {
  const diff = Math.abs(actual - target);
  if (diff <= 2) return 'ok';
  if (diff <= 5) return 'warn';
  return 'off';
}

function _emptyDistribution() {
  return _computeDistribution([], {});
}

/** Get the current Final_Rating from a row data array. */
function _currentFinalRating(rowData, colHdr) {
  const c = colHdr.indexOf('Final_Rating');
  return c !== -1 ? String(rowData[c] || '') : '';
}

/**
 * Write L1/L2/L3/HR_BP rating columns to the sheet for one employee row.
 * For HR_BP: writes to both HR_BP_Rating and the appropriate level col.
 */
function _writeRatingCols(sheet, rowNum, colHdr, level, rating, email, ts, rowData) {
  const write = (colName, val) => {
    const c = colHdr.indexOf(colName);
    if (c !== -1) sheet.getRange(rowNum, c + 1).setValue(val);
  };

  if (level === 'HR_BP') {
    // HR BP override: write to a dedicated HR_BP_Rating column if it exists,
    // and also set the Final_Rating directly.
    write('HR_BP_Rating',      rating);
    write('HR_BP_Submitter',   email);
    write('HR_BP_Timestamp',   ts);
  } else {
    write(`${level}_Rating`,    rating);
    write(`${level}_Submitter`, email);
    write(`${level}_Timestamp`, ts);

    if (level === 'L1') write('L1_Status', 'Submitted');

    if (level === 'L2') {
      const l1C = colHdr.indexOf('L1_Rating');
      const l1Rating = l1C !== -1 ? rowData[l1C] : '';
      write('L2_Override_Flag', rating !== l1Rating);
    }

    if (level === 'L3') write('L3_Locked', false);  // Lock happens via lockDepartment()
  }
}

/**
 * Compute Final_Rating after a new rating is written.
 *
 * Rule: the MOST RECENTLY SUBMITTED rating wins.
 *   - Manager submissions write to L1_Rating + L1_Timestamp.
 *   - HR submissions write to HR_BP_Rating + HR_BP_Timestamp.
 *   - Whichever has the later timestamp is Final_Rating.
 *   - If only one side has a rating, that side wins.
 *   - HRIS_Rating is the fallback when neither has rated.
 *
 * newTs must be the same format as stored timestamps ('yyyy-MM-dd HH:mm:ss')
 * so that string comparison is lexicographically correct.
 */
function _computeFinal(rowData, colHdr, newLevel, newRating, newTs) {
  const get = (col) => {
    const c = colHdr.indexOf(col);
    return c !== -1 ? String(rowData[c] || '').trim() : '';
  };

  // Apply the new submission in memory
  const l1Rating = newLevel === 'L1'    ? newRating : get('L1_Rating');
  const l1Ts     = newLevel === 'L1'    ? newTs     : get('L1_Timestamp');
  const hrRating = newLevel === 'HR_BP' ? newRating : get('HR_BP_Rating');
  const hrTs     = newLevel === 'HR_BP' ? newTs     : get('HR_BP_Timestamp');
  const hrisRating = get('Manager_Rating') || get('HRIS_Rating');  // backward compat

  // Neither manager nor HR has rated → HRIS baseline (manager's system rating)
  if (!l1Rating && !hrRating) return hrisRating;

  // Only one side has rated → use that side
  if (l1Rating && !hrRating) return l1Rating;
  if (hrRating && !l1Rating) return hrRating;

  // Both have rated → most recent timestamp wins
  // 'yyyy-MM-dd HH:mm:ss' is lexicographically orderable
  return hrTs >= l1Ts ? hrRating : l1Rating;
}

/**
 * Build the ordered manager chain for an employee, from closest (direct) to most senior.
 * Returns [direct_mgr_email, skip_mgr_email, skip2_mgr_email, ...]
 *
 * @param {string} directMgrEmail  The direct manager's email (from employee row)
 * @param {Object} emailToMgr      Map: employeeEmail → their managerEmail
 */
function _buildManagerChain(directMgrEmail, emailToMgr) {
  const chain = [];
  const seen  = new Set();
  let current = directMgrEmail;
  while (current && !seen.has(current)) {
    chain.push(current);
    seen.add(current);
    current = emailToMgr[current] || '';
  }
  return chain;
}
