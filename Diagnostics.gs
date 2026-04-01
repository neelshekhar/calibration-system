// ─────────────────────────────────────────────────────────────
//  Diagnostics.gs  –  Phase 6: System Health Check
//
//  runDiagnostics()    → menu item; shows health report dialog
//  getSystemHealth()   → returns structured health data (called from dialog)
// ─────────────────────────────────────────────────────────────

function runDiagnostics() {
  try {
    const role = getCurrentUserRole();
    if (!role) {
      SpreadsheetApp.getUi().alert('Access Denied', 'You are not in the Access_Control list.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    const html = HtmlService.createHtmlOutputFromFile('DiagnosticsView')
      .setTitle('System Health')
      .setWidth(9999)
      .setHeight(9999);
    SpreadsheetApp.getUi().showModalDialog(html, '🔧 System Health Check');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Error', e.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

// ─────────────────────────────────────────────────────────────
//  Returns a structured health report.
//  Each check: { label, status: 'ok'|'warn'|'error', detail }
// ─────────────────────────────────────────────────────────────

function getSystemHealth() {
  try {
    const ss     = SpreadsheetApp.getActiveSpreadsheet();
    const checks = [];

    // ── 1. Required sheets ─────────────────────────────────────
    const requiredSheets = Object.values(SHEETS);
    const missingSheets  = requiredSheets.filter(name => !ss.getSheetByName(name));
    checks.push({
      label:  'Required sheets',
      status: missingSheets.length === 0 ? 'ok' : 'error',
      detail: missingSheets.length === 0
        ? `All ${requiredSheets.length} sheets present`
        : `Missing: ${missingSheets.join(', ')}`
    });

    // ── 2. Config keys ─────────────────────────────────────────
    const requiredKeys  = ['Cycle_Name','Cycle_Status','L1_Open','L1_Close','L2_Open','L3_Open'];
    const missingKeys   = requiredKeys.filter(k => !getConfigValue(k) && getConfigValue(k) !== 0);
    const cycleStatus   = getConfigValue('Cycle_Status') || 'SETUP';
    const cycleName     = getConfigValue('Cycle_Name')   || '(not set)';
    checks.push({
      label:  'Config keys',
      status: missingKeys.length === 0 ? 'ok' : 'warn',
      detail: missingKeys.length === 0
        ? `Cycle: "${cycleName}" · Status: ${cycleStatus}`
        : `Missing config keys: ${missingKeys.join(', ')}`
    });

    // ── 3. Access Control ──────────────────────────────────────
    const acSheet = ss.getSheetByName(SHEETS.ACCESS_CONTROL);
    if (!acSheet) {
      checks.push({ label: 'Access Control', status: 'error', detail: 'Sheet missing' });
    } else {
      const acData    = acSheet.getDataRange().getValues();
      const acHeaders = acData.length >= 2 ? acData[1].map(h => String(h).trim()) : [];
      const counts    = {};
      ACCESS_LEVELS.forEach(col => {
        const idx = acHeaders.indexOf(col);
        counts[col] = idx === -1 ? 0 : acData.slice(2).filter(row =>
          String(row[idx] || '').trim() !== ''
        ).length;
      });
      const adminCount = counts['HR_Admin'] || 0;
      checks.push({
        label:  'Access Control',
        status: adminCount > 0 ? 'ok' : 'error',
        detail: adminCount === 0
          ? 'No HR Admin configured!'
          : ACCESS_LEVELS.map(col => `${col.replace('_Panelists','')}: ${counts[col]}`).join(' · ')
      });
    }

    // ── 4. Employee data ───────────────────────────────────────
    const empSheet = ss.getSheetByName(SHEETS.EMPLOYEES);
    const empCount = empSheet ? Math.max(0, empSheet.getLastRow() - 1) : 0;
    const rawSheet = ss.getSheetByName(SHEETS.MASTER_RAW);
    const rawCount = rawSheet ? Math.max(0, rawSheet.getLastRow() - 1) : 0;

    checks.push({
      label:  'Employee data',
      status: empCount > 0 ? 'ok' : 'warn',
      detail: empCount === 0
        ? 'No employees imported yet'
        : `${empCount} active employees · ${rawCount} total in master raw`
    });

    // ── 5. Ratings sheet ───────────────────────────────────────
    const ratSheet   = ss.getSheetByName(SHEETS.RATINGS);
    let ratingStatus = { label: 'Ratings sheet', status: 'warn', detail: 'Sheet not found' };

    if (ratSheet && ratSheet.getLastRow() >= 3) {
      const ratData  = ratSheet.getDataRange().getValues();
      const colHdr   = ratData[1];
      const finalC   = colHdr.indexOf('Final_Rating');
      const lockedC  = colHdr.indexOf('L3_Locked');

      let rated   = 0;
      let unrated = 0;
      let locked  = 0;
      const total = ratData.length - 2;

      for (let r = 2; r < ratData.length; r++) {
        const finalRating = finalC !== -1 ? String(ratData[r][finalC] || '').trim() : '';
        if (RATING_CODES.includes(finalRating)) rated++;
        else unrated++;
        if (lockedC !== -1 && (ratData[r][lockedC] === true || ratData[r][lockedC] === 'TRUE')) locked++;
      }

      const pctRated = total > 0 ? Math.round((rated / total) * 100) : 0;
      ratingStatus = {
        label:  'Ratings',
        status: unrated === 0 ? 'ok' : (pctRated >= 50 ? 'warn' : 'error'),
        detail: `${total} employees · ${rated} rated (${pctRated}%) · ${unrated} unrated · ${locked} locked`
      };
    } else if (ratSheet) {
      ratingStatus = { label: 'Ratings', status: 'warn', detail: 'No rating rows yet (import employees first)' };
    }
    checks.push(ratingStatus);

    // ── 6. Distribution (Top/Core/Low) ─────────────────────────
    let distStatus = { label: 'Distribution', status: 'ok', detail: 'No rated employees yet' };
    try {
      const allEmps = getAllActiveEmployees();
      if (allEmps.length > 0) {
        const empIds  = allEmps.map(e => String(e['Employee ID']).trim());
        const rMap    = _getRatingsMap(empIds);
        const dist    = _computeDistribution(empIds, rMap);
        const { pct, status } = dist;
        const overall = Object.values(status).every(s => s === 'ok') ? 'ok'
                      : Object.values(status).some(s => s === 'off') ? 'warn' : 'warn';
        distStatus = {
          label:  'Distribution (company-wide)',
          status: overall,
          detail: `Top: ${pct.Top}% (target ${DEFAULT_TARGETS.Top}%) · Core: ${pct.Core}% (target ${DEFAULT_TARGETS.Core}%) · Low: ${pct.Low}% (target ${DEFAULT_TARGETS.Low}%)`
        };
      }
    } catch (e) {
      distStatus = { label: 'Distribution', status: 'warn', detail: `Could not compute: ${e.message}` };
    }
    checks.push(distStatus);

    // ── 7. Audit log ───────────────────────────────────────────
    const auditSheet = ss.getSheetByName(SHEETS.AUDIT_LOG);
    const auditRows  = auditSheet ? Math.max(0, auditSheet.getLastRow() - 1) : 0;
    checks.push({
      label:  'Audit log',
      status: 'ok',
      detail: `${auditRows} entries recorded`
    });

    // ── Summary ────────────────────────────────────────────────
    const errors = checks.filter(c => c.status === 'error').length;
    const warns  = checks.filter(c => c.status === 'warn').length;

    return {
      checks,
      summary: { errors, warns, ok: checks.length - errors - warns },
      cycleName,
      cycleStatus,
      checkedAt: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a')
    };
  } catch (e) {
    return { error: e.message };
  }
}
