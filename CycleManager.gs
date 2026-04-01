// ─────────────────────────────────────────────────────────────
//  CycleManager.gs  –  Cycle phase management + submission tracking
// ─────────────────────────────────────────────────────────────

// ── Open the cycle manager modal ─────────────────────────────

function openCycleManager() {
  const role = getCurrentUserRole();
  if (!role || (role !== 'HR_Admin' && role !== 'HR_BP')) {
    SpreadsheetApp.getUi().alert('Only HR Admins and HR BPs can access the Cycle Manager.');
    return;
  }
  const html = HtmlService.createHtmlOutputFromFile('CycleView')
    .setTitle('Cycle Manager')
    .setWidth(9999)
    .setHeight(9999);
  SpreadsheetApp.getUi().showModalDialog(html, '🎛️ Calibration Cycle Manager');
}

// ─────────────────────────────────────────────────────────────
//  getCycleManagerData()
//  Returns phase state, cycle stats, submission status.
//  Called on CycleManager modal boot.
// ─────────────────────────────────────────────────────────────

function getCycleManagerData() {
  const role = getCurrentUserRole();
  if (!role || (role !== 'HR_Admin' && role !== 'HR_BP')) {
    return { error: 'Not authorised.' };
  }

  const cfg         = getConfigValues(['Cycle_Name', 'Cycle_Status', 'Rating_Deadline']);
  const cycleName   = cfg['Cycle_Name']      || 'Calibration';
  const cycleStatus = cfg['Cycle_Status']    || 'SETUP';
  const deadline    = cfg['Rating_Deadline'] || '';

  const allEmps = getAllActiveEmployees();
  const empIds  = allEmps.map(e => String(e['Employee ID']).trim());
  const rMap    = _getRatingsMap(empIds);
  const dist    = _computeDistribution(empIds, rMap);

  const lockedCnt = empIds.filter(id => {
    const s = rMap[id] || {};
    return s['L3_Locked'] === true || s['L3_Locked'] === 'TRUE';
  }).length;

  // Normalise legacy phase names (L1_OPEN / L2_OPEN / L3_OPEN → OPEN)
  const PHASES = ['SETUP', 'OPEN', 'LOCKED'];
  const normPhase  = ['L1_OPEN','L2_OPEN','L3_OPEN'].includes(cycleStatus) ? 'OPEN' : cycleStatus;
  const currentIdx = Math.max(PHASES.indexOf(normPhase), 0);
  const nextPhase  = currentIdx < PHASES.length - 1 ? PHASES[currentIdx + 1] : null;
  const prevPhase  = currentIdx > 0                 ? PHASES[currentIdx - 1] : null;

  const submissionStatus  = getSubmissionStatus();
  const submittedManagers = submissionStatus.filter(m => m.submitted).length;

  return {
    cycleName, cycleStatus: normPhase, deadline,
    totalEmployees:     allEmps.length,
    ratedEmployees:     dist.rated,
    unratedEmployees:   dist.unrated,
    lockedEmployees:    lockedCnt,
    distribution:       dist,
    phases:             PHASES,
    currentPhaseIndex:  currentIdx,
    nextPhase,
    prevPhase,
    submissionStatus,
    submittedManagers,
    totalManagers:      submissionStatus.length,
    userRole:           role,
    userEmail:          Session.getActiveUser().getEmail()
  };
}

// ─────────────────────────────────────────────────────────────
//  setCyclePhase(newPhase)
//  Advances or reverts the cycle phase.
// ─────────────────────────────────────────────────────────────

function setCyclePhase(newPhase) {
  const role = getCurrentUserRole();
  if (!role || (role !== 'HR_Admin' && role !== 'HR_BP')) {
    return { success: false, error: 'Not authorised.' };
  }

  const VALID = ['SETUP', 'OPEN', 'LOCKED'];
  if (!VALID.includes(newPhase)) {
    return { success: false, error: 'Invalid phase: ' + newPhase };
  }

  const oldPhase = getConfigValue('Cycle_Status') || 'SETUP';
  setConfigValue('Cycle_Status', newPhase);

  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  appendAuditLog(email, role, '—', 'CYCLE', '—', 'PHASE_CHANGE', oldPhase, newPhase, 'Via Cycle Manager');

  return { success: true, newPhase, oldPhase };
}

// ─────────────────────────────────────────────────────────────
//  updateCycleConfig(config)
//  Saves cycle name and deadline dates.
// ─────────────────────────────────────────────────────────────

function updateCycleConfig(config) {
  const role = getCurrentUserRole();
  if (!role || (role !== 'HR_Admin' && role !== 'HR_BP')) {
    return { success: false, error: 'Not authorised.' };
  }
  if (config.cycleName !== undefined) setConfigValue('Cycle_Name',      config.cycleName);
  if (config.deadline  !== undefined) setConfigValue('Rating_Deadline', config.deadline);
  return { success: true };
}

// ─────────────────────────────────────────────────────────────
//  getSubmissionStatus()
//  Returns per-L1-manager submission stats.
//  Reads L1 emails from Access_Control and matches against
//  Manager Email in Ratings sheet.
// ─────────────────────────────────────────────────────────────

function getSubmissionStatus() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Get all managers from Employees sheet (anyone in Manager Email column)
  const empRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
  const mgrInfoMap = {};  // email → { mgrName }
  empRows.forEach(r => {
    const me = normaliseEmail(r['Manager Email'] || '');
    const mn = String(r['Manager Name'] || '').trim();
    if (me && isValidEmail(me) && !mgrInfoMap[me]) {
      mgrInfoMap[me] = { mgrName: mn || me };
    }
  });

  const mgrEmails = Object.keys(mgrInfoMap);
  if (mgrEmails.length === 0) return [];

  // Read Ratings sheet for per-manager submission counts
  const ratSheet = ss.getSheetByName(SHEETS.RATINGS);
  if (!ratSheet || ratSheet.getLastRow() < 3) {
    return mgrEmails.map(email => ({
      email, mgrName: mgrInfoMap[email].mgrName,
      total: 0, rated: 0, unrated: 0, pct: 0, submitted: false, lastActivity: ''
    }));
  }

  const ratData   = ratSheet.getDataRange().getValues();
  const ratHdr    = ratData[1];
  const mgrEmailC = ratHdr.indexOf('Manager Email');
  const l1RatingC = ratHdr.indexOf('L1_Rating');
  const l1TsC     = ratHdr.indexOf('L1_Timestamp');

  if (mgrEmailC === -1) return [];

  const mgrSet    = new Set(mgrEmails);
  const countMap  = {};  // email → { total, rated, lastActivity }

  for (let r = 2; r < ratData.length; r++) {
    const mgrEmail = normaliseEmail(String(ratData[r][mgrEmailC] || ''));
    if (!mgrEmail || !mgrSet.has(mgrEmail)) continue;
    if (!countMap[mgrEmail]) countMap[mgrEmail] = { total: 0, rated: 0, lastActivity: '' };

    countMap[mgrEmail].total++;
    const l1Rating = l1RatingC !== -1 ? String(ratData[r][l1RatingC] || '').trim() : '';
    if (l1Rating) countMap[mgrEmail].rated++;

    const ts = l1TsC !== -1 ? String(ratData[r][l1TsC] || '') : '';
    if (ts && ts > countMap[mgrEmail].lastActivity) countMap[mgrEmail].lastActivity = ts;
  }

  const result = mgrEmails.map(email => {
    const s = countMap[email] || { total: 0, rated: 0, lastActivity: '' };
    return {
      email,
      mgrName:      mgrInfoMap[email].mgrName,
      total:        s.total,
      rated:        s.rated,
      unrated:      s.total - s.rated,
      pct:          s.total > 0 ? Math.round((s.rated / s.total) * 100) : 0,
      submitted:    s.total > 0 && s.rated === s.total,
      lastActivity: s.lastActivity
    };
  });

  // Pending first (ascending pct), fully submitted last
  return result.sort((a, b) => {
    if (a.submitted !== b.submitted) return a.submitted ? 1 : -1;
    return a.pct - b.pct;
  });
}

// ─────────────────────────────────────────────────────────────
//  sendReminderEmail(managerEmail)
//  Sends a reminder to a specific L1 manager.
// ─────────────────────────────────────────────────────────────

function sendReminderEmail(managerEmail) {
  const role = getCurrentUserRole();
  if (!role || (role !== 'HR_Admin' && role !== 'HR_BP')) {
    return { success: false, error: 'Not authorised.' };
  }

  const cycleName = getConfigValue('Cycle_Name')      || 'Calibration';
  const deadline  = getConfigValue('Rating_Deadline') || 'as soon as possible';
  const ssUrl     = SpreadsheetApp.getActiveSpreadsheet().getUrl();

  const subject = `[Reminder] ${cycleName} — Ratings Pending for Your Team`;
  const body =
`Hi,

This is a friendly reminder that calibration ratings for your team are still pending for the ${cycleName} cycle.

Please complete and submit all ratings by ${deadline}.

Steps:
1. Open the calibration spreadsheet: ${ssUrl}
2. Click "⚖️ Calibration" in the top menu
3. Select "Submit Ratings"

If you have already submitted, please disregard this message.

This reminder was sent by your HR team via the Calibration System.`;

  try {
    MailApp.sendEmail({ to: managerEmail, subject, body });
    return { success: true };
  } catch(e) {
    return { success: false, error: e.message };
  }
}
