// ─────────────────────────────────────────────────────────────
//  Sidebar.gs  –  Phase 5: Live Meeting UI
//
//  openSidebar()         → auto-refresh distribution sidebar
//  openProjectorView()   → shows Web App URL for projector screen
//  doGet(e)              → serves Projector.html as a Web App
//  getDistributionData() → data function used by both views
//  getFilterOptions()    → populates filter dropdowns
// ─────────────────────────────────────────────────────────────

// ── Open the sidebar in Google Sheets ────────────────────────

function openSidebar() {
  _openWebApp('dist', '📊 Live Distribution');
}

// ── Shared helper: open the web app in a new tab ─────────────
// tab: 'sr' | 'dist' — which tab to land on
function _openWebApp(tab, title) {
  let url;
  try { url = ScriptApp.getService().getUrl(); } catch(e) { url = null; }

  if (!url) {
    SpreadsheetApp.getUi().alert(
      'Web App not deployed',
      'Deploy this script as a Web App first:\n\nApps Script → Deploy → New deployment → ' +
      'Web App → Execute as: Me → Access: Anyone with Google account',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
    return;
  }

  const fullUrl = url + (tab ? '?tab=' + tab : '');
  const html = HtmlService.createHtmlOutput(
    '<html><head><style>body{font-family:sans-serif;display:flex;flex-direction:column;' +
    'align-items:center;justify-content:center;height:100vh;gap:14px;background:#f5f3ef;margin:0}' +
    'a{display:inline-block;padding:10px 22px;background:#fc8019;color:#fff;border-radius:8px;' +
    'font-weight:700;font-size:14px;text-decoration:none}' +
    'p{font-size:12px;color:#888;text-align:center}</style></head>' +
    '<body><a href="' + fullUrl + '" target="_blank" id="lnk">Open ' + title + ' ↗</a>' +
    '<p>If it doesn\'t open automatically, click the button above.</p>' +
    '<script>setTimeout(function(){document.getElementById("lnk").click()},200)</script>' +
    '</body></html>'
  ).setWidth(340).setHeight(160);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

// ── Show projector URL (Web App must be deployed first) ───────

function openProjectorView() {
  let url;
  try {
    url = ScriptApp.getService().getUrl();
  } catch(e) {
    url = null;
  }

  const body = url
    ? `<p style="font-family:sans-serif;font-size:13px;color:#444;margin-bottom:10px">
         Copy this URL and open it on the meeting room display.<br>
         Requires a Google account to view.
       </p>
       <input type="text" value="${url}" readonly
         style="width:100%;padding:8px;font-size:12px;border:1px solid #ddd;border-radius:6px;font-family:monospace"
         onclick="this.select()">
       <p style="font-size:11px;color:#888;margin-top:8px">
         If the URL shows an error, ensure the script is deployed as a Web App:<br>
         Apps Script → Deploy → New deployment → Web App → Execute as: Me → Access: Anyone (Google account)
       </p>`
    : `<p style="font-family:sans-serif;font-size:13px;color:#c00">
         Web App URL not available. Please deploy this script as a Web App first.<br><br>
         Apps Script → Deploy → New deployment → Web App → Execute as: Me → Access: Anyone (Google account)
       </p>`;

  const html = HtmlService.createHtmlOutput(body).setWidth(500).setHeight(160);
  SpreadsheetApp.getUi().showModalDialog(html, '🖥️ Projector View URL');
}

// ── Web App entry point (serves the projector page) ───────────

function doGet(e) {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    return HtmlService.createHtmlOutput(
      '<div style="font-family:sans-serif;display:flex;align-items:center;justify-content:center;height:100vh;flex-direction:column;gap:12px;background:#f5f3ef">' +
      '<div style="font-size:32px">🔒</div>' +
      '<p style="font-size:15px;color:#1a1814;font-weight:600">Sign in required</p>' +
      '<p style="font-size:13px;color:#6b6560">Please sign in with your Google account to access the Calibration System.</p>' +
      '</div>'
    );
  }
  // ?view=projector → legacy projector screen for room display
  if (e && e.parameter && e.parameter.view === 'projector') {
    return HtmlService.createHtmlOutputFromFile('Projector')
      .setTitle('Calibration — Live Distribution')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createHtmlOutputFromFile('WebApp')
    .setTitle('Calibration System')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─────────────────────────────────────────────────────────────
//  getWebAppSession()
//  Bootstrap call for WebApp.html — returns role, email, cycle info.
// ─────────────────────────────────────────────────────────────

function getWebAppSession() {
  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  const role  = getCurrentUserRole();
  const cfg   = getConfigValues(['Cycle_Name', 'Cycle_Status']);
  const result = {
    email,
    role:        role || 'Guest',
    authorised:  !!role,
    cycleName:   String(cfg['Cycle_Name']   || 'Calibration'),
    cycleStatus: String(cfg['Cycle_Status'] || 'SETUP'),
    allManagers:  [],
    allPanelists: []
  };

  // For HR: pre-load manager list during boot so the SR tab
  // needs only ONE subsequent call (with a selected manager) instead of two.
  if (role === 'HR_BP' || role === 'HR_Admin') {
    const allRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
    const mgrSeen = new Map();
    allRows.forEach(emp => {
      const me = normaliseEmail(emp['Manager Email'] || '');
      if (me && !mgrSeen.has(me)) mgrSeen.set(me, emp['Manager Name'] || me);
    });
    result.allManagers = Array.from(mgrSeen.entries())
      .map(([e, n]) => ({ email: e, name: n }))
      .sort((a, b) => a.name.localeCompare(b.name));

    if (role === 'HR_Admin') {
      const ss      = SpreadsheetApp.getActiveSpreadsheet();
      const acSheet = ss.getSheetByName(SHEETS.ACCESS_CONTROL);
      if (acSheet) {
        const acData    = acSheet.getDataRange().getValues();
        const acRoleMap = _buildACEmailRoleMap(acData);
        const pMap      = new Map();
        allRows.forEach(emp => {
          const me = normaliseEmail(emp['Manager Email'] || '');
          const mn = String(emp['Manager Name'] || '').trim();
          if (me && isValidEmail(me) && !pMap.has(me)) pMap.set(me, mn || me);
        });
        result.allPanelists = Array.from(pMap.entries())
          .map(([em, name]) => ({ email: em, name, role: acRoleMap[em] || 'Manager' }))
          .sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email));
      }
    }
  }

  return result;
}

// ─────────────────────────────────────────────────────────────
//  getProjectorInit()
//  Returns filter options + current user's role and edit access.
//  Used by Projector.html on boot (replaces raw getFilterOptions call).
// ─────────────────────────────────────────────────────────────

function getProjectorInit() {
  const opts    = getFilterOptions();
  const role    = getCurrentUserRole();
  opts.canEdit  = !!role;   // any authenticated panelist can submit ratings
  opts.userRole = role || 'Guest';
  return opts;
}

// ─────────────────────────────────────────────────────────────
//  getFilterOptions()
//  Returns all unique values for each filter dimension.
//  Called once on sidebar/projector load.
// ─────────────────────────────────────────────────────────────

function getFilterOptions() {
  const employees = getAllActiveEmployees();

  // Always stringify values — sheet may return numbers for band/level columns
  const str  = (v) => String(v == null ? '' : v).trim();
  const uniq = (arr) => [...new Set(arr.map(str).filter(Boolean))].sort();

  return {
    depts:        uniq(employees.map(e => e['Department'])),
    bands:        uniq(employees.map(e => e['Band'])),
    designations: uniq(employees.map(e => e['Designation'])),
    locations:    uniq(employees.map(e => e['Location'])),
    managers:     uniq(employees.map(e => e['Manager Name'] || e['Manager Email']))
                    .map(name => {
                      const emp = employees.find(e => str(e['Manager Name'] || e['Manager Email']) === name);
                      return { name, email: emp ? emp['Manager Email'] : name };
                    })
  };
}

// ─────────────────────────────────────────────────────────────
//  getDistributionData(filters)
//  Core data function used by sidebar + projector.
//  filters: { dept, band, designation, location, managerEmail }
//  Returns: { distribution, employeeList, lastRefreshed }
// ─────────────────────────────────────────────────────────────

function getDistributionData(filters) {
  filters = filters || {};

  // Get employees — support manager subtree scope
  let employees;
  const mgrEmail = normaliseEmail(filters.managerEmail || '');
  if (mgrEmail && filters.managerScope === 'subtree') {
    employees = getSubtreeEmployees(mgrEmail, 99);
  } else {
    employees = getAllActiveEmployees();
    if (mgrEmail) {
      employees = employees.filter(e =>
        normaliseEmail(e['Manager Email'] || '') === mgrEmail
      );
    }
  }

  // Apply dimension filters — always compare as trimmed strings
  const s = (v) => String(v == null ? '' : v).trim();
  if (filters.dept)        employees = employees.filter(e => s(e['Department'])  === s(filters.dept));
  if (filters.designation) employees = employees.filter(e => s(e['Designation']) === s(filters.designation));
  if (filters.location)    employees = employees.filter(e => s(e['Location'])    === s(filters.location));

  // Band supports single string OR array (multi-select)
  if (filters.band) {
    const bands = Array.isArray(filters.band) ? filters.band : [filters.band];
    const bandSet = new Set(bands.map(b => s(b)).filter(Boolean));
    if (bandSet.size > 0) {
      employees = employees.filter(e => bandSet.has(s(e['Band'])));
    }
  }

  const empIds     = employees.map(e => String(e['Employee ID']).trim());
  const ratingsMap = _getRatingsMap(empIds);
  const dist       = _computeDistribution(empIds, ratingsMap);

  // Build employee list for projector table
  const employeeList = employees.map(emp => {
    const id   = String(emp['Employee ID']).trim();
    const snap = ratingsMap[id] || {};
    return {
      id,
      name:        emp['Name']        || '',
      dept:        emp['Department']  || '',
      designation: emp['Designation'] || '',
      band:        emp['Band']        || '',
      location:    emp['Location']    || '',
      managerName: emp['Manager Name'] || '',
      finalRating: String(snap['Final_Rating']     || ''),
      l2Override:  snap['L2_Override_Flag'] === true,
      locked:      snap['L3_Locked'] === true || snap['L3_Locked'] === 'TRUE'
    };
  }).sort((a, b) => a.dept.localeCompare(b.dept) || a.name.localeCompare(b.name));

  return {
    distribution:  dist,
    employeeList,
    lastRefreshed: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
    activeFilters: filters,
    cycleName:     getConfigValue('Cycle_Name')   || 'Calibration',
    cycleStatus:   getConfigValue('Cycle_Status') || 'SETUP'
  };
}

// ─────────────────────────────────────────────────────────────
//  getScopedDistributionData(filters, scope)
//  Role-aware version used by the sidebar.
//  L1/L2/L3 → scoped to their subtree; HR → all employees.
//  scope: 'direct' | 'all'
//  Returns extra fields: userEmail, userRole, isHR, scopeLabel,
//  and marks isDirect on each employee in employeeList.
// ─────────────────────────────────────────────────────────────

function getScopedDistributionData(filters, scope) {
  filters = filters || {};
  scope   = scope   || 'all';

  const userEmail = normaliseEmail(Session.getActiveUser().getEmail());
  const userRole  = getCurrentUserRole();
  const isHR      = userRole === 'HR_BP' || userRole === 'HR_Admin';

  let employees;
  const directSet = new Set(); // Employee IDs that are direct (depth-1) reports

  if (isHR || !userRole) {
    employees = getAllActiveEmployees();
  } else {
    // Manager — read Employees ONCE, do both depth-1 and full BFS from same data
    const allRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
    const mgrIdx  = _buildManagerIndex(allRows);

    const directOnly = _getSubtreeFromIndex(userEmail, 1, mgrIdx);
    directOnly.forEach(e => directSet.add(String(e['Employee ID'])));

    if (scope === 'direct') {
      employees = directOnly;
    } else {
      employees = _getSubtreeFromIndex(userEmail, 99, mgrIdx);
    }
  }

  // Apply dimension filters
  const s = (v) => String(v == null ? '' : v).trim();
  if (filters.dept)        employees = employees.filter(e => s(e['Department'])  === s(filters.dept));
  if (filters.band)        employees = employees.filter(e => s(e['Band'])        === s(filters.band));
  if (filters.designation) employees = employees.filter(e => s(e['Designation']) === s(filters.designation));
  if (filters.location)    employees = employees.filter(e => s(e['Location'])    === s(filters.location));

  const empIds     = employees.map(e => String(e['Employee ID']).trim());
  const ratingsMap = _getRatingsMap(empIds);
  const dist       = _computeDistribution(empIds, ratingsMap);

  const employeeList = employees.map(emp => {
    const id   = String(emp['Employee ID']).trim();
    const snap = ratingsMap[id] || {};
    return {
      id,
      empEmail:    String(emp['Employee Email'] || '').toLowerCase().trim(),
      managerEmail: String(emp['Manager Email'] || '').toLowerCase().trim(),
      name:        emp['Name']           || '',
      dept:        emp['Department']     || '',
      designation: emp['Designation']   || '',
      band:        s(emp['Band']),
      location:    emp['Location']      || '',
      managerName: emp['Manager Name']  || '',
      finalRating:   s(snap['Final_Rating']),
      managerRating: s(snap['Manager_Rating'] || snap['HRIS_Rating']),  // backward compat
      selfRating:    s(snap['Self_Rating']),
      promotionRec:  s(snap['Promotion_Rec']),
      l1Rating:      s(snap['L1_Rating']),
      l2Override:    snap['L2_Override_Flag'] === true,
      locked:        snap['L3_Locked'] === true || snap['L3_Locked'] === 'TRUE',
      isDirect:      isHR ? false : directSet.has(id)
    };
  }).sort((a, b) => {
    // Direct reports first, then alphabetical by name
    if (a.isDirect !== b.isDirect) return a.isDirect ? -1 : 1;
    return a.name.localeCompare(b.name);
  });

  const scopeLabel = isHR ? 'All Employees'
    : scope === 'direct' ? 'Direct Reports'
    : 'Full Span';

  const cfg = getConfigValues(['Cycle_Name', 'Cycle_Status']);
  return {
    distribution:  dist,
    employeeList,
    lastRefreshed: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
    activeFilters: filters,
    cycleName:     cfg['Cycle_Name']   || 'Calibration',
    cycleStatus:   cfg['Cycle_Status'] || 'SETUP',
    userEmail,
    userRole:      userRole || 'Guest',
    isHR,
    scopeLabel
  };
}

// ─────────────────────────────────────────────────────────────
//  getTeamBreakdownData(filters, scope)
//  Used by the sidebar in "Full Span" mode for non-HR users.
//  Returns distribution grouped by each direct report's sub-team,
//  plus overall distribution and filtered employee rows.
//
//  filters: { dept, band, designation, location }
//  scope:   'direct' | 'all'
// ─────────────────────────────────────────────────────────────

function getTeamBreakdownData(filters, scope) {
  filters = filters || {};
  scope   = scope   || 'all';

  const userEmail = normaliseEmail(Session.getActiveUser().getEmail());
  const userRole  = getCurrentUserRole();
  const isHR      = userRole === 'HR_BP' || userRole === 'HR_Admin';

  // ── Batch Config read ─────────────────────────────────────
  const cfg = getConfigValues(['Cycle_Name', 'Cycle_Status']);
  const shared = {
    lastRefreshed: Utilities.formatDate(new Date(), 'Asia/Kolkata', 'dd MMM yyyy, hh:mm a'),
    cycleName:     cfg['Cycle_Name']   || 'Calibration',
    cycleStatus:   cfg['Cycle_Status'] || 'SETUP',
    userEmail,
    userRole:      userRole || 'Guest',
    isHR,
    activeFilters: filters
  };

  const s = (v) => String(v == null ? '' : v).trim();

  // HR or 'direct' scope → flat list (delegate to getScopedDistributionData)
  if (isHR || scope === 'direct') {
    const flat = getScopedDistributionData(filters, scope);
    flat.mode = 'flat';
    return flat;
  }

  // ── Full Span: grouped by each direct report ─────────────
  // Read Employees ONCE, build index, do all BFS in memory
  const allEmpRows    = cachedSheetToObjects(SHEETS.EMPLOYEES);
  const mgrIdx        = _buildManagerIndex(allEmpRows);
  const directReports = mgrIdx[userEmail] || [];

  if (directReports.length === 0) {
    return Object.assign(shared, {
      mode: 'flat', scopeLabel: 'Full Span',
      distribution: _computeDistribution([], {}),
      employeeList: []
    });
  }

  function applyFilters(emps) {
    let out = emps;
    if (filters.dept)        out = out.filter(e => s(e['Department'])  === s(filters.dept));
    if (filters.band)        out = out.filter(e => s(e['Band'])        === s(filters.band));
    if (filters.designation) out = out.filter(e => s(e['Designation']) === s(filters.designation));
    if (filters.location)    out = out.filter(e => s(e['Location'])    === s(filters.location));
    return out;
  }

  function toCard(emp, ratingsMap) {
    const id   = s(emp['Employee ID']);
    const snap = ratingsMap[id] || {};
    return {
      id,
      empEmail:    String(emp['Employee Email'] || '').toLowerCase().trim(),
      name:        emp['Name']          || '',
      dept:        emp['Department']    || '',
      designation: emp['Designation']  || '',
      band:        s(emp['Band']),
      location:    emp['Location']     || '',
      managerName: emp['Manager Name'] || '',
      finalRating:   s(snap['Final_Rating']),
      managerRating: s(snap['Manager_Rating'] || snap['HRIS_Rating']),
      selfRating:    s(snap['Self_Rating']),
      promotionRec:  s(snap['Promotion_Rec']),
      l1Rating:      s(snap['L1_Rating']),
      l2Override:    snap['L2_Override_Flag'] === true,
      locked:        snap['L3_Locked'] === true || snap['L3_Locked'] === 'TRUE'
    };
  }

  // ── Pass 1: collect all employee IDs across all groups ───
  //    (no sheet reads — pure in-memory BFS)
  const subDepth  = 98;  // Full span: each direct's subtree up to depth 98

  const groupSubtrees = directReports.map(direct => {
    const directEmail = normaliseEmail(direct['Employee Email'] || '');
    const subReports  = directEmail ? _getSubtreeFromIndex(directEmail, subDepth, mgrIdx) : [];
    return { direct, directEmail, subReports };
  });

  // Collect all IDs (directs + all their subtrees)
  const allIdsSet = new Set();
  directReports.forEach(d => allIdsSet.add(s(d['Employee ID'])));
  groupSubtrees.forEach(({ subReports }) => subReports.forEach(e => allIdsSet.add(s(e['Employee ID']))));

  // ── Read Ratings ONCE for all employees ──────────────────
  const ratingsMap = _getRatingsMap([...allIdsSet]);

  // ── Pass 2: build groups using in-memory ratings map ─────
  const groups         = [];
  const allFilteredIds = [];

  groupSubtrees.forEach(({ direct, directEmail, subReports }) => {
    const directName     = direct['Name'] || directEmail || '(unknown)';
    const groupEmps      = applyFilters(subReports);
    const directFiltered = applyFilters([direct]);
    const allGroupEmps   = [...directFiltered, ...groupEmps];
    const groupIds       = allGroupEmps.map(e => s(e['Employee ID']));
    const dist           = _computeDistribution(groupIds, ratingsMap);
    const directCard     = toCard(direct, ratingsMap);

    const employees = groupEmps.map(e => toCard(e, ratingsMap))
      .sort((a, b) => a.name.localeCompare(b.name));

    allFilteredIds.push(...groupIds);

    groups.push({
      managerName:   directName,
      managerEmail:  directEmail,
      managerRating: directCard.finalRating,
      managerDesig:  direct['Designation'] || '',
      managerBand:   s(direct['Band']),
      teamSize:      allGroupEmps.length,
      distribution:  dist,
      employees
    });
  });

  // Overall distribution — reuse ratingsMap, no extra read
  const uniqueIds = [...new Set(allFilteredIds)];
  const totalDist = _computeDistribution(uniqueIds, ratingsMap);

  return Object.assign(shared, {
    mode:         'grouped',
    scopeLabel:   'Full Span',
    distribution: totalDist,
    directGroups: groups
  });
}
