// ─────────────────────────────────────────────────────────────
//  Utils.gs  –  Shared utilities used across all phases
// ─────────────────────────────────────────────────────────────

// ── Config helpers ────────────────────────────────────────────

// In-memory config cache — lives for one script execution (a few seconds per request).
// Avoids repeated sheet reads when getConfigValue/getConfigValues are called multiple times.
let _configCache = null;

function _getConfigData() {
  if (_configCache) return _configCache;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CONFIG);
  _configCache = sheet ? sheet.getDataRange().getValues() : [];
  return _configCache;
}

/** Read a single value from the Config sheet by key (column A = key, column B = value). */
function getConfigValue(key) {
  const data = _getConfigData();
  const lk   = key.trim().toLowerCase();
  for (const row of data) {
    if (String(row[0]).trim().toLowerCase() === lk) return row[1];
  }
  return null;
}

/**
 * Read multiple config values in one sheet access.
 */
function getConfigValues(keys) {
  const data   = _getConfigData();
  const result = {};
  const keyMap = {};
  keys.forEach(k => { keyMap[k.trim().toLowerCase()] = k; });
  for (const row of data) {
    const k = String(row[0]).trim().toLowerCase();
    if (k in keyMap) result[keyMap[k]] = row[1];
  }
  return result;
}

// ── ScriptCache helpers ───────────────────────────────────────
// Cache large sheet reads for 5 min to avoid repeated slow reads.
// Uses chunked storage to work around the 100KB-per-value limit.

const _CACHE_TTL = 300; // 5 minutes

function cachedSheetToObjects(sheetName) {
  const cache = CacheService.getScriptCache();
  const base  = 'sobj_' + sheetName;
  const hit   = _readChunkedCache(cache, base);
  if (hit !== null) return hit;
  const rows  = sheetToObjects(sheetName);
  _writeChunkedCache(cache, base, rows, _CACHE_TTL);
  return rows;
}

/**
 * Returns cached Ratings sheet data as { colHdr, rows }.
 * colHdr = row-2 column names; rows = data from row-3 onwards.
 */
function _getCachedRatingsRaw() {
  const cache = CacheService.getScriptCache();
  const base  = 'ratings_raw';
  const hit   = _readChunkedCache(cache, base);
  if (hit !== null) return hit;

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.RATINGS);
  if (!sheet || sheet.getLastRow() < 3) return null;
  const raw    = sheet.getDataRange().getValues();
  const result = { colHdr: raw[1], rows: raw.slice(2) };
  _writeChunkedCache(cache, base, result, _CACHE_TTL);
  return result;
}

function _readChunkedCache(cache, base) {
  const nStr = cache.get(base + '_n');
  if (nStr === null) return null;
  const n = parseInt(nStr);
  let combined = '';
  for (let i = 0; i < n; i++) {
    const chunk = cache.get(base + '_' + i);
    if (chunk === null) return null; // partial miss — treat as full miss
    combined += chunk;
  }
  try { return JSON.parse(combined); } catch(e) { return null; }
}

function _writeChunkedCache(cache, base, data, ttl) {
  try {
    const json      = JSON.stringify(data);
    const chunkSize = 95000; // just under 100KB limit
    const entries   = {};
    let   n         = 0;
    for (let i = 0; i < json.length; i += chunkSize, n++) {
      entries[base + '_' + n] = json.slice(i, i + chunkSize);
    }
    entries[base + '_n'] = String(n);
    cache.putAll(entries, ttl);
  } catch(e) { /* data too large — silently skip cache */ }
}

/** Invalidate the ScriptCache for a sheet so the next read is fresh. */
function invalidateSheetCache(sheetName) {
  CacheService.getScriptCache().remove('sobj_' + sheetName + '_n');
}

/** Invalidate the Ratings raw cache (call after any rating write). */
function invalidateRatingsCache() {
  CacheService.getScriptCache().remove('ratings_raw_n');
}

// ── Access control helpers ─────────────────────────────────────

/**
 * Resolve a user's role from pre-read Access_Control data.
 * L1/L2/L3 legacy column entries are mapped to 'Manager'.
 * Returns: 'HR_Admin' | 'HR_BP' | 'Manager' | null
 */
function _getRoleFromACData(email, acData) {
  if (!acData || acData.length < 2) return null;
  const headers      = acData[1].map(h => String(h).trim());
  const priorityOrder = ['HR_Admin', 'HR_BP', 'L3_Panelists', 'L2_Panelists', 'L1_Panelists'];
  for (const col of priorityOrder) {
    const i = headers.indexOf(col);
    if (i === -1) continue;
    for (let r = 2; r < acData.length; r++) {
      if (String(acData[r][i] || '').toLowerCase().trim() === email) {
        // Map all legacy level columns to the flat 'Manager' role
        return (col === 'HR_Admin' || col === 'HR_BP') ? col : 'Manager';
      }
    }
  }
  return null;
}

/**
 * Build an email → role map from AC data in one O(rows) pass.
 * L1/L2/L3 Panelists columns are all mapped to 'Manager'.
 */
function _buildACEmailRoleMap(acData) {
  if (!acData || acData.length < 2) return {};
  const headers = acData[1].map(h => String(h).trim());
  const cols    = ['HR_Admin', 'HR_BP', 'L3_Panelists', 'L2_Panelists', 'L1_Panelists'];
  const map     = {};
  cols.forEach(col => {
    const i    = headers.indexOf(col);
    if (i === -1) return;
    const role = (col === 'HR_Admin' || col === 'HR_BP') ? col : 'Manager';
    for (let r = 2; r < acData.length; r++) {
      const email = String(acData[r][i] || '').toLowerCase().trim();
      if (email && !map[email]) map[email] = role;
    }
  });
  return map;
}

/**
 * Extract all panelists from pre-read Access_Control data.
 */
function _getPanelistsFromACData(acData) {
  if (!acData || acData.length < 2) return [];
  const headers    = acData[1].map(h => String(h).trim());
  const ROLE_ORDER = ['L1_Panelists','L2_Panelists','L3_Panelists','HR_BP','HR_Admin'];
  const seen   = new Set();
  const result = [];
  ROLE_ORDER.forEach(col => {
    const ci   = headers.indexOf(col);
    if (ci === -1) return;
    const role = (col === 'HR_Admin' || col === 'HR_BP') ? col : 'Manager';
    for (let r = 2; r < acData.length; r++) {
      const e = String(acData[r][ci] || '').toLowerCase().trim();
      if (e && isValidEmail(e) && !seen.has(e)) { seen.add(e); result.push({ email: e, role }); }
    }
  });
  return result.sort((a, b) => a.email.localeCompare(b.email));
}

/** Write a single config value. Updates existing row or appends. */
function setConfigValue(key, value) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.CONFIG);
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === key.trim().toLowerCase()) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value, '']);
}

/**
 * Returns the role of the current user.
 * Checks AC sheet (HR_Admin / HR_BP / legacy L*), then Employees as fallback.
 * Returns: 'HR_Admin' | 'HR_BP' | 'Manager' | null
 */
function getCurrentUserRole() {
  const email = Session.getActiveUser().getEmail().toLowerCase().trim();
  // To give yourself permanent admin access without the Access_Control sheet,
  // add your email here. Otherwise leave empty and use the HR_Admin column in Access_Control.
  const PERMANENT_ADMINS = [];
  if (PERMANENT_ADMINS.includes(email)) return 'HR_Admin';
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCESS_CONTROL);
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;

  const headers = data[1].map(h => String(h).trim());
  const colIdx  = {};
  headers.forEach((h, i) => { colIdx[h] = i; });

  for (const col of ['HR_Admin', 'HR_BP']) {
    const i = colIdx[col];
    if (i === undefined) continue;
    for (let r = 2; r < data.length; r++) {
      if (String(data[r][i]).toLowerCase().trim() === email) return col;
    }
  }
  for (const col of ['L3_Panelists', 'L2_Panelists', 'L1_Panelists']) {
    const i = colIdx[col];
    if (i === undefined) continue;
    for (let r = 2; r < data.length; r++) {
      if (String(data[r][i]).toLowerCase().trim() === email) return 'Manager';
    }
  }

  // Fallback: anyone who appears as Manager Email in Employees is a Manager
  const empRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
  for (const emp of empRows) {
    if (normaliseEmail(emp['Manager Email'] || '') === email) return 'Manager';
  }
  return null;
}

/** Returns true if current user has at least the given minimum role. */
function hasRole(minRole) {
  const hierarchy = ['Manager', 'HR_BP', 'HR_Admin'];
  const userRole  = getCurrentUserRole();
  if (!userRole) return false;
  return hierarchy.indexOf(userRole) >= hierarchy.indexOf(minRole);
}

/**
 * Returns the role for any arbitrary email by reading Access_Control.
 * Returns: 'HR_Admin' | 'HR_BP' | 'Manager' | null
 */
function getRoleForEmail(email) {
  const norm  = String(email || '').toLowerCase().trim();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.ACCESS_CONTROL);
  if (!sheet) return null;
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return null;
  const headers = data[1].map(h => String(h).trim());
  for (const col of ['HR_Admin', 'HR_BP', 'L3_Panelists', 'L2_Panelists', 'L1_Panelists']) {
    const i = headers.indexOf(col);
    if (i === -1) continue;
    for (let r = 2; r < data.length; r++) {
      if (String(data[r][i] || '').toLowerCase().trim() === norm) {
        return (col === 'HR_Admin' || col === 'HR_BP') ? col : 'Manager';
      }
    }
  }
  // Fallback: Employees
  const empRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
  for (const emp of empRows) {
    if (normaliseEmail(emp['Manager Email'] || '') === norm) return 'Manager';
  }
  return null;
}

/**
 * Returns all managers (from Employees) as [{ email, role }].
 * HR_Admin / HR_BP roles come from Access_Control; everyone else is 'Manager'.
 */
function getAllPanelists() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const acSheet = ss.getSheetByName(SHEETS.ACCESS_CONTROL);
  const acData  = acSheet ? acSheet.getDataRange().getValues() : [];
  const acMap   = _buildACEmailRoleMap(acData);

  const empRows = cachedSheetToObjects(SHEETS.EMPLOYEES);
  const seen    = new Set();
  const result  = [];

  empRows.forEach(emp => {
    const me = normaliseEmail(emp['Manager Email'] || '');
    const mn = String(emp['Manager Name'] || '').trim();
    if (!me || !isValidEmail(me) || seen.has(me)) return;
    seen.add(me);
    result.push({ email: me, name: mn || me, role: acMap[me] || 'Manager' });
  });

  return result.sort((a, b) => (a.name || a.email).localeCompare(b.name || b.email));
}

// ── Audit log ─────────────────────────────────────────────────

function appendAuditLog(editorEmail, editorRole, empId, empName, designation, level, oldValue, newValue, notes) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.AUDIT_LOG);
  if (!sheet) return;
  const ts = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
  sheet.appendRow([ts, editorEmail, editorRole, empId, empName, designation, level, oldValue, newValue, notes || '']);
}

// ── String normalisation ──────────────────────────────────────

function toTitleCase(str) {
  if (!str) return '';
  return String(str).trim().toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
}

function normaliseEmail(str) {
  if (!str) return '';
  return String(str).trim().toLowerCase();
}

function isValidEmail(str) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(str || '').trim());
}

function formatDate(date) {
  return Utilities.formatDate(date, 'Asia/Kolkata', 'yyyy-MM-dd');
}

function formatBatchLabel(date) {
  return Utilities.formatDate(date, 'Asia/Kolkata', 'yyyy-MM-dd_HH-mm');
}

// ── Sheet helpers ─────────────────────────────────────────────

/** Get all data from a sheet as an array of objects keyed by header row. */
function sheetToObjects(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const [headers, ...rows] = sheet.getDataRange().getValues();
  return rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[String(h).trim()] = row[i]; });
    return obj;
  });
}

function buildColMap(headers) {
  const map = {};
  headers.forEach((h, i) => { map[String(h).trim().toLowerCase()] = i; });
  return map;
}

// ── Column alias resolution ───────────────────────────────────
const COL_ALIASES = {
  'employee id':    ['emp id', 'emp_id', 'employee_id', 'empid', 'id', 'employee no', 'emp no', 'employee number'],
  'name':           ['full name', 'employee name', 'emp name', 'employee full name'],
  'department':     ['dept', 'department name', 'dept name', 'business unit', 'bu'],
  'designation':    ['job title', 'title', 'role', 'position', 'job designation'],
  'band':           ['job level', 'level', 'grade', 'job band', 'band level', 'job grade'],
  'location':       ['city', 'region', 'office', 'work location', 'base location', 'work city'],
  'employee email': ['work email', 'email', 'email address', 'corporate email', 'emp email',
                     'employee_email', 'email id', 'work mail', 'office email', 'personal email'],
  'manager email':  ['manager_email', 'reporting manager email', 'manager mail',
                     'direct manager email', 'rm email', 'manager email id'],
  'manager name':   ['manager', 'reporting manager', 'manager_name', 'rm name', 'rm'],
  'start date':     ['doj', 'date of joining', 'join date', 'joining date', 'date joined'],
  'hris_rating':    ['previous rating', 'prior rating', 'last rating', 'hris rating',
                     'base rating', 'prior year rating']
};

function resolveColumns(uploadedHeaders) {
  const normalised = uploadedHeaders.map(h => String(h || '').trim().toLowerCase());
  const result = {};
  Object.entries(COL_ALIASES).forEach(([canonical, aliases]) => {
    let idx = normalised.indexOf(canonical);
    if (idx === -1) {
      for (const alias of aliases) {
        idx = normalised.indexOf(alias);
        if (idx !== -1) break;
      }
    }
    if (idx !== -1) result[canonical] = idx;
  });
  return result;
}
