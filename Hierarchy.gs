// ─────────────────────────────────────────────────────────────
//  Hierarchy.gs  –  Org tree utilities built from Manager Email chain
//  Phase 3: L1 Workflow
// ─────────────────────────────────────────────────────────────

/**
 * Build a downward index: managerEmail → [employee objects]
 * Source: the Employees sheet (ACTIVE rows only).
 */
function buildManagerIndex() {
  return _buildManagerIndex(sheetToObjects(SHEETS.EMPLOYEES));
}

/**
 * Build a manager→employees index from an already-loaded rows array.
 * Use this when you've already read the Employees sheet to avoid a second read.
 * @param {Object[]} rows  Employee row objects (from sheetToObjects)
 * @returns {Object}       managerEmail (lowercase) → [employee objects]
 */
function _buildManagerIndex(rows) {
  const s   = v => String(v == null ? '' : v).toLowerCase().trim();
  const idx = {};
  // nameToEmail: manager name (lowercase) → email
  // Used as fallback when an employee row has no Employee Email populated
  const nameToEmail = {};

  rows.forEach(emp => {
    const mgr     = s(emp['Manager Email'] || '');
    const mgrName = String(emp['Manager Name'] || '').trim().toLowerCase();
    if (!mgr) return;
    if (!idx[mgr]) idx[mgr] = [];
    idx[mgr].push(emp);
    // Every Manager Email + Manager Name pair teaches us how to resolve that manager
    if (mgrName && !nameToEmail[mgrName]) nameToEmail[mgrName] = mgr;
  });

  // Attach lookup as a non-enumerable property so it travels with idx
  idx.__n2e = nameToEmail;
  return idx;
}

/**
 * BFS subtree traversal using a pre-built manager index.
 * Identical logic to getSubtreeEmployees but works entirely in memory —
 * call this when you already have the Employees data loaded.
 * @param {string}  managerEmail
 * @param {number}  depth         Max levels to traverse (99 = full)
 * @param {Object}  idx           From _buildManagerIndex()
 * @returns {Object[]}
 */
function _getSubtreeFromIndex(managerEmail, depth, idx) {
  const s      = v => String(v == null ? '' : v).toLowerCase().trim();
  const n2e    = idx.__n2e || {};   // name→email fallback map
  const result = [];
  const seen   = new Set();
  let frontier = new Set([s(managerEmail)]);

  for (let d = 0; d < depth && frontier.size > 0; d++) {
    const nextFrontier = new Set();
    frontier.forEach(mgr => {
      (idx[mgr] || []).forEach(emp => {
        const empId = String(emp['Employee ID'] || '').trim();
        if (!empId || seen.has(empId)) return;
        seen.add(empId);
        result.push(emp);

        // Resolve this employee's email so we can traverse their subtree.
        // Primary: Employee Email column.
        // Fallback: look up their name in the manager name→email map
        //           (populated because their own reports list them in Manager Name).
        let empEmail = s(emp['Employee Email'] || '');
        if (!empEmail) {
          const empName = String(emp['Name'] || emp['Employee Name'] || '').trim().toLowerCase();
          empEmail = n2e[empName] || '';
        }
        if (empEmail) nextFrontier.add(empEmail);
      });
    });
    frontier = nextFrontier;
  }
  return result;
}

/**
 * Returns direct reports (depth = 1) for a given manager email.
 * @returns {Object[]} employee objects from the Employees sheet
 */
function getDirectReports(managerEmail) {
  const idx = buildManagerIndex();
  return idx[normaliseEmail(managerEmail)] || [];
}

/**
 * Returns all employees in the subtree rooted at managerEmail,
 * up to `depth` levels deep (depth = 1 → direct reports only;
 * depth = 99 → entire subtree).
 *
 * Email is the unique identifier throughout — no name matching.
 * Each employee's own email is read from the Employee Email column.
 * Full-span traversal beyond depth 1 requires Employee Email to be
 * populated in the Employees sheet (re-import with that column).
 */
function getSubtreeEmployees(managerEmail, depth) {
  const rows = sheetToObjects(SHEETS.EMPLOYEES);
  return _getSubtreeFromIndex(managerEmail, depth, _buildManagerIndex(rows));
}

/**
 * Returns employees managed directly by ANY of the given manager emails.
 * Used for the HRBP multi-select view.
 * @param {string[]} managerEmails
 * @returns {Object[]}
 */
function getEmployeesForManagers(managerEmails) {
  const idx    = buildManagerIndex();
  const result = [];
  const seen   = new Set();

  managerEmails.map(normaliseEmail).forEach(mgr => {
    (idx[mgr] || []).forEach(emp => {
      const id = emp['Employee ID'];
      if (!seen.has(id)) { seen.add(id); result.push(emp); }
    });
  });
  return result;
}

/**
 * Returns a deduplicated list of all manager emails + names
 * (anyone who appears in the Manager Email column of Employees).
 * Sorted alphabetically by name.
 * @returns {{ email: string, name: string }[]}
 */
function getAllManagers() {
  const rows = sheetToObjects(SHEETS.EMPLOYEES);
  const seen = new Map();   // email → name

  rows.forEach(emp => {
    const email = normaliseEmail(emp['Manager Email'] || '');
    const name  = emp['Manager Name'] || email;
    if (email && !seen.has(email)) seen.set(email, name);
  });

  return Array.from(seen.entries())
    .map(([email, name]) => ({ email, name }))
    .sort((a, b) => a.name.localeCompare(b.name));
}

/**
 * Returns all active employees (no filter).
 * Used when HRBP hasn't selected any manager yet.
 * @returns {Object[]}
 */
function getAllActiveEmployees() {
  return cachedSheetToObjects(SHEETS.EMPLOYEES);
}

/**
 * For a given user email, return the depth they can see:
 *   L1 → 1  (direct reports only)
 *   L2 → 2  (direct + their reports)
 *   L3 → 99 (full subtree)
 *   HR_BP / HR_Admin → null (handled separately with manager picker)
 */
function getRoleDepth(role) {
  return { L1: 1, L2: 2, L3: 99 }[role] || null;
}
