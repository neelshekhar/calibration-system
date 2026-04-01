// ─────────────────────────────────────────────────────────────
//  Tests.gs  –  Automated test suite
//  Run via: Calibration Tools → 🧪 Run System Tests
// ─────────────────────────────────────────────────────────────

function runAllTests() {
  const results = [];

  function test(name, fn) {
    try {
      const r = fn();
      results.push({ pass: r.pass, name, message: r.message });
    } catch (e) {
      results.push({ pass: false, name, message: 'Exception: ' + e.message });
    }
  }

  test('All required sheets exist',            t_sheetsExist);
  test('Config has required keys',             t_configKeys);
  test('getFilterOptions returns arrays',      t_filterOptionsStructure);
  test('Filter options are non-empty strings', t_filterOptionsStrings);
  test('Band filter (type coercion)',          t_bandFilterCoercion);
  test('Dept filter narrows results',          t_deptFilter);
  test('Designation filter narrows results',   t_designationFilter);
  test('Location filter narrows results',      t_locationFilter);
  test('Multiple filters narrow further',      t_multipleFilters);
  test('No filter = all active employees',     t_noFilterReturnsAll);
  test('Distribution pcts sum ≤ 100',          t_distributionMath);
  test('Unrated count consistent',             t_unratedCount);
  test('buildManagerIndex returns object',     t_managerIndex);
  test('getSubtreeEmployees depth=1',          t_subtreeDepth1);
  test('Filter options match data',            t_filterValuesMustExist);

  const passed = results.filter(r => r.pass).length;
  const failed = results.filter(r => !r.pass).length;

  const lines = results.map(r =>
    (r.pass ? '✅' : '❌') + ' ' + r.name + '\n    ' + r.message
  );

  Logger.log('=== TEST RESULTS ===\n' + lines.join('\n\n'));

  const display = lines.join('\n\n');
  SpreadsheetApp.getUi().alert(
    `Tests: ${passed} passed · ${failed} failed`,
    display.length > 1200
      ? display.substring(0, 1200) + '\n…(see Apps Script Logs for full output)'
      : display,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

// ─────────────────────────────────────────────────────────────
//  Individual tests
// ─────────────────────────────────────────────────────────────

function t_sheetsExist() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const missing = Object.values(SHEETS).filter(name => !ss.getSheetByName(name));
  return missing.length === 0
    ? pass(`All ${Object.values(SHEETS).length} sheets present`)
    : fail(`Missing sheets: ${missing.join(', ')}`);
}

function t_configKeys() {
  const required = ['Cycle_Name','Cycle_Status'];
  const missing  = required.filter(k => {
    const v = getConfigValue(k);
    return v === null || v === undefined || v === '';
  });
  return missing.length === 0
    ? pass('Cycle_Name and Cycle_Status set')
    : fail(`Missing or empty config keys: ${missing.join(', ')}`);
}

function t_filterOptionsStructure() {
  const opts = getFilterOptions();
  const required = ['depts','bands','designations','locations'];
  const missing  = required.filter(k => !Array.isArray(opts[k]));
  return missing.length === 0
    ? pass(`All 4 filter arrays returned (depts:${opts.depts.length}, bands:${opts.bands.length}, designations:${opts.designations.length}, locations:${opts.locations.length})`)
    : fail(`Missing arrays: ${missing.join(', ')}`);
}

function t_filterOptionsStrings() {
  const opts = getFilterOptions();
  const allVals = [...opts.depts, ...opts.bands, ...opts.designations, ...opts.locations];
  if (allVals.length === 0) return pass('No filter options yet (no employees imported)');
  const nonStrings = allVals.filter(v => typeof v !== 'string');
  return nonStrings.length === 0
    ? pass(`All ${allVals.length} filter values are strings`)
    : fail(`${nonStrings.length} non-string values found: ${nonStrings.slice(0,5).join(', ')}`);
}

function t_bandFilterCoercion() {
  // Directly test that band filter comparison handles number vs string
  const opts = getFilterOptions();
  if (opts.bands.length === 0) return pass('No bands in data — skipped');

  const testBand = opts.bands[0];
  const result   = getDistributionData({ band: testBand });
  const total    = getDistributionData({});

  if (result.employeeList === undefined) return fail('employeeList missing from response');

  const filtered = result.employeeList.length;
  const all      = total.employeeList.length;

  return filtered > 0
    ? pass(`Band="${testBand}": ${filtered} employees (of ${all} total) — filter working`)
    : fail(`Band="${testBand}": returned 0 employees — possible type coercion issue`);
}

function t_deptFilter() {
  const opts = getFilterOptions();
  if (opts.depts.length === 0) return pass('No depts in data — skipped');

  const testDept = opts.depts[0];
  const filtered = getDistributionData({ dept: testDept }).employeeList.length;
  const all      = getDistributionData({}).employeeList.length;

  return filtered > 0 && filtered <= all
    ? pass(`Dept="${testDept}": ${filtered}/${all} employees`)
    : fail(`Dept="${testDept}": returned ${filtered} (total: ${all}) — filter may not be working`);
}

function t_designationFilter() {
  const opts = getFilterOptions();
  if (opts.designations.length === 0) return pass('No designations in data — skipped');

  const testDesig = opts.designations[0];
  const filtered  = getDistributionData({ designation: testDesig }).employeeList.length;
  const all       = getDistributionData({}).employeeList.length;

  return filtered > 0 && filtered <= all
    ? pass(`Designation="${testDesig}": ${filtered}/${all} employees`)
    : fail(`Designation="${testDesig}": returned ${filtered} (total: ${all})`);
}

function t_locationFilter() {
  const opts = getFilterOptions();
  if (opts.locations.length === 0) return pass('No locations in data — skipped');

  const testLoc  = opts.locations[0];
  const filtered = getDistributionData({ location: testLoc }).employeeList.length;
  const all      = getDistributionData({}).employeeList.length;

  return filtered > 0 && filtered <= all
    ? pass(`Location="${testLoc}": ${filtered}/${all} employees`)
    : fail(`Location="${testLoc}": returned ${filtered} (total: ${all})`);
}

function t_multipleFilters() {
  const opts = getFilterOptions();
  if (opts.depts.length === 0 || opts.bands.length === 0) return pass('Insufficient data — skipped');

  const dept    = opts.depts[0];
  const band    = opts.bands[0];
  const single  = getDistributionData({ dept }).employeeList.length;
  const combined= getDistributionData({ dept, band }).employeeList.length;

  return combined <= single
    ? pass(`Dept+Band filter: ${combined} ≤ Dept-only: ${single} ✓`)
    : fail(`Dept+Band filter: ${combined} > Dept-only: ${single} — combining filters should narrow results`);
}

function t_noFilterReturnsAll() {
  const all      = getAllActiveEmployees().length;
  const fromDist = getDistributionData({}).employeeList.length;

  return all === fromDist
    ? pass(`Both return ${all} employees`)
    : fail(`getAllActiveEmployees=${all} vs getDistributionData={}=${fromDist} — mismatch`);
}

function t_distributionMath() {
  const data = getDistributionData({});
  const dist = data.distribution;
  if (!dist || dist.total === 0) return pass('No employees — skipped');

  const sumPct = (dist.pct.OP||0) + (dist.pct.EE||0) + (dist.pct.ME||0) +
                 (dist.pct.MSE||0) + (dist.pct.DNME||0);
  const sumCnt = (dist.counts.OP||0) + (dist.counts.EE||0) + (dist.counts.ME||0) +
                 (dist.counts.MSE||0) + (dist.counts.DNME||0);

  if (Math.abs(sumPct - 100) > 5 && dist.rated > 0) {
    return fail(`Rating %s sum to ${sumPct}% — should be ~100%`);
  }
  if (sumCnt + dist.unrated !== dist.total) {
    return fail(`Counts sum: ${sumCnt} + ${dist.unrated} unrated = ${sumCnt+dist.unrated}, but total = ${dist.total}`);
  }
  return pass(`Total=${dist.total}, Rated=${dist.rated}, Unrated=${dist.unrated}, sum checks out`);
}

function t_unratedCount() {
  const data = getDistributionData({});
  const dist = data.distribution;
  if (!dist || dist.total === 0) return pass('No employees — skipped');

  const expected = dist.total - (
    (dist.counts.OP||0)+(dist.counts.EE||0)+(dist.counts.ME||0)+
    (dist.counts.MSE||0)+(dist.counts.DNME||0)
  );
  return expected === dist.unrated
    ? pass(`Unrated = ${dist.unrated} (total ${dist.total} - rated ${dist.rated})`)
    : fail(`Unrated mismatch: computed ${expected} but dist.unrated=${dist.unrated}`);
}

function t_managerIndex() {
  const idx = buildManagerIndex();
  if (typeof idx !== 'object') return fail('buildManagerIndex did not return an object');
  const keys = Object.keys(idx);
  if (keys.length === 0) return pass('Manager index empty (no employees imported yet)');
  const sample = idx[keys[0]];
  return Array.isArray(sample) && sample.length > 0
    ? pass(`${keys.length} managers in index, e.g. "${keys[0]}" → ${sample.length} direct report(s)`)
    : fail(`Manager index structure unexpected for key "${keys[0]}"`);
}

function t_subtreeDepth1() {
  const idx = buildManagerIndex();
  const keys = Object.keys(idx);
  if (keys.length === 0) return pass('No managers — skipped');

  const mgr    = keys[0];
  const direct = getSubtreeEmployees(mgr, 1);
  const all    = getSubtreeEmployees(mgr, 99);

  return direct.length <= all.length
    ? pass(`depth=1: ${direct.length} employees; depth=99: ${all.length} employees for ${mgr}`)
    : fail(`depth=1 (${direct.length}) > depth=99 (${all.length}) — should not happen`);
}

function t_filterValuesMustExist() {
  // Every value in the filter dropdowns must exist in the actual employee data
  const opts      = getFilterOptions();
  const all       = getDistributionData({});
  const employees = all.employeeList;
  if (employees.length === 0) return pass('No employees — skipped');

  const str = v => String(v == null ? '' : v).trim();

  const deptVals  = new Set(employees.map(e => str(e.dept)));
  const bandVals  = new Set(employees.map(e => str(e.band)));
  const desigVals = new Set(employees.map(e => str(e.designation)));

  const badDepts  = opts.depts.filter(d => !deptVals.has(d));
  const badBands  = opts.bands.filter(b => !bandVals.has(b));
  const badDesigs = opts.designations.filter(d => !desigVals.has(d));

  const issues = [
    ...badDepts.map(d  => `dept "${d}"`),
    ...badBands.map(b  => `band "${b}"`),
    ...badDesigs.map(d => `designation "${d}"`)
  ];

  return issues.length === 0
    ? pass(`All filter option values exist in employee data`)
    : fail(`Filter values not found in data: ${issues.slice(0,5).join(', ')}`);
}

// ─────────────────────────────────────────────────────────────
//  Helpers
// ─────────────────────────────────────────────────────────────
function pass(msg) { return { pass: true,  message: msg }; }
function fail(msg) { return { pass: false, message: msg }; }
