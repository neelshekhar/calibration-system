// ─────────────────────────────────────────────────────────────
//  Constants.gs  –  All shared constants for Calibration System
//  Phase 1: Foundation
// ─────────────────────────────────────────────────────────────

const SHEETS = {
  CONFIG:          'Config',
  ACCESS_CONTROL:  'Access_Control',
  EMPLOYEE_MASTER: 'Employee_Master_Raw',
  EMPLOYEES:       'Employees',
  RATINGS:         'Ratings',
  AUDIT_LOG:       'Audit_Log',
  DISTRIBUTION:    'Distribution',
  IMPORT_STAGING:  'Import_Staging'
};

// Rating definitions
const RATING_CODES  = ['OP', 'EE', 'ME', 'MSE', 'DNME'];
const RATING_LABELS = {
  OP:   'Outstanding Performer',
  EE:   'Exceeds Expectations',
  ME:   'Meets Expectations',
  MSE:  'Meets Some Expectations',
  DNME: 'Does Not Meet Expectations'
};
const TIER_OF = {
  OP: 'Top', EE: 'Top',
  ME: 'Core',
  MSE: 'Low', DNME: 'Low'
};

// Soft distribution targets (%)
const DEFAULT_TARGETS = {
  Top:  30,
  Core: 60,
  Low:  10
};

// Columns written to Employee_Master_Raw on import.
// Row_Status flags superseded rows when an Employee ID is re-imported.
const MASTER_HEADERS = [
  'Employee ID', 'Name', 'Department', 'Team', 'Designation', 'Band',
  'Location', 'Employee Email', 'Manager Email', 'Manager Name', 'Start Date',
  'Self_Rating', 'Manager_Rating', 'Promotion_Rec',
  'Oct_25_Rating', 'Apr_25_Rating', 'Last_Promotion', 'ME_Score', 'NPS_Score',
  'Import_Timestamp', 'Import_Batch', 'Row_Status'
];

// Columns written to the clean Employees sheet (no audit metadata)
const EMPLOYEES_HEADERS = [
  'Employee ID', 'Name', 'Department', 'Team', 'Designation', 'Band',
  'Location', 'Employee Email', 'Manager Email', 'Manager Name', 'Start Date',
  'Self_Rating', 'Manager_Rating', 'Promotion_Rec',
  'Oct_25_Rating', 'Apr_25_Rating', 'Last_Promotion', 'ME_Score', 'NPS_Score'
];

// Required columns that must be present in any uploaded file
const REQUIRED_IMPORT_COLS = [
  'Employee ID', 'Name', 'Department', 'Designation', 'Manager Email'
];

// Full column set for the Ratings sheet
const RATINGS_HEADERS = [
  // Identity (copied from Employee_Master_Raw; read-only)
  'EmpID', 'Name', 'Department', 'Team', 'Band', 'Designation',
  'Location', 'Manager Name', 'Manager Email',
  // HRIS data (imported from HR system; read-only)
  'Self_Rating',     // Employee self-rating from the appraisal tool
  'Manager_Rating',  // Manager's rating submitted on the HRIS system
  'Oct_25_Rating', 'Apr_25_Rating', 'Last_Promotion', 'ME_Score', 'NPS_Score',
  // Calibration — Manager submissions
  'L1_Rating', 'L1_Submitter', 'L1_Timestamp', 'L1_Status',
  // Calibration — L2/L3 (legacy columns kept for backward compat)
  'L2_Rating', 'L2_Submitter', 'L2_Timestamp', 'L2_Override_Flag',
  'L3_Rating', 'L3_Submitter', 'L3_Timestamp', 'L3_Locked',
  // Calibration — HR override
  'HR_BP_Rating', 'HR_BP_Submitter', 'HR_BP_Timestamp',
  // Promotion recommendation (captured during calibration)
  'Promotion_Rec', 'Promotion_Submitter', 'Promotion_Timestamp',
  // Computed final
  'Final_Rating'
];

// Audit log columns (append-only; never deleted or updated)
const AUDIT_HEADERS = [
  'Timestamp', 'Editor Email', 'Editor Role',
  'Employee ID', 'Employee Name', 'Designation',
  'Level', 'Old Rating', 'New Rating', 'Notes'
];

// Access level names (used as column headers in Access_Control)
const ACCESS_LEVELS = ['L1_Panelists', 'L2_Panelists', 'L3_Panelists', 'HR_BP', 'HR_Admin'];

// Colours used across sheet formatting
const COLOURS = {
  orange:     '#FC8019',
  headerBg:   '#1A1814',
  headerFg:   '#FFFFFF',
  altRow:     '#F9F6F2',
  sectionBg:  '#FFF3E0',
  green:      '#1A8A4A',
  amber:      '#F59E0B',
  red:        '#DC2626',
  lightGreen: '#D1FAE5',
  lightAmber: '#FEF3C7',
  lightRed:   '#FEE2E2',
  locked:     '#E5E7EB'
};
