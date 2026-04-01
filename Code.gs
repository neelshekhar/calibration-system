// ─────────────────────────────────────────────────────────────
//  Code.gs  –  Entry point: menu and top-level stubs
// ─────────────────────────────────────────────────────────────

function onOpen() {
  const ui   = SpreadsheetApp.getUi();
  let   role = null;
  try { role = getCurrentUserRole(); } catch(e) {}

  const menu = ui.createMenu('⚖️ Calibration');

  if (role === 'HR_Admin') {
    menu
      .addItem('🎛️  Manage Cycle',              'openCycleManager')
      .addSeparator()
      .addItem('📂 Import Employee Data',        'importEmployeeData')
      .addItem('📧 Send Invite Emails',          'sendL1InviteEmails')
      .addItem('⚖️  Submit / Override Ratings',  'openRatingSubmission')
      .addItem('📊 Live Distribution',           'openSidebar')
      .addItem('🔒 Lock Ratings',               'openLockDialog')
      .addItem('📤 Export Final Ratings',        'exportFinalRatings')
      .addSeparator()
      .addItem('👥 Manage Access Control',       'openAccessControlAdmin')
      .addItem('🔧 Setup / Reset Sheets',        'setupAllSheets')
      .addItem('🔒 Lock All (Close Cycle)',      'lockAllRatings')
      .addSeparator()
      .addItem('🩺 System Health Check',         'runDiagnostics')
      .addItem('🧪 Run Tests',                   'runAllTests')
      .addItem('📖 User Guide',                  'openUserGuide');

  } else if (role === 'HR_BP') {
    menu
      .addItem('📊 Live Distribution',           'openSidebar')
      .addItem('🎛️  Submission Status',          'openCycleManager')
      .addSeparator()
      .addItem('⚖️  Submit / Override Ratings',  'openRatingSubmission')
      .addItem('🔒 Lock Ratings',               'openLockDialog')
      .addItem('📤 Export Final Ratings',        'exportFinalRatings')
      .addSeparator()
      .addItem('📧 Send L1 Invite Emails',       'sendL1InviteEmails')
      .addItem('📖 User Guide',                  'openUserGuide');

  } else if (role === 'Manager') {
    menu
      .addItem('⚖️  Submit My Ratings',          'openRatingSubmission')
      .addSeparator()
      .addItem('📊 Live Distribution',           'openSidebar')
      .addItem('📖 User Guide',                  'openUserGuide');

  } else {
    // Unknown / guest: minimal menu
    menu
      .addItem('📖 User Guide',                  'openUserGuide')
      .addItem('🩺 System Health Check',         'runDiagnostics');
  }

  menu.addToUi();

  // Auto-open: show the right modal once per calendar day per user
  if (role) {
    try {
      const props   = PropertiesService.getUserProperties();
      const today   = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
      if (props.getProperty('autoOpen_date') !== today) {
        props.setProperty('autoOpen_date', today);
        if      (role === 'HR_Admin')  openCycleManager();
        else if (role === 'HR_BP')     openSidebar();
        else if (role === 'Manager')   openRatingSubmission();
      }
    } catch(e) { /* PropertiesService unavailable; skip silently */ }
  }
}

// ── Implemented stubs (delegated to their phase files) ────────
// importEmployeeData()   → ImportData.gs   (Phase 2)
// sendL1InviteEmails()   → L1Workflow.gs   (Phase 3)
// openRatingSubmission() → L1Workflow.gs   (Phase 3)
// submitRatings()        → L1Workflow.gs   (Phase 3)
// getSidebarData()       → L1Workflow.gs   (Phase 3)

// ── Implemented in Phase 4: LockExport.gs ─────────────────────
// openLockDialog()    → LockExport.gs
// getLockDialogData() → LockExport.gs
// executeLock()       → LockExport.gs
// lockAllRatings()    → LockExport.gs
// unlockEmployee()    → LockExport.gs
// exportFinalRatings()→ LockExport.gs

// ── Implemented in Phase 5: Sidebar.gs ────────────────────────
// openSidebar()        → Sidebar.gs
// openProjectorView()  → Sidebar.gs
// doGet(e)             → Sidebar.gs
// getFilterOptions()   → Sidebar.gs
// getDistributionData()→ Sidebar.gs

// ── Implemented in Phase 6 ────────────────────────────────────
// openAccessControlAdmin() → AccessControl.gs
// getAccessControlData()   → AccessControl.gs
// saveAccessControl()      → AccessControl.gs
// runDiagnostics()         → Diagnostics.gs
// getSystemHealth()        → Diagnostics.gs
// openUserGuide()          → UserGuide.gs
