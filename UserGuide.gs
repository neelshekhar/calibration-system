// ─────────────────────────────────────────────────────────────
//  UserGuide.gs  –  Phase 6: How to Use This System
// ─────────────────────────────────────────────────────────────

function openUserGuide() {
  const html = HtmlService.createHtmlOutputFromFile('UserGuideView')
    .setTitle('How to Use the Calibration System')
    .setWidth(9999)
    .setHeight(9999);
  SpreadsheetApp.getUi().showModalDialog(html, '📖 Calibration System — User Guide');
}
