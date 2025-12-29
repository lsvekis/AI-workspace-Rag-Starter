/**
 * ui_sheets.gs — Sheets menu only (optional separate file; menu is also created in ui_docs.gs)
 * If you prefer separate menus per host, keep this and remove Sheets menu from ui_docs.gs.
 */
function onOpenSheets() {
  SpreadsheetApp.getUi()
    .createMenu('AI Dashboard')
    .addItem('Generate Insights', 'handleGenerateDashboardInsights')
    .addSeparator()
    .addItem('Init Embeddings Sheet', 'initEmbeddingsSheet')
    .addItem('Init Jobs Sheet', 'initJobsSheet')
    .addToUi();
}
