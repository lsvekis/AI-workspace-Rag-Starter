/**
 * ui_docs.gs — Docs menu
 */
function onOpen() {
  // Works for Docs-bound projects
  try {
    DocumentApp.getUi()
      .createMenu('AI Tools')
      .addItem('Explain Selection', 'handleExplainSelection')
      .addSeparator()
      .addItem('Ask Document (RAG)', 'handleAskDocument')
      .addSeparator()
      .addItem('Index Active Document for RAG', 'indexActiveDocumentForRAG_menu')
      .addToUi();
  } catch (e) {
    // Ignore when running in Sheets-bound context.
  }

  // Works for Sheets-bound projects
  try {
    SpreadsheetApp.getUi()
      .createMenu('AI Dashboard')
      .addItem('Generate Insights', 'handleGenerateDashboardInsights')
      .addSeparator()
      .addItem('Init Embeddings Sheet', 'initEmbeddingsSheet')
      .addItem('Init Jobs Sheet', 'initJobsSheet')
      .addToUi();
  } catch (e) {
    // Ignore
  }
}

function indexActiveDocumentForRAG_menu() {
  try {
    const n = RAG.indexActiveDocumentForRAG();
    DocumentApp.getUi().alert(`Indexed ${n} chunks into the Embeddings sheet.`);
  } catch (err) {
    Utils.log_('index_error', { message: err.message });
    DocumentApp.getUi().alert('Indexing failed. Make sure you are bound to a Spreadsheet for storage and have run initEmbeddingsSheet().');
  }
}
