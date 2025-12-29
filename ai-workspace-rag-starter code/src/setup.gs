/**
 * SETUP + DEMOS
 * Run these from the Apps Script editor.
 */

function setGeminiApiKey() {
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', 'PASTE_YOUR_KEY_HERE');
}

/** Creates/clears the Embeddings sheet for vector storage. */
function initEmbeddingsSheet() {
  Storage.initEmbeddingsSheet();
}

/** Creates/clears the ChatMemory sheet. */
function initChatMemorySheet() {
  Storage.initChatMemorySheet();
}

/** Creates/clears the Jobs sheet (optional async pattern). */
function initJobsSheet() {
  Storage.initJobsSheet();
}

/** Demo: indexes a few sample strings into the Embeddings sheet. */
function demoIndexSampleTexts() {
  Storage.initEmbeddingsSheet();
  const texts = [
    'How do I reset my password?',
    'How to change billing details and update payment method',
    'JavaScript closures explained with examples',
    'Troubleshooting Apps Script authorization errors',
    'How to set up an Apps Script trigger'
  ];
  RAG.indexTextsToSheet(texts);
  Logger.log('Indexed sample texts.');
}

/** Demo: semantic search in the Embeddings sheet. */
function demoSemanticSearch() {
  const results = RAG.semanticSearchSheet('How do I update my credit card for billing?', 3);
  Logger.log(JSON.stringify(results, null, 2));
}
