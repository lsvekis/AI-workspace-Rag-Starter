/**
 * storage.gs — Sheets + Properties + Cache
 */
const Storage = (() => {
  const EMB_SHEET = 'Embeddings';
  const CHAT_SHEET = 'ChatMemory';
  const JOBS_SHEET = 'Jobs';

  function getApiKey_() {
    const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
    if (!key) throw new Error('Missing GEMINI_API_KEY in Script Properties.');
    return key;
  }

  function initEmbeddingsSheet() {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(EMB_SHEET);
    if (!sh) sh = ss.insertSheet(EMB_SHEET);
    sh.clear();
    sh.getRange(1, 1, 1, 4).setValues([['id', 'text', 'embedding_json', 'metadata_json']]);
    sh.setFrozenRows(1);
  }

  function getEmbeddingsSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(EMB_SHEET);
    if (!sh) throw new Error(`Missing sheet "${EMB_SHEET}". Run initEmbeddingsSheet().`);
    return sh;
  }

  function initChatMemorySheet() {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(CHAT_SHEET);
    if (!sh) sh = ss.insertSheet(CHAT_SHEET);
    sh.clear();
    sh.getRange(1, 1, 1, 4).setValues([['session_id', 'role', 'message', 'timestamp']]);
    sh.setFrozenRows(1);
  }

  function getChatSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(CHAT_SHEET);
    if (!sh) throw new Error(`Missing sheet "${CHAT_SHEET}". Run initChatMemorySheet().`);
    return sh;
  }

  function saveChatMessage(sessionId, role, message) {
    const sh = getChatSheet_();
    sh.appendRow([sessionId, role, message, new Date().toISOString()]);
  }

  function loadRecentChatMessages(sessionId, limit) {
    const sh = getChatSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];
    const data = sh.getRange(2, 1, lastRow - 1, 4).getValues();
    const msgs = data.filter(r => r[0] === sessionId).slice(-Number(limit || 6));
    return msgs.map(r => ({ role: r[1], text: r[2] }));
  }

  function initJobsSheet() {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(JOBS_SHEET);
    if (!sh) sh = ss.insertSheet(JOBS_SHEET);
    sh.clear();
    sh.getRange(1, 1, 1, 8).setValues([[
      'job_id','type','status','input','output','error','created_at','updated_at'
    ]]);
    sh.setFrozenRows(1);
  }

  function getJobsSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(JOBS_SHEET);
    if (!sh) throw new Error(`Missing sheet "${JOBS_SHEET}". Run initJobsSheet().`);
    return sh;
  }

  function cacheGet_(key) {
    return CacheService.getScriptCache().get(key);
  }

  function cachePut_(key, value, ttlSeconds) {
    CacheService.getScriptCache().put(key, value, ttlSeconds || 300);
  }

  return {
    getApiKey_,
    initEmbeddingsSheet,
    getEmbeddingsSheet_,
    initChatMemorySheet,
    saveChatMessage,
    loadRecentChatMessages,
    initJobsSheet,
    getJobsSheet_,
    cacheGet_,
    cachePut_,
    EMB_SHEET,
    CHAT_SHEET,
    JOBS_SHEET
  };
})();
