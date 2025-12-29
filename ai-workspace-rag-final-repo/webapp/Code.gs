/*******************************************************
 * WEB APP CHAT: HTML UI + server function + sessions
 * - RAG over Embeddings sheet
 * - ChatMemory per sessionId
 *
 * Deploy:
 * - Execute as: Me
 * - Access: Anyone with link (testing)
 *******************************************************/

const WA = {
  STORAGE_SPREADSHEET_ID: 'PASTE_SPREADSHEET_ID_HERE',
  TEXT_MODEL: 'gemini-2.5-flash',
  TOP_K: 4
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('RAG Chat Tester');
}

// Called by google.script.run from Index.html
function chatApi(message, sessionId) {
  const msg = String(message || '').trim();
  const sid = String(sessionId || '').trim();
  if (!msg) return { ok: false, error: 'Missing message.' };
  if (!sid) return { ok: false, error: 'Missing sessionId.' };

  ensureStorage_();

  saveChatTurn_(sid, 'user', msg);
  const memory = loadRecentChat_(sid, 10);

  const hits = search_(msg, WA.TOP_K);
  const answer = hits.length
    ? generateAnswer_(msg, hits, memory)
    : 'I don’t have that information in the provided documents.';

  saveChatTurn_(sid, 'assistant', answer);

  return {
    ok: true,
    answer,
    hits: hits.map(h => ({ score: h.score, text: h.text }))
  };
}

/* ===== Storage ===== */

function ss_() {
  const id = String(WA.STORAGE_SPREADSHEET_ID || '').trim();
  if (!id || id.includes('PASTE') || id.length < 20) {
    throw new Error('WA.STORAGE_SPREADSHEET_ID is not set to a valid spreadsheet ID.');
  }
  return SpreadsheetApp.openById(id);
}

function ensureStorage_() {
  const ss = ss_();
  initIfMissing_(ss, 'Embeddings', ['id', 'text', 'embedding_json', 'metadata_json']);
  initIfMissing_(ss, 'ChatMemory', ['session_id', 'role', 'message', 'timestamp']);
}

function initIfMissing_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
}

function saveChatTurn_(sessionId, role, message) {
  ss_().getSheetByName('ChatMemory')
    .appendRow([sessionId, role, String(message || ''), new Date().toISOString()]);
}

function loadRecentChat_(sessionId, limit) {
  const sh = ss_().getSheetByName('ChatMemory');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 4).getValues()
    .filter(r => r[0] === sessionId)
    .slice(-Math.max(1, Number(limit || 10)));
  return rows.map(r => ({ role: r[1], text: r[2] }));
}

/* ===== Gemini (v1beta) ===== */

function apiKey_() {
  const k = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!k) throw new Error('Missing GEMINI_API_KEY in Script Properties.');
  return k;
}

function generateText_(prompt) {
  const url =
    `https://generativelanguage.googleapis.com/v1beta/models/${WA.TEXT_MODEL}:generateContent` +
    `?key=${encodeURIComponent(apiKey_())}`;

  const payload = { contents: [{ parts: [{ text: String(prompt || '') }] }] };

  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
  const json = JSON.parse(res.getContentText());
  return json?.candidates?.[0]?.content?.parts?.[0]?.text || '';
}

/* ===== Embeddings + Search ===== */

function embed_(text, taskType) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-embedding-001:embedContent';
  const payload = {
    model: 'models/gemini-embedding-001',
    content: { parts: [{ text: String(text || '').trim() }] },
    taskType: String(taskType || 'RETRIEVAL_DOCUMENT')
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    headers: { 'x-goog-api-key': apiKey_() },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
  const json = JSON.parse(res.getContentText());
  return json.embedding.values;
}

function cos_(a, b) {
  let dot = 0, na = 0, nb = 0;
  for (let i = 0; i < a.length; i++) {
    dot += a[i] * b[i]; na += a[i] * a[i]; nb += b[i] * b[i];
  }
  return dot / (Math.sqrt(na) * Math.sqrt(nb));
}

function search_(query, topN) {
  const sh = ss_().getSheetByName('Embeddings');
  const last = sh.getLastRow();
  if (last < 2) return [];

  const qv = embed_(query, 'RETRIEVAL_QUERY');
  const rows = sh.getRange(2, 1, last - 1, 4).getValues();

  const scored = rows.map(([id, text, embJson, metaJson]) => {
    const v = JSON.parse(embJson);
    return { id, text, score: cos_(qv, v), meta: metaJson ? JSON.parse(metaJson) : {} };
  }).sort((a,b)=>b.score-a.score);

  return scored.slice(0, Number(topN || WA.TOP_K));
}

/* ===== RAG Answer w/ Memory ===== */

function generateAnswer_(question, hits, memory) {
  const sources = hits.map((h, i) => `Source ${i + 1}:\n${h.text}`).join('\n\n');
  const history = memory.length
    ? memory.map(t => `${String(t.role).toUpperCase()}: ${t.text}`).join('\n')
    : 'No prior conversation.';

  const prompt = `
You are a chatbot with retrieval (RAG).

Rules:
- Use ONLY Sources for factual claims.
- Use Chat history only for context.
- Cite sources using [Source #].
- If sources don't contain the answer, say: "I don’t have that information in the provided documents."
- Keep under 180 words.

Chat history:
${history}

Sources:
${sources}

User question:
${question}

Answer:
`.trim();

  return generateText_(prompt);
}

// Optional: run from editor to verify permissions/ID
function WA_testStorageAccess() {
  const ss = ss_();
  Logger.log('Opened storage spreadsheet: ' + ss.getName());
}
