/*******************************************************
 * STANDALONE: Editor-run service tests (no UI)
 * Uses a storage spreadsheet by ID for Embeddings/ChatMemory/Jobs.
 *******************************************************/

const SA = {
  STORAGE_SPREADSHEET_ID: 'PASTE_SPREADSHEET_ID_HERE',
  TEXT_MODEL: 'gemini-2.5-flash',
  TOP_K: 4
};

function SA_ss_() {
  const id = String(SA.STORAGE_SPREADSHEET_ID || '').trim();
  if (!id || id.includes('PASTE') || id.length < 20) throw new Error('Set SA.STORAGE_SPREADSHEET_ID');
  return SpreadsheetApp.openById(id);
}

function SA_apiKey_() {
  const k = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!k) throw new Error('Missing GEMINI_API_KEY in Script Properties.');
  return k;
}

function SA_initStorage() {
  const ss = SA_ss_();
  init_(ss, 'Embeddings', ['id', 'text', 'embedding_json', 'metadata_json']);
  init_(ss, 'ChatMemory', ['session_id', 'role', 'message', 'timestamp']);
  init_(ss, 'Jobs', ['job_id','type','status','input','output','error','created_at','updated_at']);
  Logger.log('Initialized storage sheets.');
}

function init_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  sh.setFrozenRows(1);
}

/* ===== Gemini (v1beta) ===== */
function SA_generateText(prompt) {
  const url =
    `https://generativelanguage.googleapis.com/v1beta/models/${SA.TEXT_MODEL}:generateContent` +
    `?key=${encodeURIComponent(SA_apiKey_())}`;
  const payload = { contents: [{ parts: [{ text: String(prompt || '') }] }] };

  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
  const json = JSON.parse(res.getContentText());
  return json?.candidates?.[0]?.content?.parts?.[0]?.text || '';
}

/* ===== Embeddings (v1beta) ===== */
function SA_embed(text, taskType) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/gemini-embedding-001:embedContent';
  const payload = {
    model: 'models/gemini-embedding-001',
    content: { parts: [{ text: String(text || '').trim() }] },
    taskType: String(taskType || 'RETRIEVAL_DOCUMENT')
  };

  const res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    headers: { 'x-goog-api-key': SA_apiKey_() },
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });

  if (res.getResponseCode() >= 300) throw new Error(res.getContentText());
  const json = JSON.parse(res.getContentText());
  return json.embedding.values;
}

function SA_cos(a, b) {
  let dot = 0, na = 0, nb = 0;
  for (let i = 0; i < a.length; i++) {
    dot += a[i] * b[i]; na += a[i] * a[i]; nb += b[i] * b[i];
  }
  return dot / (Math.sqrt(na) * Math.sqrt(nb));
}

/* ===== Index + Search ===== */
function SA_indexSample() {
  const ss = SA_ss_();
  const sh = ss.getSheetByName('Embeddings');

  const texts = [
    'Refunds are available within 14 calendar days of purchase.',
    'Refunds are processed in 5–10 business days after approval.',
    'Pro plan costs $49/month and includes 100 AI actions per day.',
    'If sources do not contain the answer, the assistant must refuse.'
  ];

  const rows = texts.map((t, i) => [
    'sample_' + Date.now() + '_' + i,
    t,
    JSON.stringify(SA_embed(t, 'RETRIEVAL_DOCUMENT')),
    JSON.stringify({ source: 'sample' })
  ]);

  sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  Logger.log('Indexed sample texts: ' + rows.length);
}

function SA_search(query, topN) {
  const ss = SA_ss_();
  const sh = ss.getSheetByName('Embeddings');
  const last = sh.getLastRow();
  if (last < 2) return [];

  const qv = SA_embed(query, 'RETRIEVAL_QUERY');
  const rows = sh.getRange(2, 1, last - 1, 4).getValues();

  const scored = rows.map(([id, text, embJson, metaJson]) => {
    const v = JSON.parse(embJson);
    return { id, text, score: SA_cos(qv, v), meta: metaJson ? JSON.parse(metaJson) : {} };
  }).sort((a,b)=>b.score-a.score);

  return scored.slice(0, topN || SA.TOP_K);
}

function SA_ragAnswer(question) {
  const hits = SA_search(question, SA.TOP_K);
  if (!hits.length) return 'I don’t have that information in the provided documents.';

  const sources = hits.map((h, i) => `Source ${i + 1}:\n${h.text}`).join('\n\n');
  const prompt = `
Rules:
- Use ONLY the sources.
- Cite using [Source #].
- If not present, say you don’t have the information.

Sources:
${sources}

Question:
${question}

Answer:
`.trim();

  return SA_generateText(prompt);
}

function SA_runAll() {
  SA_initStorage();
  SA_indexSample();
  Logger.log(JSON.stringify(SA_search('What is the refund window?', 3), null, 2));
  Logger.log(SA_ragAnswer('What is the Pro plan price and what does it include?'));
}
