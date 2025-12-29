/*******************************************************
 * SHEETS-BOUND: AI Workspace Tester (RAG + Memory + Dashboards)
 * - Text: gemini-2.5-flash (v1beta)
 * - Embeddings: gemini-embedding-001 (v1beta)
 * - Storage: Active Spreadsheet (Embeddings / ChatMemory / Jobs)
 *******************************************************/

const CFG = {
  TEXT_MODEL: 'gemini-2.5-flash',
  TOP_K: 4
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI Workspace')
    .addItem('Setup: Init Storage Sheets', 'S_setupInit')
    .addSeparator()
    .addItem('Seed: Create Metrics Sample', 'S_seedMetricsSample')
    .addSeparator()
    .addItem('Index: Sheet Range for RAG', 'S_uiIndexRange')
    .addItem('Search: Semantic Search (Top 5)', 'S_uiSemanticSearch')
    .addItem('Chat: Ask Sheet (RAG + Memory)', 'S_uiChatAsk')
    .addSeparator()
    .addItem('Dashboard: Generate Insights', 'S_uiDashboardInsights')
    .addSeparator()
    .addItem('Jobs: Create Demo Job', 'S_uiCreateDemoJob')
    .addItem('Jobs: Process Pending Now', 'processPendingJobs')
    .addSeparator()
    .addItem('Quick Test: Gemini Ping', 'S_testGeminiPing')
    .addItem('Quick Test: Embedding Ping', 'S_testEmbeddingPing')
    .addItem('Validate: Embeddings Sheet', 'S_validateEmbeddingsSheet')
    .addToUi();
}

/* =========================
 * Storage
 * ========================= */

const Storage = (() => {
  const EMB = 'Embeddings';
  const CHAT = 'ChatMemory';
  const JOBS = 'Jobs';

  function apiKey_() {
    const key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
    if (!key) throw new Error('Missing GEMINI_API_KEY in Script Properties.');
    return key;
  }

  function initAll() {
    initSheet_(EMB, ['id', 'text', 'embedding_json', 'metadata_json']);
    initSheet_(CHAT, ['session_id', 'role', 'message', 'timestamp']);
    initSheet_(JOBS, ['job_id','type','status','input','output','error','created_at','updated_at']);
  }

  function initSheet_(name, headers) {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.clear();
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }

  function embSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(EMB);
    if (!sh) throw new Error('Embeddings sheet missing. Run Setup.');
    return sh;
  }

  function chatSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(CHAT);
    if (!sh) throw new Error('ChatMemory sheet missing. Run Setup.');
    return sh;
  }

  function jobsSheet_() {
    const sh = SpreadsheetApp.getActive().getSheetByName(JOBS);
    if (!sh) throw new Error('Jobs sheet missing. Run Setup.');
    return sh;
  }

  function saveChatTurn(sessionId, role, message) {
    chatSheet_().appendRow([sessionId, role, String(message || ''), new Date().toISOString()]);
  }

  function loadRecentChat(sessionId, limit) {
    const sh = chatSheet_();
    const last = sh.getLastRow();
    if (last < 2) return [];
    const rows = sh.getRange(2, 1, last - 1, 4).getValues();
    const filtered = rows.filter(r => r[0] === sessionId).slice(-Math.max(1, Number(limit || 10)));
    return filtered.map(r => ({ role: r[1], text: r[2], ts: r[3] }));
  }

  return { apiKey_, initAll, embSheet_, jobsSheet_, saveChatTurn, loadRecentChat };
})();

/* =========================
 * Gemini (Text) — v1beta
 * ========================= */

const Gemini = (() => {
  function generateText(prompt, opts = {}) {
    const apiKey = Storage.apiKey_();
    const url =
      `https://generativelanguage.googleapis.com/v1beta/models/${CFG.TEXT_MODEL}:generateContent` +
      `?key=${encodeURIComponent(apiKey)}`;

    const payload = { contents: [{ parts: [{ text: String(prompt || '') }] }] };

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const body = res.getContentText();
    if (code >= 300) throw new Error(`Gemini error (${code}): ${body}`);

    const json = JSON.parse(body);
    const text = json?.candidates?.[0]?.content?.parts?.[0]?.text;
    if (!text) throw new Error('Gemini returned no text.');
    const maxChars = opts.maxChars || 2000;
    return text.length > maxChars ? text.slice(0, maxChars) + '…' : text;
  }

  return { generateText };
})();

/* =========================
 * Embeddings — v1beta
 * ========================= */

const Embeddings = (() => {
  function embedText(text, opts = {}) {
    const apiKey = Storage.apiKey_();
    const clean = String(text || '').trim();
    if (!clean) throw new Error('Text to embed is empty.');

    const url =
      'https://generativelanguage.googleapis.com/v1beta/models/gemini-embedding-001:embedContent';

    const taskType = String(opts.taskType || 'RETRIEVAL_DOCUMENT');

    const payload = {
      model: 'models/gemini-embedding-001',
      content: { parts: [{ text: clean }] },
      taskType
    };

    // IMPORTANT: title is ONLY allowed for RETRIEVAL_DOCUMENT.
    if (taskType === 'RETRIEVAL_DOCUMENT' && opts.title) {
      payload.title = String(opts.title);
    }

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const code = res.getResponseCode();
    const body = res.getContentText();
    if (code >= 300) throw new Error(`Embedding error (${code}): ${body}`);

    const json = JSON.parse(body);
    const values = json?.embedding?.values;
    if (!values || !Array.isArray(values)) throw new Error('No embedding values returned.');
    return values;
  }

  function cosine(a, b) {
    let dot = 0, na = 0, nb = 0;
    for (let i = 0; i < a.length; i++) {
      dot += a[i] * b[i];
      na += a[i] * a[i];
      nb += b[i] * b[i];
    }
    if (na === 0 || nb === 0) return 0;
    return dot / (Math.sqrt(na) * Math.sqrt(nb));
  }

  return { embedText, cosine };
})();

/* =========================
 * Vector Store (Sheet) — Index + Search
 * ========================= */

const VectorStore = (() => {
  function indexTextChunks(chunks, metadataBase) {
    const sh = Storage.embSheet_();
    const now = Date.now();
    const rows = chunks
      .filter(t => String(t || '').trim())
      .map((t, i) => {
        const text = String(t).trim();
        const emb = Embeddings.embedText(text, { taskType: 'RETRIEVAL_DOCUMENT' });
        const meta = Object.assign({}, metadataBase || {}, { indexedAt: new Date().toISOString() });
        return [`chunk_${now}_${i}`, text, JSON.stringify(emb), JSON.stringify(meta)];
      });

    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    return rows.length;
  }

  function search(query, topN) {
    const qVec = Embeddings.embedText(query, { taskType: 'RETRIEVAL_QUERY' });
    const sh = Storage.embSheet_();
    const last = sh.getLastRow();
    if (last < 2) return [];

    const rows = sh.getRange(2, 1, last - 1, 4).getValues();
    const scored = rows.map(([id, text, embJson, metaJson]) => {
      const vec = JSON.parse(embJson);
      const score = Embeddings.cosine(qVec, vec);
      return { id, text, score, metadata: metaJson ? JSON.parse(metaJson) : {} };
    });

    scored.sort((a, b) => b.score - a.score);
    return scored.slice(0, Number(topN || 5));
  }

  return { indexTextChunks, search };
})();

/* =========================
 * RAG + Memory (Sheets)
 * ========================= */

const RagChat = (() => {
  function buildPrompt(question, hits, memoryTurns) {
    const sources = hits.map((h, i) => `Source ${i + 1}:
${h.text}`).join('

');
    const memory = (memoryTurns && memoryTurns.length)
      ? memoryTurns.map(t => `${String(t.role).toUpperCase()}: ${t.text}`).join('
')
      : 'No prior conversation.';

    return `
You are an assistant inside a spreadsheet-based app.

Rules:
- Use ONLY the Sources for factual claims.
- Use Chat history only for context (preferences, follow-ups).
- Cite sources using [Source #].
- If sources don't contain the answer, say: "I don’t have that information in the provided documents."
- Keep under 180 words.

Chat history:
${memory}

Sources:
${sources}

Question:
${question}

Answer:
`.trim();
  }

  function answer(sessionId, question) {
    const memory = Storage.loadRecentChat(sessionId, 10);
    const hits = VectorStore.search(question, CFG.TOP_K);
    if (!hits.length) return 'I don’t have that information in the provided documents.';
    const prompt = buildPrompt(question, hits, memory);
    return Gemini.generateText(prompt, { maxChars: 2000 });
  }

  return { answer };
})();

/* =========================
 * Dashboard Insights
 * ========================= */

function S_uiDashboardInsights() {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Metrics');
    if (!sh) throw new Error('Missing "Metrics" sheet. Use Seed: Create Metrics Sample.');

    const values = sh.getDataRange().getValues();
    const headers = values[0];
    const rows = values.slice(1).map(r => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = r[i]);
      return obj;
    });

    const prompt = `
You are an analytics assistant.

Rules:
- Do NOT calculate new numbers.
- Use only the provided rows.
- Explain trends in plain language.
- Label hypotheses vs facts.

Data:
${JSON.stringify(rows, null, 2)}

Return:
1) Summary (2-4 sentences)
2) Notable changes/anomalies (bullets)
3) 2-3 investigation questions (bullets)
`.trim();

    SpreadsheetApp.getUi().alert(Gemini.generateText(prompt, { maxChars: 2000 }));
  } catch (e) {
    SpreadsheetApp.getUi().alert('Insights failed:
' + e.message);
  }
}

/* =========================
 * Jobs Queue (Optional)
 * ========================= */

function S_uiCreateDemoJob() {
  try {
    const sh = Storage.jobsSheet_();
    const jobId = 'job_' + Date.now();
    sh.appendRow([jobId, 'rag_answer', 'pending', JSON.stringify({ q: 'Summarize what RAG is.' }), '', '', new Date().toISOString(), new Date().toISOString()]);
    SpreadsheetApp.getUi().alert('Created job: ' + jobId + '
Run: Jobs → Process Pending Now');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Create job failed:
' + e.message);
  }
}

function processPendingJobs() {
  const sh = Storage.jobsSheet_();
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const status = data[i][2];
    if (status !== 'pending') continue;

    const jobId = data[i][0];
    const type = data[i][1];
    const input = JSON.parse(data[i][3] || '{}');

    try {
      sh.getRange(i + 1, 3).setValue('running');
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());

      let output = '';
      if (type === 'rag_answer') {
        const sessionId = 'job:' + jobId;
        output = RagChat.answer(sessionId, String(input.q || ''));
      } else {
        throw new Error('Unknown job type: ' + type);
      }

      sh.getRange(i + 1, 5).setValue(output);
      sh.getRange(i + 1, 3).setValue('complete');
      sh.getRange(i + 1, 6).setValue('');
    } catch (e) {
      sh.getRange(i + 1, 6).setValue(e.message);
      sh.getRange(i + 1, 3).setValue('failed');
    } finally {
      sh.getRange(i + 1, 8).setValue(new Date().toISOString());
    }
  }
}

/* =========================
 * UI Helpers
 * ========================= */

function S_setupInit() {
  try {
    Storage.initAll();
    SpreadsheetApp.getUi().alert('Initialized Embeddings, ChatMemory, Jobs sheets.');
  } catch (e) {
    SpreadsheetApp.getUi().alert('Setup failed:
' + e.message);
  }
}

function S_seedMetricsSample() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Metrics');
  if (!sh) sh = ss.insertSheet('Metrics');
  sh.clear();
  sh.getRange(1, 1, 1, 4).setValues([['Week', 'Users', 'Revenue', 'Conversions']]);
  sh.getRange(2, 1, 4, 4).setValues([
    ['W1', 1200, 3400, 48],
    ['W2', 1350, 3600, 51],
    ['W3', 1100, 2900, 39],
    ['W4', 1600, 4200, 60]
  ]);
  sh.setFrozenRows(1);
  SpreadsheetApp.getUi().alert('Seeded Metrics sample.');
}

function S_uiIndexRange() {
  const ui = SpreadsheetApp.getUi();
  const sheetResp = ui.prompt('Index Range', 'Sheet name (e.g., FAQ):', ui.ButtonSet.OK_CANCEL);
  if (sheetResp.getSelectedButton() !== ui.Button.OK) return;
  const sheetName = sheetResp.getResponseText().trim();

  const rangeResp = ui.prompt('Index Range', 'A1 range (e.g., A1:D50):', ui.ButtonSet.OK_CANCEL);
  if (rangeResp.getSelectedButton() !== ui.Button.OK) return;
  const a1 = rangeResp.getResponseText().trim();

  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(sheetName);
    if (!sh) throw new Error('Sheet not found: ' + sheetName);

    const values = sh.getRange(a1).getDisplayValues();
    const chunks = values
      .filter(r => r.join('').trim())
      .map(r => r.join(' | '));

    const n = VectorStore.indexTextChunks(chunks, { source: 'sheet', sheetName, range: a1 });
    ui.alert('Indexed rows/chunks: ' + n);
  } catch (e) {
    ui.alert('Index failed:
' + e.message);
  }
}

function S_uiSemanticSearch() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Semantic Search', 'Query:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;
  const q = resp.getResponseText().trim();
  if (!q) return;

  try {
    const hits = VectorStore.search(q, 5);
    ui.alert(JSON.stringify(hits, null, 2));
  } catch (e) {
    ui.alert('Search failed:
' + e.message);
  }
}

function S_uiChatAsk() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt('Ask Sheet (RAG + Memory)', 'Question:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const q = resp.getResponseText().trim();
  if (!q) return ui.alert('Enter a question.');

  const sessionId = 'sheet:' + SpreadsheetApp.getActive().getId();

  try {
    Storage.saveChatTurn(sessionId, 'user', q);
    const answer = RagChat.answer(sessionId, q);
    Storage.saveChatTurn(sessionId, 'assistant', answer);
    ui.alert(answer);
  } catch (e) {
    ui.alert('Chat failed:
' + e.message);
  }
}

function S_testGeminiPing() {
  SpreadsheetApp.getUi().alert(
    Gemini.generateText('Reply with exactly 7 words confirming you are reachable.', { maxChars: 200 })
  );
}

function S_testEmbeddingPing() {
  const v = Embeddings.embedText('Embedding test', { taskType: 'RETRIEVAL_QUERY' });
  SpreadsheetApp.getUi().alert('Embedding OK. Vector length: ' + v.length);
}

function S_validateEmbeddingsSheet() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Embeddings');
  if (!sh) throw new Error('Missing Embeddings sheet.');
  const last = sh.getLastRow();
  if (last < 2) return SpreadsheetApp.getUi().alert('No rows to validate.');

  const rows = sh.getRange(2, 1, last - 1, 4).getValues();
  let expectedLen = null;
  let problems = 0;

  rows.forEach(r => {
    const embJson = r[2];
    try {
      const v = JSON.parse(embJson);
      if (!Array.isArray(v)) throw new Error('not array');
      if (expectedLen === null) expectedLen = v.length;
      if (v.length !== expectedLen) problems++;
    } catch (e) {
      problems++;
    }
  });

  SpreadsheetApp.getUi().alert(
    `Validated ${rows.length} rows.\nExpected vector length: ${expectedLen}\nProblems found: ${problems}`
  );
}
