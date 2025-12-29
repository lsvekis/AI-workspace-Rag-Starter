/**
 * rag.gs — chunking, indexing, retrieval, answering
 */
const RAG = (() => {

  // -------- Chunking (Docs) --------
  function chunkActiveDocument() {
    const doc = DocumentApp.getActiveDocument();
    const body = doc.getBody();
    const paragraphs = body.getParagraphs();

    const chunks = [];
    let buffer = [];
    let charCount = 0;
    const MAX_CHARS = 1200;

    paragraphs.forEach((p, index) => {
      const text = p.getText().trim();
      if (!text) return;

      buffer.push(text);
      charCount += text.length;

      if (charCount >= MAX_CHARS) {
        chunks.push(makeChunk_(doc, buffer, index, chunks.length));
        buffer = [];
        charCount = 0;
      }
    });

    if (buffer.length > 0) {
      chunks.push(makeChunk_(doc, buffer, paragraphs.length - 1, chunks.length));
    }
    return chunks;
  }

  function makeChunk_(doc, buffer, paragraphEnd, idx) {
    return {
      id: `${doc.getId()}_chunk_${idx}`,
      text: buffer.join('\n'),
      metadata: {
        docId: doc.getId(),
        title: doc.getName(),
        paragraphEnd: paragraphEnd
      }
    };
  }

  // -------- Indexing --------
  function indexActiveDocumentForRAG() {
    const chunks = chunkActiveDocument();
    const sh = Storage.getEmbeddingsSheet_();

    const rows = chunks.map(c => {
      const emb = Embeddings.embedText(c.text);
      return [c.id, c.text, JSON.stringify(emb), JSON.stringify(c.metadata)];
    });

    if (rows.length) {
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    }
    return rows.length;
  }

  function indexTextsToSheet(texts) {
    const sh = Storage.getEmbeddingsSheet_();
    const rows = [];
    texts.forEach((t, i) => {
      const text = String(t || '').trim();
      if (!text) return;
      const emb = Embeddings.embedText(text);
      const id = `row_${Date.now()}_${i}`;
      rows.push([id, text, JSON.stringify(emb), JSON.stringify({ title: 'manual', source: 'array' })]);
    });
    if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
    return rows.length;
  }

  // -------- Retrieval --------
  function semanticSearchSheet(query, topN) {
    const qVec = Embeddings.embedText(query);
    const sh = Storage.getEmbeddingsSheet_();
    const lastRow = sh.getLastRow();
    if (lastRow < 2) return [];

    const values = sh.getRange(2, 1, lastRow - 1, 4).getValues();
    const scored = [];

    values.forEach(([id, text, embJson, metaJson]) => {
      if (!embJson) return;
      let vec;
      try { vec = JSON.parse(embJson); } catch (e) { return; }
      const score = Embeddings.cosineSimilarity(qVec, vec);
      const metadata = metaJson ? safeJson_(metaJson) : {};
      scored.push({ id, text, score, metadata });
    });

    scored.sort((a, b) => b.score - a.score);
    return scored.slice(0, Number(topN || 5));
  }

  function retrieveRelevantChunks(query, topN) {
    // Same as semanticSearchSheet, but return in "chunk" shape used by prompts.
    const results = semanticSearchSheet(query, topN || 4);
    return results.map(r => ({ id: r.id, text: r.text, metadata: r.metadata, score: r.score }));
  }

  // -------- Answering --------
  function answerWithRAG(question) {
    const chunks = retrieveRelevantChunks(question, 4);
    if (!chunks.length) return `I don't have that information in the provided documents.`;

    const prompt = Prompts.ragAnswerPrompt(question, chunks);
    return Gemini.generateText(prompt, { maxChars: 2000, retries: 2 });
  }

  function explainSelection(selectedText) {
    const chunks = retrieveRelevantChunks(selectedText, 3);
    const prompt = Prompts.explainSelectionPrompt(selectedText, chunks);
    return Gemini.generateText(prompt, { maxChars: 1200, retries: 2 });
  }

  function safeJson_(s) {
    try { return JSON.parse(s); } catch (e) { return {}; }
  }

  return {
    chunkActiveDocument,
    indexActiveDocumentForRAG,
    indexTextsToSheet,
    semanticSearchSheet,
    retrieveRelevantChunks,
    answerWithRAG,
    explainSelection
  };
})();
