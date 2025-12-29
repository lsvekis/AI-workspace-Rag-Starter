/**
 * embeddings.gs — embeddings + similarity math
 */
const Embeddings = (() => {

  function embedText(text) {
    const apiKey = Storage.getApiKey_();
    const safeText = String(text || '').trim();
    if (!safeText) throw new Error('Text to embed is empty.');

    const model = 'gemini-embedding-001';
    const url = `https://generativelanguage.googleapis.com/v1/models/${model}:embedContent`;

    const payload = {
      content: { parts: [{ text: safeText }] }
    };

    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    const body = res.getContentText();
    if (res.getResponseCode() >= 300) {
      throw new Error(`Embedding request failed (${res.getResponseCode()}): ${body}`);
    }

    const json = JSON.parse(body);
    const values = json.embedding && json.embedding.values;
    if (!values || !Array.isArray(values)) {
      throw new Error('No embedding values returned. Raw: ' + body);
    }
    return values;
  }

  function cosineSimilarity(a, b) {
    if (!a || !b || a.length !== b.length) throw new Error('Vectors must be the same length.');
    let dot = 0, na = 0, nb = 0;
    for (let i = 0; i < a.length; i++) {
      const x = a[i], y = b[i];
      dot += x * y;
      na += x * x;
      nb += y * y;
    }
    if (na === 0 || nb === 0) return 0;
    return dot / (Math.sqrt(na) * Math.sqrt(nb));
  }

  return { embedText, cosineSimilarity };
})();
