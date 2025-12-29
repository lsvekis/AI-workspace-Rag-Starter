/**
 * gemini.gs — single gateway to Gemini REST API
 */
const Gemini = (() => {

  function callGenerateContent_(prompt, opts) {
    const apiKey = Storage.getApiKey_();
    const model = (opts && opts.model) ? opts.model : 'gemini-pro';
    const url = `https://generativelanguage.googleapis.com/v1/models/${model}:generateContent?key=${encodeURIComponent(apiKey)}`;

    const payload = {
      contents: [{ parts: [{ text: String(prompt || '') }] }]
    };

    let res;
    try {
      res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
    } catch (err) {
      throw new Error('Network error calling Gemini: ' + err.message);
    }

    const code = res.getResponseCode();
    const body = res.getContentText();

    if (code >= 300) {
      throw new Error(`Gemini API error (${code}): ${body}`);
    }

    const json = JSON.parse(body);
    const text = json.candidates && json.candidates[0] &&
      json.candidates[0].content && json.candidates[0].content.parts &&
      json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;

    return Validation.requireText_(text);
  }

  function callWithRetry_(fn, attempts) {
    let lastErr;
    const n = Number(attempts || 2);
    for (let i = 0; i < n; i++) {
      try {
        return fn();
      } catch (err) {
        lastErr = err;
        Utils.log_('gemini_retry', { attempt: i + 1, error: err.message });
        Utils.sleep_(500 * (i + 1));
      }
    }
    throw lastErr;
  }

  function generateText(prompt, opts) {
    const text = callWithRetry_(() => callGenerateContent_(prompt, opts), (opts && opts.retries) || 2);
    return Validation.clampLength_(text, (opts && opts.maxChars) || 2000);
  }

  return { generateText };
})();
