/**
 * validation.gs — treat model output as untrusted
 */
const Validation = (() => {
  function requireText_(text) {
    if (!text || typeof text !== 'string') throw new Error('Invalid AI output (empty/non-string).');
    return text;
  }

  function clampLength_(text, maxChars) {
    requireText_(text);
    if (!Number.isFinite(maxChars) || maxChars <= 0) return text;
    if (text.length <= maxChars) return text;
    return text.slice(0, maxChars) + '…';
  }

  return { requireText_, clampLength_ };
})();
