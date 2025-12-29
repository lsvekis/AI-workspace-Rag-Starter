/**
 * prompts.gs — prompt builders (treat as configuration)
 */
const Prompts = (() => {

  function ragAnswerPrompt(question, chunks) {
    const sources = chunks.map((c, i) => {
      const title = (c.metadata && c.metadata.title) ? c.metadata.title : 'Unknown';
      return `Source ${i + 1} (${title}):\n${c.text}`;
    }).join('\n\n');

    return `
You are a factual assistant.

Rules:
- Use ONLY the provided sources
- Cite sources using [Source #]
- If the answer is not present in sources, say: "I don't have that information in the provided documents."
- Keep the answer concise (max 8 bullet points or 180 words)

Sources:
${sources}

Question:
${question}

Answer (with citations):
`.trim();
  }

  function explainSelectionPrompt(selectedText, chunks) {
    const evidence = chunks.map((c, i) => `Source ${i + 1}:\n${c.text}`).join('\n\n');
    return `
You are an assistant that explains text clearly.

Rules:
- Explain ONLY the selected text
- Use the provided context as supporting evidence
- Do not invent facts
- Keep it under 150 words

Context:
${evidence}

Selected text:
${selectedText}

Explanation:
`.trim();
  }

  function dashboardInsightsPrompt(metrics, changes) {
    return `
You are an analytics assistant.

Rules:
- Do NOT calculate new numbers
- Use only the provided metrics and changes
- Explain trends in plain language
- Clearly label hypotheses vs facts

Metrics:
${JSON.stringify(metrics, null, 2)}

Week-over-week changes:
${JSON.stringify(changes, null, 2)}

Provide:
1) A short summary (2-4 sentences)
2) Notable changes/anomalies (bullets)
3) 2-3 investigation questions (bullets)
`.trim();
  }

  return { ragAnswerPrompt, explainSelectionPrompt, dashboardInsightsPrompt };
})();
