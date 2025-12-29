/**
 * controllers_docs.gs — Docs handlers
 */
function handleExplainSelection() {
  try {
    const selectedText = DocsContext.getSelectedText_();
    const answer = RAG.explainSelection(selectedText);
    DocumentApp.getUi().alert(answer);
  } catch (err) {
    Utils.log_('docs_explain_error', { message: err.message });
    DocumentApp.getUi().alert('Unable to explain selection. Make sure you selected text.');
  }
}

function handleAskDocument() {
  const ui = DocumentApp.getUi();
  const resp = ui.prompt('Ask Document', 'Ask a question about the indexed knowledge base:', ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const q = resp.getResponseText().trim();
  if (!q) {
    ui.alert('Please enter a question.');
    return;
  }

  try {
    const answer = RAG.answerWithRAG(q);
    ui.alert(answer);
  } catch (err) {
    Utils.log_('docs_ask_error', { message: err.message });
    ui.alert('Unable to answer right now.');
  }
}

/**
 * DocsContext helper namespace
 */
const DocsContext = (() => {
  function getSelectedText_() {
    const doc = DocumentApp.getActiveDocument();
    const selection = doc.getSelection();
    if (!selection) throw new Error('No selection.');
    let text = '';

    selection.getRangeElements().forEach(el => {
      const element = el.getElement();
      if (element.editAsText) {
        const t = element.asText();
        const start = el.getStartOffset();
        const end = el.getEndOffsetInclusive();
        text += t.getText().substring(start, end + 1);
      }
    });

    text = String(text || '').trim();
    if (!text) throw new Error('Empty selection.');
    return text;
  }

  return { getSelectedText_ };
})();
