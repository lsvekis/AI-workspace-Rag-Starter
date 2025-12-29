# AI Workspace RAG Starter (Apps Script + Gemini + Embeddings)

A production-minded starter repo for building **AI assistants inside Google Workspace** with:

- **Gemini text generation** (REST)
- **Embeddings + vector search** (REST + cosine similarity)
- **RAG (Retrieval Augmented Generation)** over Google Docs content
- **Task-based assistants** (explain selection, ask document)
- **Job queue** pattern for longer work (optional)

> This repo is intentionally “boring”: explicit control, safe defaults, clear modules.

---

## What you get

- Modular Apps Script source in `/src`
- A reliable Gemini gateway (`gemini.gs`) with retry + validation hooks
- Embeddings + cosine similarity (`embeddings.gs`)
- RAG retrieval + prompt assembly (`rag.gs`, `prompts.gs`)
- Storage helpers for Sheets + properties (`storage.gs`)
- Optional Jobs queue for async-ish processing (`jobs.gs`)
- Docs UI menu + controllers (`ui_docs.gs`, `controllers_docs.gs`)
- Sheets UI menu + controllers (`ui_sheets.gs`, `controllers_sheets.gs`)

---

## Prereqs

1. A Google Cloud project with **Gemini API** enabled and an **API key**.
2. A Google Doc (for RAG indexing) and/or a Google Sheet (for the Embeddings + Jobs sheets).
3. (Recommended) `clasp` to sync code to Apps Script.

Install clasp:

```bash
npm i -g @google/clasp
clasp login
```

---

## Quick start (clasp)

1) Create a new Apps Script project:

```bash
mkdir ai-workspace-rag-starter && cd ai-workspace-rag-starter
# copy this repo contents here
clasp create --type docs --title "AI Workspace RAG Starter"
```

2) Push code:

```bash
clasp push
```

3) Set your API key in **Script Properties**:

Run `Setup > setGeminiApiKey` once (see below), or set it manually:
- Apps Script editor → Project Settings → Script Properties → `GEMINI_API_KEY`

4) Prepare sheets (in the spreadsheet where you want to store embeddings/jobs):

Run:
- `Setup > initEmbeddingsSheet`
- `Setup > initChatMemorySheet` (if using chat)
- `Setup > initJobsSheet` (optional)

5) Index a document:

Open a Google Doc, then in the Apps Script project:
- Run `RAG > indexActiveDocumentForRAG`

6) Use the assistants:

- In Docs: refresh the Doc, open menu **AI Tools**
  - Explain Selection
  - Ask Document (prompt in dialog)
- In Sheets: refresh the sheet, open menu **AI Dashboard**
  - Generate Insights (example)

---

## File map

- `src/appsscript.json` — Apps Script manifest (advanced services off by default)
- `src/setup.gs` — one-time setup + sample demos
- `src/gemini.gs` — safe Gemini REST wrapper
- `src/embeddings.gs` — embedding REST wrapper + similarity math
- `src/rag.gs` — chunking, indexing, retrieval, RAG answering
- `src/prompts.gs` — prompt builders (task-focused)
- `src/storage.gs` — Sheets + properties + cache helpers
- `src/validation.gs` — output validation helpers
- `src/utils.gs` — logging + small helpers
- `src/ui_docs.gs` / `src/controllers_docs.gs` — Docs menus + handlers
- `src/ui_sheets.gs` / `src/controllers_sheets.gs` — Sheets menus + handlers
- `src/jobs.gs` — job queue helpers (optional)

---

## Security notes

- Never commit API keys.
- Prefer Script Properties for secrets.
- For public/enterprise deployments, consider OAuth + backend proxy instead of raw API keys.

---

## License

MIT
