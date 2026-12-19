# Course-sync — Project Context & Instructions for Gemini Code

## 1. Project Mission
`Course-sync` (`miribur1/Course-sync`) is an **existing** automated course-material pipeline designed to collect raw academic materials from Google Drive (lecture recordings/transcripts, scanned PDFs, Google Slides, Google Docs, and handwritten summaries) and convert them into structured, high-accuracy study outputs tailored for:
- **NotebookLM:** A consolidated HTML-based Google Doc per lecture.
- **MaxStudy:** A searchable PDF combining extracted text with the original slide visuals.

The core goal is zero manual OCR/merging work while strictly preserving academic accuracy.

## 2. Repository & Architecture
This is an **existing, active codebase**. Do not rewrite the architecture from scratch unless explicitly instructed.

- **Entry point:** `sync.py` (Python), executed via **GitHub Actions** (`workflow_dispatch`).
- **Inputs & control:** Selective lesson sync or lesson-list refresh without full processing.
- **Authentication:** Google Drive API and GitHub API (using dedicated tokens such as `"Course Sync App"` and `"Course Sync Gist Updater"`).
- **Content extraction:** `extract_file_content` / `extract_article_pdf` split scanned PDFs into chunks and call `runner.generate(contents, disable_thinking=True)`.
- **Status bridge:** Progress and the lesson list are written to a **GitHub Gist** consumed by the frontend app.

## 3. Non-Negotiable Quality Rules
- **No quality degradation:** Never fall back to `Lite` models to bypass errors. If quality models are unavailable, the run should fail loudly (or queue via Batch API) rather than produce low-quality OCR.
- **Output exclusion:** Always exclude previously generated output/summary files when scanning Google Drive to prevent duplicate processing loops.
- **Preserve academic fidelity:** Keep Hebrew wording, punctuation, footnotes, marginalia, and foreign terms intact.
- **Minimal, targeted changes:** Inspect the existing implementation in `sync.py` and workflow YAML files before proposing edits.

## 4. Current Known Issue & Priority Task
- **Symptom:** Repeated `503 UNAVAILABLE` ("This model is currently experiencing high demand") errors during synchronous `runner.generate(...)` calls inside `extract_article_pdf`, causing `RuntimeError` in `sync.py` (around line 505) and GitHub Actions `exit code 1`.
- **Root cause:** Synchronous real-time calls to overloaded `-latest` aliases (`gemini-pro-latest`, `gemini-flash-latest`) during peak US hours.
- **Engineering options to evaluate (in order of disruption):**
  1. Replace `-latest` aliases with stable numbered high-quality model IDs (keep `Lite` blocked).
  2. Strengthen retry logic in `generate()` with longer exponential backoff.
  3. Evaluate migrating `extract_article_pdf` to the **Gemini Batch API** (asynchronous background processing + polling or two-stage GitHub Actions workflow) while keeping Gist status reporting accurate.

## 5. How to Work in This Repo
- Always read the relevant functions in `sync.py` and `.github/workflows/` before editing.
- Keep diffs small, readable, and easy to roll back.
- Explain any trade-offs (e.g., Action runtime limits, cost, retry timing, Gist schema changes) before applying architectural changes.