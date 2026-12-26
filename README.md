<div align="center">

# 📚 EasyLearn

**Turn any topic or study document into clear, structured, handwritten-style notes.**

![Python](https://img.shields.io/badge/Python-3.12-3776AB?logo=python&logoColor=white)
![FastAPI](https://img.shields.io/badge/FastAPI-009688?logo=fastapi&logoColor=white)
![Google Gemini](https://img.shields.io/badge/Google%20Gemini-AI-4285F4?logo=google&logoColor=white)
![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)

</div>

---

## Overview

EasyLearn is a web app that helps students study faster. Type a topic or upload a document, and EasyLearn reads the material, finds the important ideas and writes easy-to-follow study notes. The notes include a summary, key terms, detailed sections, revision points and self-test questions, all shown on a realistic notebook page.

The app works on phones, tablets and laptops. Finished notes can be copied, printed or downloaded as a PDF.

## Features

- **Three ways to start:** type a topic name, upload a document, or paste text.
- **Notes from YouTube videos:** paste a video's transcript (under the video: **…more**, then **Show transcript**). Timestamps are removed automatically, and the AI leaves out filler such as greetings and sponsor messages.
- **Wide file support:** PDF, Word, PowerPoint, Excel, text, Markdown, CSV/TSV, JSON, HTML and XML.
- **Accurate notes:** for uploaded documents, the notes stay grounded in the source and keep page, slide and sheet references.
- **Nothing skipped in uploads:** EasyLearn goes through every page or slide, checks that each one with content appears in the notes, and fills in any it missed. The notes card shows the result, for example "📑 Covers all 19 slides with content".
- **Diagrams, formulas, derivations and problems:** the AI sees the original PDF pages and the pictures on slides, so it can explain diagrams, graphs and flowcharts. Formulas are listed with the meaning of every symbol, derivations are written as numbered steps, and problems are solved step by step. All formulas are also collected in a formula sheet.
- **Complete study pack:** each set of notes has:
  - an executive summary
  - essential terms
  - detailed concept sections
  - common mistakes
  - revision takeaways
  - self-test questions with answers
- **Formula sheets:** add "formulas" to any topic (for example "Integration formulas" or "ODVC formulas") to get a compact sheet of standard formulas grouped by sub-topic, with short worked examples.
- **Textbook-quality math:** formulas are typeset with KaTeX, so fractions, integrals, limits, sums, vectors, matrices and determinants display exactly as in a printed book.
- **Built-in guide:** a short "How to use" section on the same page (reached by scrolling or from the top menu) shows the 3 steps, formula sheets, how to add a free API key, and quick fixes.
- **Lively, interactive design:** animated hero, sections that fade in as you scroll, hover effects, one-click sample topics, rotating examples in the topic box, and a back-to-top button. Animations switch off automatically for people who turn on "reduce motion".
- **Notebook styling:** four handwriting fonts and optional ruled lines.
- **Export options:** copy to clipboard, print, or download a PDF that keeps the ruled-paper look.
- **Bring your own API key:** visitors can use their own Gemini key for their own usage limit. The key is handled securely and never saved.
- **Reliable generation:** EasyLearn tries several Gemini models in turn (each has its own free limit), retries briefly when Google is overloaded or a brand-new key is still activating, and then tries a second AI service. Documents can still get notes offline.
- **Clear error messages:** when something fails, the page says why (shared limit reached, servers busy, key rejected) and offers the right next step, such as adding your own key or trying again.
- **Accessible design:** keyboard navigation, screen-reader announcements and support for reduced motion.

## Supported files

| Type | Extensions |
|---|---|
| PDF (with selectable text) | `.pdf` |
| Word | `.docx` |
| PowerPoint | `.pptx` |
| Excel | `.xlsx` |
| Text and Markdown | `.txt`, `.md`, `.markdown` |
| Tables | `.csv`, `.tsv` |
| Structured and web text | `.json`, `.html`, `.htm`, `.xml` |

The maximum file size is **3 MB**. Older `.doc` and `.ppt` files should be saved as `.docx` and `.pptx` first. Scanned, image-only PDFs aren't supported, because the app doesn't include text recognition (OCR).

## How it works

1. **Extract:** the server reads the file and keeps its structure: pages, slides, headings, tables, sheets and rows. PowerPoint charts, SmartArt, flowchart arrows and pictures are read too.
2. **Generate:** Google Gemini writes the notes, following rules that keep facts, numbers and steps true to the source. Formulas are written in LaTeX and typeset in the browser with KaTeX.
   - Uploaded documents are split into parts (at most 8) that are written at the same time, together with the summary and revision sections, so nothing has to be shortened to fit one answer.
   - Each part comes with its original PDF pages or slide pictures, so the AI can read diagrams the text misses.
3. **Check:** each AI answer is checked for completeness. Short or cut-off answers are rejected.
   - For uploads, EasyLearn checks that every page or slide with content is named in the notes. Missing ones are sent again; if the AI still can't explain them in time, their own text is shown, marked as such.
4. **Fall back:**
   - If one Gemini model is out of quota, overloaded or slow, the next model is tried.
   - If Gemini is unavailable, Pollinations AI is tried next.
   - If both are unavailable, documents still get notes built only from sentences in the source.
   - Topics show a clear "please try again" message instead of inaccurate filler.

## Tech stack

| Layer | Technology |
|---|---|
| Backend | Python 3.12, FastAPI, Uvicorn |
| AI | Google Gemini API, with Pollinations AI as a backup |
| Document reading | PyPDF2, python-docx, python-pptx, openpyxl, Python standard library |
| Frontend | HTML, CSS and plain JavaScript (no framework) |
| Math typesetting | KaTeX 0.19.1 (bundled in `frontend/vendor/katex`) |
| PDF export | html2pdf.js |

## Getting started

### Requirements

- Python 3.12 or newer
- A free Google Gemini API key from [Google AI Studio](https://aistudio.google.com/apikey). This is recommended but optional.

### Installation

```bash
git clone https://github.com/srujanpolipelli/EasyLearn.git
cd EasyLearn
python -m venv .venv
```

Activate the virtual environment:

```bash
# Windows
.venv\Scripts\activate

# macOS / Linux
source .venv/bin/activate
```

Install the dependencies:

```bash
pip install -r requirements.txt
```

### Configuration

Copy the example settings file and add your Gemini key:

```bash
# Windows
copy .env.example .env

# macOS / Linux
cp .env.example .env
```

Open `.env` and set:

```
GEMINI_API_KEY=your-key-here
```

### Run

```bash
python main.py
```

Open **http://localhost:8000** in your browser. The website and the API run together on the same server.

## Configuration options

All settings are optional and are read from `.env` or from your hosting provider's environment variables.

| Variable | Description | Default |
|---|---|---|
| `GEMINI_API_KEY` | Google Gemini API key used for notes | none |
| `GEMINI_MODELS` | Comma-separated Gemini models to try, in order | `gemini-3.5-flash,gemini-3.5-flash-lite,gemini-flash-latest,gemini-3.8-flash` |
| `AI_TIME_BUDGET` | Maximum seconds spent on AI before falling back | `160` |
| `MAX_UPLOAD_MB` | Maximum upload size in MB (capped at 3.2) | `3` |
| `ALLOWED_ORIGINS` | Allowed website origins, only needed if the frontend is hosted separately | `*` |

## Using your own API key

Visitors can open **🔑 Use your own Gemini API key** on the page and paste their key. This gives them their own usage limit, so they aren't affected when the shared key is busy.

- The key panel shows step-by-step instructions for creating a free key in [Google AI Studio](https://aistudio.google.com/apikey).
- If the field is empty, the site's own key is used.
- If a visitor's key is wrong or has reached its limit, they see a clear message. The app doesn't switch to another key or service without telling them.
- Google's free limit belongs to the Google Cloud project, not the key. A new key in the same project shares the same limit, so a fresh limit needs a key in a new project.
- New keys can take up to a minute to activate. EasyLearn waits briefly and retries once if a key is rejected straight away.

## Privacy and security

- **Visitor keys stay temporary:** a visitor's API key is kept only in that browser tab's memory and is cleared when the page is closed or refreshed.
- **Visitor keys are never stored:** the key is sent over HTTPS in a request header, used for that single request, and never stored, logged or returned.
- **The site key stays private:** it lives only on the server and is never sent to the browser.
- **Uploads are checked:** files are checked for size, type, damage, encryption and unsafe contents before they are read.
- **Document text goes to the AI service:** the text of uploaded documents and pasted text is sent to the AI service to create the notes. Avoid sending confidential material.
- **Secrets stay out of git:** the `.env` file is excluded from git and should never be committed.

## Project structure

```
EasyLearn/
├── main.py              # FastAPI app: API, document readers, AI logic; also serves the website
├── frontend/
│   ├── index.html       # The website: create notes + "How to use" section
│   ├── how-to-use.html  # Forwards old links to the "How to use" section
│   ├── style.css        # Responsive styles and notebook design
│   ├── script.js        # Uploads, requests, rendering, math and PDF export
│   └── vendor/katex/    # KaTeX math typesetting library (MIT license)
├── requirements.txt     # Python dependencies
├── .python-version      # Python version used for hosting
├── render.yaml          # Optional hosting configuration
├── .env.example         # Example settings file
└── README.md
```

## API reference

| Method | Endpoint | Description |
|---|---|---|
| `GET` | `/` | The website |
| `GET` | `/health` | Health check, returns `{"status": "ok"}` |
| `GET` | `/api/status` | App name and version |
| `POST` | `/generate-notes` | Generate study notes |

### `POST /generate-notes`

**Headers**

| Header | Required | Description |
|---|---|---|
| `Content-Type: application/json` | Yes | Request format |
| `X-User-Gemini-Key` | No | The visitor's own Gemini API key |

**Request body**

```json
{
  "input_type": "topic | text | pdf | docx | ppt | xlsx | txt | md | csv | tsv | json | html | xml",
  "content": "Topic name, pasted text (40 words to 250,000 characters), or the file encoded as Base64",
  "filename": "Original file name (for uploads)",
  "title": "Optional title (for pasted text)"
}
```

**Response**

```json
{
  "success": true,
  "source": "Google Gemini (gemini-3.5-flash, Free Tier)",
  "title": "Notes title",
  "markdown": "# Generated notes...",
  "raw_transcript": "Text extracted from the source",
  "coverage": { "unit": "slide", "total": 21, "required": 19, "copied": 0 }
}
```

When `success` is `false`, the `message` field explains what went wrong, and `error_code` says what kind of problem it was:

| `error_code` | Meaning |
|---|---|
| `shared_quota` | The site's key has reached Google's free limit |
| `shared_key_unavailable` | The site's key is missing or rejected |
| `ai_busy` | Google's servers were overloaded or too slow |
| `user_key_auth` | The visitor's key was rejected |
| `user_key_quota` | The visitor's key has reached its free limit |
| `user_key_busy`, `user_key_invalid`, `user_key_error` | Other problems while using the visitor's key |

When document notes are built offline because the AI was unavailable, `ai_notice` explains why.

For uploads, `coverage` says how many pages or slides the file has (`total`), how many have content and are covered by the notes (`required`), and how many of those are shown as written in the file because the AI couldn't explain them in time (`copied`). It is `null` for topics, pasted text and offline notes.

## Limitations

- Scanned or image-only PDFs and images need OCR, which isn't included.
- Generating detailed notes usually takes 30 to 90 seconds, depending on the AI service.
- The shared Gemini key has a free usage limit. When it's reached, visitors can use their own key.

## License

This project is released under the MIT License. You're free to use and modify it for personal or educational purposes.
