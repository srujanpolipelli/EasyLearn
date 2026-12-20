# EasyLearn - Clear Study Notes

EasyLearn turns a topic or uploaded study document into structured, easy-to-understand notes. The responsive interface works on phones, tablets, and laptops, and generated notes can be copied, printed, or downloaded as a ruled-paper PDF.

## Supported inputs

- Topic names
- PDF with selectable text
- Word (`.docx`)
- PowerPoint (`.pptx`)
- Excel (`.xlsx`)
- Plain text and Markdown (`.txt`, `.md`, `.markdown`)
- Tabular data (`.csv`, `.tsv`)
- Structured/web text (`.json`, `.html`, `.htm`, `.xml`)

Files may be up to 3 MB. Old `.doc`/`.ppt` files must be saved as `.docx`/`.pptx`. Scanned image-only PDFs and images need OCR, which this version does not include.

## How it works

1. The server extracts source structure such as pages, slides, headings, tables, sheets, and rows.
2. Google Gemini creates grounded notes when `GEMINI_API_KEY` is configured.
3. Pollinations AI is used as a secondary provider.
4. If both services are unavailable, EasyLearn creates conservative extractive notes from the source rather than inventing content.

### Visitors' own API keys

Visitors can paste their own Gemini API key under **Use your own Gemini API key**. Then:

- The key is kept only in that browser tab's memory, never saved, and cleared when the page is closed or refreshed.
- It is sent over HTTPS in the `X-User-Gemini-Key` request header, used only for that request, and never stored, logged, or returned.
- If their key fails (invalid or out of quota), they get a clear error. The app does not switch to the site's key or another AI service.
- If the field is empty, the site's own `GEMINI_API_KEY` is used, as before.

Uploaded document text is sent to the configured AI provider to generate notes. Do not upload confidential documents unless this data flow is acceptable.

## Run locally on Windows

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python main.py
```

Open http://localhost:8000. The website and API run together.

## Environment variables

Copy `.env.example` to `.env` for local use. On Vercel or Render, add variables in the project dashboard.

| Variable | Purpose |
|---|---|
| `GEMINI_API_KEY` | Google Gemini API key for high-quality notes. |
| `GEMINI_MODELS` | Optional comma-separated Gemini model order. Default: `gemini-3.5-flash`. |
| `AI_TIME_BUDGET` | Total AI attempt budget in seconds. Default: 160. |
| `MAX_UPLOAD_MB` | Upload limit, capped at 3.2 MB because Vercel limits request bodies. Default: 3. |
| `ALLOWED_ORIGINS` | Comma-separated frontend origins when hosting the UI separately. |

Never commit `.env`; it is ignored by git.

## Deploy on Vercel

1. Import this GitHub repository at [vercel.com](https://vercel.com).
2. Keep the detected **FastAPI** preset and root directory `./`.
3. Add `GEMINI_API_KEY` under Environment Variables.
4. Deploy. Every later push to `main` redeploys automatically.

## Deploy on Render

Use **New > Blueprint** and select the repository. `render.yaml` contains the build, start, and health-check settings. Add `GEMINI_API_KEY` when prompted.

## API

- `GET /` - website
- `GET /health` - health check
- `GET /api/status` - version and status
- `POST /generate-notes` - accepts `{input_type, content, filename}`; uploaded file content is Base64 encoded

## License

MIT License. You may use and modify this project for personal or educational use.
