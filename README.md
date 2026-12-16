# EasyLearn - Handwritten Study Notes

Turn topic names and documents (PPTX, PDF, TXT, DOCX) into structured, handwritten-style study notes. Notes can be downloaded as a PDF file with the ruled-paper look.

One FastAPI app serves both the API and the website, so a single deployment on Vercel or Render gives you a public link that anyone can use. You don't need to keep a server running on your computer.

## Project layout

```
main.py            FastAPI app: API routes + serves the website from frontend/
frontend/          index.html, script.js, style.css
requirements.txt   Python dependencies (used by Vercel, Render and local runs)
.python-version    Python version for Vercel and Render (3.12)
render.yaml        Render Blueprint (one-click Render setup)
.env.example       Optional settings (copy to .env for local use)
```

## Deploy on Vercel

1. Push this repo to GitHub.
2. On [vercel.com](https://vercel.com), click **Add New > Project** and import the repo. Leave every setting at its default. Vercel detects FastAPI from `main.py` and `requirements.txt`.
3. Optional: in **Settings > Environment Variables**, add `GEMINI_API_KEY`, then redeploy.
4. Open the `https://<project>.vercel.app` link.

## Deploy on Render

1. Push this repo to GitHub.
2. On [render.com](https://render.com), click **New > Blueprint**, pick the repo, and click **Apply**. `render.yaml` sets the build and start commands for you.
3. When asked, paste your `GEMINI_API_KEY` or leave it empty.
4. Open the `https://<service>.onrender.com` link.

The Render free plan goes to sleep after about 15 minutes without visitors. The first visit after that takes 30 to 60 seconds to load.

Manual Render setup (without the Blueprint): create a **Web Service** with build command `pip install -r requirements.txt` and start command `uvicorn main:app --host 0.0.0.0 --port $PORT`.

## Run on your computer

```bash
python -m venv .venv
.venv\Scripts\activate        # macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python main.py
```

Then open http://localhost:8000. The website and the API run together, so you don't need to open `index.html` separately. In VS Code you can also run the **Start EasyLearn Server** task.

## Settings (environment variables)

Every setting is optional. See `.env.example`.

| Variable | Purpose |
|---|---|
| `GEMINI_API_KEY` | Google Gemini key (free at https://aistudio.google.com/apikey) for better AI notes. Without it, the app uses Pollinations AI and then the built-in notes generator. |
| `GEMINI_MODELS` | Comma-separated Gemini models to try, in order. |
| `AI_TIME_BUDGET` | Seconds the AI step may take before falling back to the built-in generator (default 220; keep it under 300 on Vercel). |
| `ALLOWED_ORIGINS` | Only needed if you host the website on a different domain than the API. |

Never commit your `.env` file. It is already in `.gitignore`.

## Limits

- Document uploads: up to 3 MB. Vercel rejects requests larger than 4.5 MB, and the file is base64-encoded, which adds about 33%.
- Only `.pptx` and `.docx` are supported. Old `.ppt` and `.doc` files must be re-saved in the new format first.
- Scanned (image-only) PDFs have no text to extract.

## API

| Method | Path | Description |
|---|---|---|
| `GET` | `/` | The website |
| `GET` | `/health` | Health check: `{"status": "ok"}` |
| `GET` | `/api/status` | App name and version |
| `POST` | `/generate-notes` | Generate notes |

`POST /generate-notes` request body:

```json
{
  "input_type": "topic | ppt | pdf | txt | docx",
  "content": "topic name | base64-encoded file",
  "filename": "optional original file name"
}
```

The response contains `success`, `message`, `source`, `title`, `author`, `thumbnail_url`, `markdown`, and `raw_transcript`. When `success` is `false`, `message` explains why.

## How notes are generated

1. Google Gemini, if `GEMINI_API_KEY` is set.
2. Pollinations AI (free, no key).
3. Built-in Smart NLP Synthesizer, which always works offline.

## License

MIT License. Feel free to use and modify this project for personal or educational use.
