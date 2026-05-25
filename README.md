# ATS Resume Builder

A simple web app that takes your current CV plus a job description and produces an **ATS-friendly Word resume** tailored to the role.

It works in two modes:

| Mode | Trigger | What it does |
| --- | --- | --- |
| **Offline (local)** | Default — no key needed | Keyword-based matching, builds a clean ATS-formatted DOCX, preserves your CV's experience bullets verbatim |
| **AI (OpenAI)** | Set `OPENAI_API_KEY` in `.env` | Rewrites the summary, skills, and experience bullets to naturally weave JD keywords into your real experience |

The app shows you a **before / after match score** against the JD and lets you download the result as `.docx`.

---

## Features

- Upload CV as **.pdf**, **.docx**, or **.txt** (max 8 MB)
- Paste any job description and target role
- Before/after ATS match score with matched and missing keywords
- ATS-friendly DOCX: single column, standard fonts (Calibri 10.5pt), no tables, standard section headers
- Live mode badge — see whether AI or offline mode is active
- Automatic fallback to offline mode if the OpenAI call fails (bad key, network, etc.)

---

## Requirements

- Python 3.9 or newer
- (Optional) An OpenAI API key for AI mode

---

## Setup

```bash
# 1. Clone
git clone <your-repo-url>
cd resbuild

# 2. Install dependencies
pip install -r requirements.txt

# 3. (Optional) Enable AI mode
cp .env.example .env
# then edit .env and set OPENAI_API_KEY=sk-...

# 4. Run
python app.py
```

Open <http://127.0.0.1:5050> in your browser.

---

## Usage

1. Enter the **job role** (e.g. "Senior Backend Engineer").
2. Paste the **full job description**.
3. Upload your **current CV**.
4. Click **Analyze & Build ATS Resume**.
5. Review the score and keyword chips, then click **⬇ Download Word (.docx)**.

The mode badge at the top of the page tells you which engine is being used.

---

## Configuration (`.env`)

```env
# Leave blank to run in offline mode
OPENAI_API_KEY=

# Optional — defaults to gpt-4o-mini (cheap and fast)
OPENAI_MODEL=gpt-4o-mini
```

`.env` is git-ignored by default so your key never gets committed.

---

## How the scoring works

- **Score Before** — % of top JD keywords (uni- and bi-grams, stopword-filtered) already present in your original CV text.
- **Score After** — Same calculation against the rewritten content, plus a small bonus for ATS-friendly formatting (single column, standard sections, no tables).
- Capped at 99 — no resume is ever a 100% machine match.

---

## Project structure

```
resbuild/
├── app.py               # Flask backend: parsing, scoring, DOCX builder, OpenAI rewrite
├── templates/
│   └── index.html       # Single-page UI
├── requirements.txt
├── .env.example         # Copy to .env to enable AI mode
└── .gitignore
```

---

## API endpoints

| Endpoint | Method | Purpose |
| --- | --- | --- |
| `/` | GET | The web UI |
| `/status` | GET | Returns `{mode, model}` — which engine is active |
| `/generate` | POST | Multipart form: `job_role`, `job_description`, `cv` file → JSON with scores, content, download token |
| `/download/<token>` | GET | Returns the generated `.docx` |

---

## Limitations

- Offline mode preserves your original experience bullets word-for-word. To get JD-aligned bullet rewrites, enable AI mode.
- The PDF parser handles most modern PDFs but may struggle with heavily designed multi-column layouts. If extraction looks off, convert your CV to `.docx` first.
- Generated resumes are stored in memory only — restarting the server clears download tokens.

---

## Troubleshooting

**Port already in use**

```bash
lsof -i :5050 -t | xargs kill -9
```

Or run on a different port:

```bash
PORT=8080 python app.py
```

**OpenAI call fails**
The UI shows a yellow warning and automatically falls back to offline mode. Check the message — common causes are an invalid key, no network access, or a model name typo in `.env`.

**CV not parsing**
Make sure the file is a real `.pdf` / `.docx` / `.txt` (not a renamed file). If a PDF was generated from a scanned image, the text layer is missing — re-export from your editor or paste into `.txt`.

---

## License

MIT — do whatever you want with it.
