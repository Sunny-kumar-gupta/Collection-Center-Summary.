# Collection Center Summary Generator

Upload a billing Excel file → get a formatted summary report grouped by
Collection Center with payment-method breakdowns — in one click.

Built with **Python · Flask · Pandas · OpenPyXL** — no database, no
build step.

---

## Features

- **Drag-and-drop upload** with clean, responsive UI
- **Auto-download** — summary file starts downloading the moment processing finishes
- **Grouped totals** per Collection Center (Amount, Discount, Paid, Due, Net)
- **Payment-method breakdown** — Cash, UPI, Card, Bank Transfer + others — per center
- **Walk-in bucket** — blank/null/empty centers → **Walkin Collection**
- **Live `SUM()` grand totals** — formulas, not hardcoded numbers
- **Original sheet preserved** — Summary sheet added at the front
- **Error tolerant** — case-insensitive columns, auto-coercion, empty-row filtering

---

## Project Structure

```
collection-center-summary/
├── app.py                    ← Flask app (main entry point)
├── wsgi.py                   ← WSGI entry for gunicorn
├── core/
│   ├── __init__.py
│   └── summary_generator.py  ← All Excel logic (reusable as a library)
├── templates/
│   └── index.html             ← Upload UI
├── static/
│   ├── css/style.css
│   └── js/app.js
├── samples/
│   └── sample_input.xlsx      ← Working sample file
├── tests/
│   └── test_summary.py       ← 29 pytest tests
├── requirements.txt           ← Python dependencies
├── Procfile                   ← Render / Railway / Heroku start command
├── runtime.txt                ← Python version
├── render.yaml                ← Render one-click deploy blueprint
├── railway.json               ← Railway config
├── Dockerfile                 ← Docker container support
├── .replit                    ← Replit config
├── .gitignore
├── .dockerignore
└── README.md
```

---

## Quick Start (Localhost)

```bash
# 1. Clone
git clone https://github.com/<your-username>/collection-center-summary.git
cd collection-center-summary

# 2. Create virtual environment
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Run
python app.py
```

Open **http://127.0.0.1:5000** → upload an Excel file → summary downloads automatically.

---

## Deploy to Render (Recommended — Free Tier)

### Option A: One-Click Deploy

1. Push this repo to your GitHub account
2. Go to [render.com/deploy](https://render.com/deploy)
3. Connect your GitHub repo
4. Render detects `render.yaml` automatically
5. Click **Create Web Service** → done!

### Option B: Manual Setup

1. Go to [render.com](https://render.com) → **New** → **Web Service**
2. Connect your GitHub repo
3. Set these values:
   - **Runtime:** Python
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app --bind 0.0.0.0:$PORT --timeout 120 --workers 2`
4. Click **Create Web Service**
5. Wait for build → your app is live!

**Health check:** Render automatically pings `/health` to verify the app is running.

---

## Deploy to Railway

1. Go to [railway.app](https://railway.app) → **New Project** → **Deploy from GitHub**
2. Select your repo
3. Railway detects `railway.json` automatically
4. Deployment starts immediately — done!

> Railway auto-detects Python, installs from `requirements.txt`, and reads `railway.json` for the start command.

---

## Deploy to Replit

1. Go to [replit.com](https://replit.com) → **Create Repl** → **Import from GitHub**
2. Paste your repo URL
3. Replit reads `.replit` config automatically
4. Click **Run** → app starts

---

## Deploy with Docker

```bash
# Build
docker build -t collection-center-summary .

# Run
docker run -p 5000:5000 collection-center-summary

# Open http://localhost:5000
```

For production with a custom port:

```bash
docker run -e PORT=8080 -p 8080:8080 collection-center-summary
```

---

## Use as a Python Library

The core logic works without Flask — import it in any script:

```python
from core import generate_summary

generate_summary("my_billing_file.xlsx", "Collection_Center_Summary.xlsx")
```

---

## Expected Input Format

The script looks for these columns (case-insensitive, flexible naming):

| Column            | Required | Notes                                |
| ----------------- | -------- | ------------------------------------ |
| Patient Info      | No       | Kept in original sheet only          |
| Tests/Pack        | No       | Kept in original sheet only          |
| Amount            | Yes*     | Non-numeric values coerced to 0      |
| Discount          | Yes*     | "                                    |
| Paid              | Yes*     | "                                    |
| Due               | Yes*     | "                                    |
| Net Amount        | Yes*     | "                                    |
| Collection Center | Yes*     | Blanks → Walkin Collection           |
| Payment Method    | No       | If present, payment breakdown added  |

*Missing columns are treated as 0 with a warning.

---

## Running Tests

```bash
pip install pytest
pytest -v
```

---

## Troubleshooting

| Problem                         | Fix                                                           |
| ------------------------------- | ------------------------------------------------------------- |
| `ModuleNotFoundError: flask`    | Run `pip install -r requirements.txt`                         |
| Port already in use             | Set a different port: `PORT=8080 python app.py`               |
| Render deploy fails             | Check that `Procfile` and `requirements.txt` are committed    |
| File upload returns 413         | File exceeds 25 MB limit                                      |
| Summary missing payment columns | Your input file has no "Payment Method" column — that's OK    |
| App won't start on Render       | Verify Start Command: `gunicorn app:app --bind 0.0.0.0:$PORT --timeout 120 --workers 2` |

---

## License

MIT — see [LICENSE](./LICENSE).
