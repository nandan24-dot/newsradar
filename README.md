# 📡 NewsRadar — Company Intelligence App

A self-hosted desktop web app that aggregates company news using Google News RSS,
enriches it with Claude AI, and outputs a formatted Excel report.

---

## 🚀 Quick Start (Windows)

1. **Install Python 3.10+** from https://python.org (tick "Add to PATH")
2. **Extract this folder** anywhere (e.g. `C:\NewsRadar`)
3. **Double-click `START.bat`** — it installs dependencies and launches the app
4. **Open your browser** at: http://localhost:5000

---

## 📁 Folder Structure

```
news_app/
├── app.py              ← Flask backend (main server)
├── START.bat           ← Windows launcher
├── requirements.txt    ← Python dependencies
├── config.json         ← Auto-created on first run (your settings)
├── last_report.xlsx    ← Auto-created after each pipeline run
└── templates/
    └── index.html      ← Web UI
```

---

## ⚙️ Configuration

All settings are managed via the web UI at http://localhost:5000

| Setting | Description |
|---|---|
| **Anthropic API Key** | Get from https://console.anthropic.com — enables Claude AI filtering |
| **Companies** | Add/remove companies from the watchlist |
| **Hours lookback** | How far back to search (default: 24h) |
| **Max articles** | Max articles per company (default: 10) |
| **Schedule** | Auto-run every N hours |
| **Email** | Send Excel report via email after each run |

---

## 📧 Email Setup (Gmail)

1. Enable 2-Factor Authentication on your Google account
2. Go to: https://myaccount.google.com/apppasswords
3. Create an App Password for "Mail"
4. Use that 16-character password in the app (NOT your regular Gmail password)

---

## 🔄 Auto-start on Windows Boot (optional)

1. Press `Win+R` → type `shell:startup` → Enter
2. Create a shortcut to `START.bat` in that folder

---

## 📦 Dependencies

- `flask` — web server
- `apscheduler` — scheduled runs
- `anthropic` — Claude AI enrichment
- `requests` — HTTP / RSS fetching
- `openpyxl` — Excel file creation

---

## 💡 Notes

- No API key needed for Google News (uses public RSS feeds)
- Claude API key is optional — without it, raw articles are used directly
- The app runs entirely on your local machine — no data sent anywhere except to Anthropic (if key is set) and Google News RSS
