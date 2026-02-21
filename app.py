"""
News Aggregator - Flask Backend
Run: python app.py
Then open: http://localhost:5000
"""

import os, json, re, time, threading, smtplib, logging
from datetime import datetime, timezone
from urllib.parse import quote_plus
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import xml.etree.ElementTree as ET
from collections import Counter

from flask import Flask, render_template, request, jsonify, send_file
from apscheduler.schedulers.background import BackgroundScheduler

# ── optional imports (graceful if missing) ──────────────────────────────────
try:
    import anthropic
    HAS_ANTHROPIC = True
except ImportError:
    HAS_ANTHROPIC = False

try:
    import requests as req_lib
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ─────────────────────────────────────────────
app = Flask(__name__)
logging.basicConfig(level=logging.INFO)

CONFIG_FILE = "config.json"
LAST_REPORT  = "last_report.xlsx"
LOG_BUFFER   = []        # live log lines
RUN_STATUS   = {"running": False, "progress": 0, "message": "Idle"}

scheduler = BackgroundScheduler()
scheduler.start()

# ── Default config ────────────────────────────────────────────────────────────
DEFAULT_CONFIG = {
    "anthropic_api_key": "",
    "companies": ["Apple", "Tesla", "Microsoft", "Google", "Amazon"],
    "hours_back": 24,
    "max_articles": 10,
    "schedule_enabled": False,
    "schedule_interval_hours": 24,
    "email_enabled": False,
    "email_smtp": "smtp.gmail.com",
    "email_port": 587,
    "email_user": "",
    "email_password": "",
    "email_to": "",
}

def load_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE) as f:
            cfg = json.load(f)
        # merge defaults for any missing keys
        for k, v in DEFAULT_CONFIG.items():
            cfg.setdefault(k, v)
        return cfg
    return DEFAULT_CONFIG.copy()

def save_config(cfg):
    with open(CONFIG_FILE, "w") as f:
        json.dump(cfg, f, indent=2)

def log(msg):
    ts = datetime.now().strftime("%H:%M:%S")
    line = f"[{ts}] {msg}"
    LOG_BUFFER.append(line)
    if len(LOG_BUFFER) > 500:
        LOG_BUFFER.pop(0)
    logging.info(msg)

# ── News fetching ─────────────────────────────────────────────────────────────
def fetch_rss(query, max_results, hours_back):
    if not HAS_REQUESTS:
        log("⚠️  'requests' library not installed.")
        return []
    encoded = quote_plus(query)
    url = f"https://news.google.com/rss/search?q={encoded}&hl=en-US&gl=US&ceid=US:en"
    try:
        resp = req_lib.get(url, timeout=15, headers={"User-Agent": "Mozilla/5.0"})
        resp.raise_for_status()
    except Exception as e:
        log(f"⚠️  RSS fetch failed: {e}")
        return []

    root = ET.fromstring(resp.content)
    cutoff = datetime.now(timezone.utc).timestamp() - hours_back * 3600
    articles = []

    for item in root.findall(".//item"):
        title   = item.findtext("title", "").strip()
        link    = item.findtext("link", "").strip()
        pub_str = item.findtext("pubDate", "").strip()
        source  = item.findtext("source", "").strip()
        desc    = re.sub(r"<[^>]+>", "", item.findtext("description", ""))

        pub_ts, pub_fmt = None, pub_str
        try:
            from email.utils import parsedate_to_datetime
            dt = parsedate_to_datetime(pub_str)
            pub_ts  = dt.timestamp()
            pub_fmt = dt.strftime("%Y-%m-%d %H:%M UTC")
        except Exception:
            pass

        if pub_ts and pub_ts < cutoff:
            continue

        articles.append({"title": title, "url": link, "published": pub_fmt,
                         "source": source, "description": desc})
        if len(articles) >= max_results:
            break

    return articles

def claude_enrich(company, articles, api_key):
    if not HAS_ANTHROPIC or not api_key:
        return [{"company": company, "headline": a["title"], "date_time": a["published"],
                 "author": "Not specified", "summary": a["description"],
                 "source": a["source"], "url": a["url"]} for a in articles]

    client = anthropic.Anthropic(api_key=api_key)
    articles_text = "\n\n".join(
        f"[{i+1}] Title: {a['title']}\n    Source: {a['source']}\n"
        f"    Published: {a['published']}\n    URL: {a['url']}\n"
        f"    Summary: {a['description'][:300]}"
        for i, a in enumerate(articles)
    )
    prompt = f"""You are a financial news analyst. I searched Google News for "{company}".

{articles_text}

Filter to articles DIRECTLY relevant to {company} as a company. Return ONLY a JSON array:
[{{"index":<n>,"headline":"...","date_time":"...","author":"...","summary":"2-3 sentence summary"}}]
If none relevant, return []"""

    try:
        msg = client.messages.create(
            model="claude-opus-4-6",
            max_tokens=2000,
            messages=[{"role": "user", "content": prompt}]
        )
        raw = msg.content[0].text.strip()
        match = re.search(r'\[.*\]', raw, re.DOTALL)
        data = json.loads(match.group() if match else raw)
        enriched = []
        for item in data:
            idx = item.get("index", 1) - 1
            orig = articles[idx] if 0 <= idx < len(articles) else {}
            enriched.append({
                "company": company,
                "headline": item.get("headline", orig.get("title", "")),
                "date_time": item.get("date_time", orig.get("published", "")),
                "author": item.get("author", "Not specified"),
                "summary": item.get("summary", orig.get("description", "")),
                "source": orig.get("source", ""),
                "url": orig.get("url", ""),
            })
        return enriched
    except Exception as e:
        log(f"⚠️  Claude error for {company}: {e}")
        return [{"company": company, "headline": a["title"], "date_time": a["published"],
                 "author": "Not specified", "summary": a["description"],
                 "source": a["source"], "url": a["url"]} for a in articles]

# ── Excel builder ─────────────────────────────────────────────────────────────
def build_excel(all_articles, output_path):
    if not HAS_OPENPYXL:
        log("⚠️  openpyxl not installed.")
        return False

    wb = Workbook()
    ws = wb.active
    ws.title = "News Feed"

    hdr_font  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
    hdr_fill  = PatternFill("solid", start_color="1A2B4A")
    sep_fill  = PatternFill("solid", start_color="D6E4F0")
    sep_font  = Font(name="Calibri", bold=True, size=10, color="1A2B4A")
    body_font = Font(name="Calibri", size=10)
    alt_fill  = PatternFill("solid", start_color="F5F9FC")
    border    = Border(left=Side(style="thin", color="DDDDDD"),
                       right=Side(style="thin", color="DDDDDD"),
                       top=Side(style="thin", color="DDDDDD"),
                       bottom=Side(style="thin", color="DDDDDD"))

    # Title
    ws.merge_cells("A1:H1")
    tc = ws["A1"]
    tc.value = f"📰 Company News Report  ·  Generated {datetime.now().strftime('%d %b %Y, %H:%M')}"
    tc.font  = Font(name="Calibri", bold=True, size=13, color="1A2B4A")
    tc.alignment = Alignment(horizontal="center", vertical="center")
    tc.fill = PatternFill("solid", start_color="EBF3FB")
    ws.row_dimensions[1].height = 32

    headers    = ["#", "Company", "Headline", "Date / Time", "Author", "Source", "Summary", "URL"]
    col_widths = [5, 15, 48, 22, 18, 18, 65, 40]

    ws.append([""] * 8)
    ws.row_dimensions[2].height = 6

    for i, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=i, value=h)
        c.font = hdr_font; c.fill = hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    ws.row_dimensions[3].height = 24

    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.freeze_panes = "A4"

    row_num, counter, current_co, alt = 4, 0, None, False

    for art in all_articles:
        if art["company"] != current_co:
            current_co = art["company"]
            alt = False
            ws.merge_cells(f"A{row_num}:H{row_num}")
            sc = ws.cell(row=row_num, column=1, value=f"  ▸  {current_co.upper()}")
            sc.font = sep_font; sc.fill = sep_fill
            sc.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[row_num].height = 20
            row_num += 1

        counter += 1
        row_fill = alt_fill if alt else None
        alt = not alt

        vals = [counter, art["company"], art["headline"], art["date_time"],
                art["author"], art["source"], art["summary"], art["url"]]
        aligns = ["center","center","left","center","center","center","left","left"]

        for col, (val, aln) in enumerate(zip(vals, aligns), 1):
            c = ws.cell(row=row_num, column=col, value=val)
            c.font = body_font
            c.alignment = Alignment(horizontal=aln, vertical="top", wrap_text=True)
            c.border = border
            if row_fill:
                c.fill = row_fill

        ws.row_dimensions[row_num].height = 75
        row_num += 1

    # Summary sheet
    ws2 = wb.create_sheet("Summary")
    for cell, val in [("A1","Company"),("B1","Articles")]:
        ws2[cell] = val
        ws2[cell].font = Font(bold=True, name="Calibri")
    counts = Counter(a["company"] for a in all_articles)
    for i,(co,cnt) in enumerate(counts.items(), 2):
        ws2[f"A{i}"] = co; ws2[f"B{i}"] = cnt
    n = len(counts)
    ws2[f"A{n+2}"] = "TOTAL"
    ws2[f"B{n+2}"] = f"=SUM(B2:B{n+1})"
    ws2[f"A{n+2}"].font = Font(bold=True, name="Calibri")
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 14

    wb.save(output_path)
    return True

# ── Email sender ──────────────────────────────────────────────────────────────
def send_email(cfg, filepath):
    try:
        msg = MIMEMultipart()
        msg["From"]    = cfg["email_user"]
        msg["To"]      = cfg["email_to"]
        msg["Subject"] = f"📰 Company News Report – {datetime.now().strftime('%d %b %Y')}"
        msg.attach(MIMEText("Please find the latest company news report attached.", "plain"))

        with open(filepath, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(filepath)}"')
        msg.attach(part)

        with smtplib.SMTP(cfg["email_smtp"], cfg["email_port"]) as server:
            server.starttls()
            server.login(cfg["email_user"], cfg["email_password"])
            server.sendmail(cfg["email_user"], cfg["email_to"], msg.as_string())
        log("✅ Email sent successfully!")
        return True
    except Exception as e:
        log(f"❌ Email failed: {e}")
        return False

# ── Main pipeline ─────────────────────────────────────────────────────────────
def run_pipeline():
    global RUN_STATUS
    if RUN_STATUS["running"]:
        log("⚠️  Pipeline already running.")
        return

    RUN_STATUS = {"running": True, "progress": 0, "message": "Starting..."}
    cfg = load_config()
    companies = cfg["companies"]
    all_articles = []

    try:
        for i, company in enumerate(companies):
            pct = int((i / len(companies)) * 80)
            RUN_STATUS = {"running": True, "progress": pct, "message": f"Fetching: {company}"}
            log(f"🔍 Searching news for: {company}")

            raw = fetch_rss(f"{company} news", cfg["max_articles"] * 2, cfg["hours_back"])
            log(f"   Found {len(raw)} raw articles")

            if raw:
                if cfg.get("anthropic_api_key"):
                    log(f"   🤖 Running Claude analysis...")
                enriched = claude_enrich(company, raw[:cfg["max_articles"]*2],
                                         cfg.get("anthropic_api_key", ""))
                enriched = enriched[:cfg["max_articles"]]
                log(f"   ✅ {len(enriched)} articles selected")
                all_articles.extend(enriched)

            time.sleep(0.3)

        RUN_STATUS = {"running": True, "progress": 85, "message": "Building Excel..."}
        log("📊 Building Excel report...")
        success = build_excel(all_articles, LAST_REPORT)

        if success:
            log(f"✅ Report ready! {len(all_articles)} articles across {len(companies)} companies.")
            if cfg.get("email_enabled") and cfg.get("email_user"):
                RUN_STATUS = {"running": True, "progress": 95, "message": "Sending email..."}
                log("📧 Sending email...")
                send_email(cfg, LAST_REPORT)
        else:
            log("❌ Excel build failed.")

    except Exception as e:
        log(f"❌ Pipeline error: {e}")
    finally:
        RUN_STATUS = {"running": False, "progress": 100, "message": "Done"}

# ── Flask routes ──────────────────────────────────────────────────────────────
@app.route("/")
def index():
    return render_template("index.html")

@app.route("/api/config", methods=["GET"])
def api_get_config():
    cfg = load_config()
    safe = cfg.copy()
    # Mask password in response
    if safe.get("email_password"):
        safe["email_password"] = "••••••••"
    return jsonify(safe)

@app.route("/api/config", methods=["POST"])
def api_save_config():
    cfg = load_config()
    data = request.json
    for k, v in data.items():
        if k == "email_password" and v == "••••••••":
            continue  # don't overwrite with masked value
        cfg[k] = v
    save_config(cfg)
    reschedule(cfg)
    return jsonify({"status": "ok"})

@app.route("/api/run", methods=["POST"])
def api_run():
    thread = threading.Thread(target=run_pipeline, daemon=True)
    thread.start()
    return jsonify({"status": "started"})

@app.route("/api/status")
def api_status():
    return jsonify({**RUN_STATUS, "log": LOG_BUFFER[-80:]})

@app.route("/api/download")
def api_download():
    if os.path.exists(LAST_REPORT):
        return send_file(LAST_REPORT, as_attachment=True,
                         download_name=f"news_report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
    return jsonify({"error": "No report yet"}), 404

@app.route("/api/test_email", methods=["POST"])
def api_test_email():
    cfg = load_config()
    if not os.path.exists(LAST_REPORT):
        return jsonify({"error": "Run pipeline first to generate a report"}), 400
    ok = send_email(cfg, LAST_REPORT)
    return jsonify({"status": "sent" if ok else "failed"})

# ── Scheduler ─────────────────────────────────────────────────────────────────
def reschedule(cfg):
    scheduler.remove_all_jobs()
    if cfg.get("schedule_enabled"):
        hours = int(cfg.get("schedule_interval_hours", 24))
        scheduler.add_job(run_pipeline, "interval", hours=hours,
                          id="pipeline", replace_existing=True)
        log(f"⏰ Scheduled: every {hours} hours")
    else:
        log("⏰ Scheduler disabled")

if __name__ == "__main__":
    reschedule(load_config())
    log("🚀 News Aggregator started — http://localhost:5000")
    app.run(debug=False, port=5000, use_reloader=False)
