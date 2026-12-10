"""
Academic Research Writeup Agent — Web Interface
Run:  python web_app.py
Open: http://localhost:5000

POST /generate  JSON: { "project_topic": "...", "research_level": "undergraduate"|"postgraduate"|"phd" }
"""

import os
import sys
import re
import uuid
import queue
import threading
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.base       import MIMEBase
from email.mime.text       import MIMEText
from email                 import encoders

import functools
import sqlite3
from datetime import datetime, timezone, timedelta
from flask import (
    Flask, render_template_string, request,
    jsonify, Response, send_file, abort,
    session, redirect, url_for
)
from werkzeug.security import generate_password_hash, check_password_hash

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

# ── Config: read from environment variables (Docker) or fall back to config.py ──
try:
    import config as _cfg
    class config:
        ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY") or _cfg.ANTHROPIC_API_KEY
        MODEL             = os.environ.get("MODEL")             or getattr(_cfg, "MODEL", "claude-sonnet-5-5")
        SMTP_HOST         = os.environ.get("SMTP_HOST")         or getattr(_cfg, "SMTP_HOST", "smtp.gmail.com")
        SMTP_PORT         = int(os.environ.get("SMTP_PORT", 0)) or getattr(_cfg, "SMTP_PORT", 587)
        SMTP_USER         = os.environ.get("SMTP_USER")         or getattr(_cfg, "SMTP_USER", "")
        SMTP_PASSWORD     = os.environ.get("SMTP_PASSWORD")     or getattr(_cfg, "SMTP_PASSWORD", "")
        RECIPIENT_EMAILS  = (
            [e.strip() for e in os.environ["RECIPIENT_EMAILS"].split(",") if e.strip()]
            if os.environ.get("RECIPIENT_EMAILS")
            else getattr(_cfg, "RECIPIENT_EMAILS", [])
        )
except ImportError:
    class config:
        ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
        MODEL             = os.environ.get("MODEL", "claude-sonnet-5-5")
        SMTP_HOST         = os.environ.get("SMTP_HOST", "smtp.gmail.com")
        SMTP_PORT         = int(os.environ.get("SMTP_PORT", "587"))
        SMTP_USER         = os.environ.get("SMTP_USER", "")
        SMTP_PASSWORD     = os.environ.get("SMTP_PASSWORD", "")
        RECIPIENT_EMAILS  = [
            e.strip() for e in os.environ.get("RECIPIENT_EMAILS", "").split(",") if e.strip()
        ]

import research_agent

app = Flask(__name__)
def _get_or_create_secret_key():
    env_key = os.environ.get("SECRET_KEY")
    if env_key:
        return env_key
    # No SECRET_KEY in env: use a persistent file on the volume mount so sessions
    # survive container restarts. /app/downloads is the only mounted volume.
    _key_dir = "/app/downloads" if os.path.isdir("/app/downloads") else os.path.dirname(os.path.abspath(__file__))
    key_file = os.path.join(_key_dir, ".secret_key")
    if os.path.exists(key_file):
        with open(key_file, "rb") as f:
            return f.read()
    key = os.urandom(32)
    try:
        with open(key_file, "wb") as f:
            f.write(key)
    except OSError:
        pass
    return key

app.secret_key = _get_or_create_secret_key()
app.permanent_session_lifetime = timedelta(hours=24)

# ─── Database ────────────────────────────────────────────
def _get_db():
    db_path = os.path.join(OUTPUT_DIR, "app.db")
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    return conn

def _init_db():
    conn = _get_db()
    conn.execute("""
        CREATE TABLE IF NOT EXISTS users (
            username     TEXT PRIMARY KEY,
            password_hash TEXT NOT NULL,
            is_admin     INTEGER NOT NULL DEFAULT 0
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS documents (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            username     TEXT NOT NULL,
            topic        TEXT NOT NULL,
            chapters     TEXT NOT NULL,
            generated_at TEXT NOT NULL,
            job_id       TEXT,
            filename     TEXT
        )
    """)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS jobs (
            job_id     TEXT PRIMARY KEY,
            status     TEXT NOT NULL DEFAULT 'running',
            file_path  TEXT,
            filename   TEXT,
            error      TEXT,
            emailed    INTEGER NOT NULL DEFAULT 0,
            created_at REAL NOT NULL
        )
    """)
    conn.execute(
        "INSERT OR IGNORE INTO users (username, password_hash, is_admin) VALUES (?, ?, ?)",
        ("ogechi", generate_password_hash("ineedpasswords2"), 0)
    )
    conn.execute(
        "INSERT OR IGNORE INTO users (username, password_hash, is_admin) VALUES (?, ?, ?)",
        ("control", generate_password_hash("ineedpasswords2"), 1)
    )
    conn.commit()
    conn.close()

def _fmt_chapters(chapters_list):
    if not chapters_list:
        return "Ch. 1–5"
    chs = sorted(chapters_list)
    if chs == list(range(1, 6)):
        return "Ch. 1–5"
    if len(chs) == 1:
        return f"Ch. {chs[0]} only"
    if chs == list(range(chs[0], chs[-1] + 1)):
        return f"Ch. {chs[0]}–{chs[-1]}"
    return "Ch. " + ", ".join(str(c) for c in chs)

# ─── Auth ────────────────────────────────────────────────
def login_required(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user"):
            return redirect(url_for("login", next=request.path))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user"):
            return redirect(url_for("login", next=request.path))
        if not session.get("is_admin"):
            abort(403)
        return f(*args, **kwargs)
    return decorated

LOGIN_HTML = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Sign In — Research Agent</title>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{min-height:100vh;display:flex;align-items:center;justify-content:center;
       background:#0f172a;font-family:'Segoe UI',system-ui,sans-serif}
  .card{background:#1e293b;border:1px solid #334155;border-radius:12px;
        padding:2.5rem 2rem;width:100%;max-width:380px;box-shadow:0 20px 60px rgba(0,0,0,.5)}
  h1{color:#f1f5f9;font-size:1.4rem;font-weight:700;margin-bottom:.4rem;text-align:center}
  p.sub{color:#94a3b8;font-size:.85rem;text-align:center;margin-bottom:1.8rem}
  label{display:block;color:#94a3b8;font-size:.78rem;font-weight:600;
        letter-spacing:.05em;margin-bottom:.4rem;text-transform:uppercase}
  input{width:100%;padding:.7rem 1rem;background:#0f172a;border:1px solid #334155;
        border-radius:8px;color:#f1f5f9;font-size:.95rem;outline:none;
        transition:border-color .2s}
  input:focus{border-color:#6366f1}
  .field{margin-bottom:1.2rem}
  button{width:100%;padding:.8rem;background:#6366f1;color:#fff;font-size:.95rem;
         font-weight:600;border:none;border-radius:8px;cursor:pointer;margin-top:.4rem;
         transition:background .2s}
  button:hover{background:#4f46e5}
  .error{background:#450a0a;border:1px solid #7f1d1d;color:#fca5a5;
         border-radius:8px;padding:.7rem 1rem;font-size:.85rem;margin-bottom:1rem}
</style>
</head>
<body>
<div class="card">
  <h1>Research Agent</h1>
  <p class="sub">Sign in to continue</p>
  {% if error %}<div class="error">{{ error }}</div>{% endif %}
  <form method="post">
    <div class="field">
      <label>Username</label>
      <input name="username" type="text" autocomplete="username" autofocus required>
    </div>
    <div class="field">
      <label>Password</label>
      <input name="password" type="password" autocomplete="current-password" required>
    </div>
    <button type="submit">Sign In</button>
  </form>
</div>
</body>
</html>"""

ADMIN_HTML = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Admin — Research Agent</title>
<style>
  *{box-sizing:border-box;margin:0;padding:0}
  body{background:#0f172a;color:#e2e8f0;font-family:'Segoe UI',system-ui,sans-serif;padding:2rem 1rem;min-height:100vh}
  h1{font-size:1.4rem;font-weight:700;color:#f1f5f9;margin-bottom:.3rem}
  .sub{color:#64748b;font-size:.82rem;margin-bottom:2rem}
  h2{font-size:1rem;font-weight:600;color:#94a3b8;text-transform:uppercase;letter-spacing:.07em;margin-bottom:1rem;margin-top:2rem}
  .card{background:#1e293b;border:1px solid #334155;border-radius:10px;padding:1.5rem;margin-bottom:1.5rem}
  table{width:100%;border-collapse:collapse;font-size:.88rem}
  th{text-align:left;padding:.55rem .75rem;background:#0f172a;color:#64748b;font-weight:600;font-size:.75rem;text-transform:uppercase;letter-spacing:.05em;border-bottom:1px solid #334155}
  td{padding:.6rem .75rem;border-bottom:1px solid #1e293b;vertical-align:middle}
  tr:last-child td{border-bottom:none}
  tr:hover td{background:#1e293b44}
  .badge{display:inline-block;padding:.15rem .55rem;border-radius:999px;font-size:.72rem;font-weight:600}
  .badge-admin{background:#312e81;color:#a5b4fc}
  .badge-user{background:#0f2e1f;color:#4ade80}
  .btn{display:inline-flex;align-items:center;padding:.35rem .85rem;border-radius:6px;font-size:.82rem;font-weight:600;border:none;cursor:pointer;text-decoration:none;transition:background .15s}
  .btn-red{background:#7f1d1d;color:#fca5a5}.btn-red:hover{background:#991b1b}
  .btn-green{background:#14532d;color:#86efac}.btn-green:hover{background:#166534}
  .btn-ghost{background:#334155;color:#cbd5e1}.btn-ghost:hover{background:#475569}
  form.inline{display:inline}
  .add-form{display:flex;gap:.75rem;flex-wrap:wrap;align-items:flex-end;margin-top:1rem}
  .add-form label{display:block;color:#64748b;font-size:.75rem;font-weight:600;text-transform:uppercase;margin-bottom:.3rem}
  .add-form input{padding:.5rem .85rem;background:#0f172a;border:1px solid #334155;border-radius:7px;color:#f1f5f9;font-size:.88rem;outline:none;width:160px}
  .add-form input:focus{border-color:#6366f1}
  .add-form select{padding:.5rem .85rem;background:#0f172a;border:1px solid #334155;border-radius:7px;color:#f1f5f9;font-size:.88rem;outline:none}
  .dl-link{color:#818cf8;text-decoration:none;font-size:.82rem}.dl-link:hover{color:#a5b4fc;text-decoration:underline}
  .flash{padding:.65rem 1rem;border-radius:8px;font-size:.85rem;margin-bottom:1rem}
  .flash-ok{background:#0f2e1f;border:1px solid #166534;color:#86efac}
  .flash-err{background:#450a0a;border:1px solid #7f1d1d;color:#fca5a5}
  .topbar{display:flex;justify-content:space-between;align-items:center;margin-bottom:2rem}
  .overflow{overflow-x:auto}
  .empty{color:#475569;font-size:.85rem;padding:.75rem 0;text-align:center}
</style>
</head>
<body>
<div class="topbar">
  <div>
    <h1>Admin Panel</h1>
    <p class="sub">Research Agent — logged in as <strong>{{ current_user }}</strong></p>
  </div>
  <div style="display:flex;gap:.75rem">
    <a href="/" class="btn btn-ghost">← App</a>
    <a href="/logout" class="btn btn-red">Sign Out</a>
  </div>
</div>

{% if flash_ok %}<div class="flash flash-ok">{{ flash_ok }}</div>{% endif %}
{% if flash_err %}<div class="flash flash-err">{{ flash_err }}</div>{% endif %}

<h2>User Management</h2>
<div class="card">
  <div class="overflow">
  <table>
    <thead>
      <tr><th>Username</th><th>Role</th><th>Action</th></tr>
    </thead>
    <tbody>
      {% for u in users %}
      <tr>
        <td>{{ u.username }}</td>
        <td>
          {% if u.is_admin %}<span class="badge badge-admin">Admin</span>
          {% else %}<span class="badge badge-user">User</span>{% endif %}
        </td>
        <td>
          {% if not u.is_admin %}
          <form class="inline" method="post" action="/admin/users/remove/{{ u.username }}"
                onsubmit="return confirm('Remove user {{ u.username }}?')">
            <button class="btn btn-red" type="submit">Remove</button>
          </form>
          {% else %}
          <span style="color:#475569;font-size:.8rem">Protected</span>
          {% endif %}
        </td>
      </tr>
      {% endfor %}
    </tbody>
  </table>
  </div>

  <form class="add-form" method="post" action="/admin/users/add">
    <div>
      <label>Username</label>
      <input name="username" type="text" required autocomplete="off" placeholder="username">
    </div>
    <div>
      <label>Password</label>
      <input name="password" type="password" required placeholder="password">
    </div>
    <div>
      <label>Role</label>
      <select name="role">
        <option value="user">User</option>
        <option value="admin">Admin</option>
      </select>
    </div>
    <div style="padding-top:1.4rem">
      <button class="btn btn-green" type="submit">Add User</button>
    </div>
  </form>
</div>

<h2>Document History</h2>
<div class="card">
  <div class="overflow">
  <table>
    <thead>
      <tr><th>User</th><th>Topic</th><th>Chapters</th><th>Date</th><th>Time (UTC)</th><th>Document</th></tr>
    </thead>
    <tbody>
      {% if docs %}
        {% for d in docs %}
        <tr>
          <td>{{ d.username }}</td>
          <td style="max-width:280px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="{{ d.topic }}">{{ d.topic }}</td>
          <td>{{ d.chapters }}</td>
          <td>{{ d.generated_at[:10] }}</td>
          <td>{{ d.generated_at[11:16] }}</td>
          <td>
            {% if d.job_id %}
            <a class="dl-link" href="/download/{{ d.job_id }}">⬇ Download</a>
            {% else %}<span style="color:#475569">—</span>{% endif %}
          </td>
        </tr>
        {% endfor %}
      {% else %}
        <tr><td colspan="6" class="empty">No documents generated yet.</td></tr>
      {% endif %}
    </tbody>
  </table>
  </div>
</div>
</body>
</html>"""

JOBS: dict[str, dict] = {}
OUTPUT_DIR = (
    "/app/downloads"
    if os.path.exists("/app")
    else os.path.join(os.path.dirname(os.path.abspath(__file__)), "downloads")
)
os.makedirs(OUTPUT_DIR, exist_ok=True)
_init_db()


# ─────────────────────────────────────────────────────────
#  EMAIL HELPER
# ─────────────────────────────────────────────────────────

def send_email(file_path: str, filename: str, topic: str,
               research_level: str, log_fn=None,
               extra_recipients: list | None = None):
    """Send the finished .docx to config.RECIPIENT_EMAILS + any extra_recipients."""
    def _log(msg):
        if log_fn:
            log_fn(msg)

    recipients = list(config.RECIPIENT_EMAILS)
    if extra_recipients:
        for em in extra_recipients:
            if em and em not in recipients:
                recipients.append(em)

    if not recipients:
        _log("  ⚠  No recipient emails configured — skipping email.")
        return

    _log(f"  Sending email to: {', '.join(recipients)}")

    level_label = research_agent.LEVEL_PROFILES[research_level]["label"]
    subject     = f"Research Document Ready: {topic[:60]}"
    body        = (
        f"Hello,\n\n"
        f"Your {level_label} research document has been generated.\n\n"
        f"Topic          : {topic}\n"
        f"Research Level : {level_label}\n"
        f"Document       : {filename}\n\n"
        f"The document is attached to this email.\n\n"
        f"Best regards,\nAcademic Research Agent"
    )

    msg = MIMEMultipart()
    msg["From"]    = config.SMTP_USER
    msg["To"]      = ", ".join(recipients)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    # Attach the .docx
    with open(file_path, "rb") as f:
        part = MIMEBase("application",
                        "vnd.openxmlformats-officedocument.wordprocessingml.document")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{filename}"')
    msg.attach(part)

    try:
        with smtplib.SMTP(config.SMTP_HOST, config.SMTP_PORT, timeout=30) as server:
            server.ehlo()
            server.starttls()
            server.login(config.SMTP_USER, config.SMTP_PASSWORD)
            server.sendmail(config.SMTP_USER, recipients, msg.as_string())
        _log(f"  ✓ Email sent successfully to {len(recipients)} recipient(s)")
    except Exception as exc:
        _log(f"  ⚠  Email failed: {exc}")


# ─────────────────────────────────────────────────────────
#  HTML TEMPLATE
# ─────────────────────────────────────────────────────────
HTML = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width,initial-scale=1.0"/>
<title>Academic Research Agent</title>
<style>
:root{
  --bg:#0F1923;--card:#172130;--border:#253347;
  --accent:#4A90D9;--accent2:#5BA3F5;
  --success:#4CAF50;--warn:#FFA726;--error:#EF5350;
  --text:#E8F0FE;--muted:#7A9BBF;
}
*{box-sizing:border-box;margin:0;padding:0}
body{background:var(--bg);color:var(--text);font-family:'Segoe UI',system-ui,sans-serif;min-height:100vh}

header{background:var(--card);border-bottom:1px solid var(--border);padding:22px 0;text-align:center}
header h1{font-size:1.7rem;font-weight:700;color:#fff}
header p{color:var(--muted);font-size:.9rem;margin-top:4px}

main{max-width:780px;margin:32px auto;padding:0 16px}

.card{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:28px 32px;margin-bottom:20px}
.card h2{font-size:1rem;font-weight:700;color:var(--accent);margin-bottom:16px;letter-spacing:.04em;text-transform:uppercase}

label{display:block;font-size:.8rem;font-weight:700;color:var(--muted);margin-bottom:6px;text-transform:uppercase;letter-spacing:.05em}
input[type=text],input[type=email],input[type=tel]{width:100%;background:#0F1923;border:1px solid var(--border);border-radius:8px;color:var(--text);font-size:1rem;padding:12px 14px;outline:none;transition:border .2s}
input:focus{border-color:var(--accent)}
.form-group{margin-bottom:20px}
.row-2{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.divider{border:none;border-top:1px solid var(--border);margin:4px 0 20px}

/* Chapter selector */
.chapter-grid{display:flex;gap:8px;margin-top:4px;flex-wrap:wrap}
.ch-btn{flex:1;min-width:52px;padding:10px 4px;text-align:center;background:#0F1923;border:1.5px solid var(--border);border-radius:8px;cursor:pointer;font-size:.88rem;font-weight:700;color:var(--muted);transition:all .2s;user-select:none}
.ch-btn:hover{border-color:var(--accent);color:var(--accent)}
.ch-btn.selected{background:var(--accent);border-color:var(--accent);color:#fff}
.ch-btn.locked{opacity:.35;cursor:not-allowed;pointer-events:none}
.ch-note{font-size:.72rem;color:var(--muted);margin-top:6px}
.ch-sub{display:block;font-size:.6rem;margin-top:3px;font-weight:400;opacity:.8}
.ch-quick{display:flex;gap:6px;margin-top:7px;flex-wrap:wrap}
.ch-quick button{background:none;border:1px solid var(--border);border-radius:5px;color:var(--muted);font-size:.72rem;padding:4px 9px;cursor:pointer;transition:all .2s}
.ch-quick button:hover{border-color:var(--accent);color:var(--accent)}
.ch-summary{font-size:.78rem;color:var(--accent);margin-top:6px;min-height:1.2em}

/* Front matter toggles */
.fm-checks{display:flex;gap:10px;flex-wrap:wrap;margin-top:6px}
.fm-check{display:flex;align-items:center;gap:7px;background:#0F1923;border:1.5px solid var(--border);border-radius:8px;padding:9px 14px;cursor:pointer;user-select:none;transition:border .2s,background .2s}
.fm-check:hover{border-color:var(--accent)}
.fm-check.active{border-color:var(--accent);background:#152233}
.fm-check input[type=checkbox]{display:none}
.fm-check-icon{font-size:1rem}
.fm-check-label{font-size:.82rem;font-weight:600;color:var(--text)}
.fm-note{font-size:.73rem;color:var(--muted);margin-top:7px}

/* Custom TOC */
.toc-toggle{display:flex;align-items:center;gap:8px;cursor:pointer;margin-top:4px;user-select:none}
.toc-toggle input[type=checkbox]{width:16px;height:16px;accent-color:var(--accent);cursor:pointer}
.toc-toggle span{font-size:.82rem;color:var(--muted)}
#custom-toc-wrap{display:none;margin-top:10px}
#custom-toc{width:100%;background:#0F1923;border:1px solid var(--border);border-radius:8px;color:var(--text);font-size:.82rem;font-family:Consolas,monospace;padding:10px 12px;outline:none;resize:vertical;min-height:130px;transition:border .2s;line-height:1.6}
#custom-toc:focus{border-color:var(--accent)}
.toc-hint{font-size:.72rem;color:var(--muted);margin-top:5px;line-height:1.5}

/* Custom instructions */
.ci-toggle{display:flex;align-items:center;gap:8px;cursor:pointer;user-select:none}
.ci-toggle input[type=checkbox]{width:16px;height:16px;accent-color:var(--accent);cursor:pointer}
.ci-toggle span{font-size:.82rem;color:var(--muted)}
#ci-wrap{display:none;margin-top:10px}
#custom-instructions{width:100%;background:#0F1923;border:1px solid var(--border);border-radius:8px;color:var(--text);font-size:.85rem;padding:11px 14px;outline:none;resize:vertical;min-height:100px;transition:border .2s;line-height:1.65}
#custom-instructions:focus{border-color:var(--accent)}
#custom-instructions::placeholder{color:#3A5A7A}
.ci-hint{font-size:.72rem;color:var(--muted);margin-top:5px;line-height:1.5}

/* Level selector */
.level-grid{display:grid;grid-template-columns:1fr 1fr 1fr;gap:12px;margin-top:4px}
.level-card{
  background:#0F1923;border:2px solid var(--border);border-radius:10px;
  padding:16px 14px;cursor:pointer;transition:border .2s,background .2s;text-align:center
}
.level-card:hover{border-color:var(--accent);background:#152233}
.level-card.selected{border-color:var(--accent);background:#152233}
.level-title{font-size:1rem;font-weight:700;color:var(--text);margin-bottom:6px}
.level-desc{font-size:.78rem;color:var(--muted);line-height:1.5}

/* Steps */
.steps{display:flex;counter-reset:step;margin-bottom:10px}
.step{flex:1;text-align:center;font-size:.78rem;color:var(--muted);padding:6px 4px;position:relative}
.step::before{counter-increment:step;content:counter(step);display:block;width:26px;height:26px;border-radius:50%;background:var(--border);color:var(--muted);font-weight:700;line-height:26px;margin:0 auto 5px;font-size:.8rem}
.step.active::before{background:var(--accent);color:#fff}
.step.done::before{background:var(--success);color:#fff;content:"✓"}

/* Buttons */
.btn{display:inline-flex;align-items:center;gap:8px;background:var(--accent);color:#fff;border:none;border-radius:9px;font-size:1rem;font-weight:600;padding:13px 28px;cursor:pointer;transition:background .2s;width:100%;justify-content:center}
.btn:hover{background:var(--accent2)}
.btn:disabled{background:#2A3F55;color:#4A6080;cursor:not-allowed}
.btn-success{background:var(--success)}
.btn-success:hover{background:#43A047}

/* Progress */
#progress-section{display:none}
.pbar-wrap{background:#0F1923;border-radius:999px;height:7px;margin:10px 0 18px;overflow:hidden}
.pbar{height:100%;background:var(--accent);border-radius:999px;animation:slide 1.4s ease-in-out infinite;width:35%}
@keyframes slide{0%{transform:translateX(-120%)}100%{transform:translateX(320%)}}

#log{background:#080F18;border:1px solid var(--border);border-radius:8px;font-family:Consolas,monospace;font-size:.82rem;line-height:1.6;color:#94B8D8;padding:14px 16px;height:280px;overflow-y:auto;white-space:pre-wrap}
.la{color:var(--accent)}.ls{color:var(--success);font-weight:600}.le{color:var(--error)}.lh{color:var(--accent);font-weight:700}

/* Download */
#download-section{display:none}
.dl-box{background:linear-gradient(135deg,#1A3025,#152B1E);border:1px solid #2E6040;border-radius:10px;padding:24px;text-align:center}
.dl-box .icon{font-size:2.6rem;margin-bottom:8px}
.dl-box p{color:#7AC99A;font-size:.88rem;margin-bottom:16px}

.email-note{background:#1A2A1A;border:1px solid #2E6040;border-radius:8px;padding:12px 16px;color:#7AC99A;font-size:.82rem;margin-top:12px;text-align:left}

@media(max-width:560px){.card{padding:20px 16px}.level-grid{grid-template-columns:1fr}.row-2{grid-template-columns:1fr}.chapter-grid{flex-wrap:wrap}.ch-btn{min-width:54px;flex:none}}
</style>
</head>
<body>

<header>
  <h1>📄 Academic Research Writeup Agent</h1>
  <p>Enter your details below — receive a complete Word document by email</p>
</header>

<main>

  <div class="steps" id="steps">
    <div class="step active" id="step1">Enter Details</div>
    <div class="step" id="step2">Generating</div>
    <div class="step" id="step3">Done</div>
  </div>

  <!-- ── Input form ── -->
  <div id="form-section">
    <div class="card">
      <h2>📝 Research Details</h2>

      <div class="form-group">
        <label>Project Topic</label>
        <input type="text" id="topic"
               placeholder="e.g. The Impact of AI on Healthcare Delivery in Sub-Saharan Africa"/>
      </div>

      <div class="form-group">
        <label>Research Level</label>
        <div class="level-grid">
          <div class="level-card selected" data-level="undergraduate" onclick="selectLevel(this)">
            <div class="level-title">🎓 Undergraduate</div>
            <div class="level-desc">Clear and accessible.<br>Solid analysis. Straightforward methodology.</div>
          </div>
          <div class="level-card" data-level="postgraduate" onclick="selectLevel(this)">
            <div class="level-title">🏛️ Postgraduate</div>
            <div class="level-desc">Critical engagement with theory.<br>Epistemological depth. Advanced methodology.</div>
          </div>
          <div class="level-card" data-level="phd" onclick="selectLevel(this)">
            <div class="level-title">🔬 PhD</div>
            <div class="level-desc">Sophisticated theoretical engagement.<br>Ontological positioning. Rigorous scholarship.</div>
          </div>
        </div>
      </div>

      <div class="form-group">
        <label>Chapters to Generate</label>
        <div class="chapter-grid">
          <div class="ch-btn selected" data-ch="1" onclick="toggleChapter(this)">1<span class="ch-sub">Intro</span></div>
          <div class="ch-btn selected" data-ch="2" onclick="toggleChapter(this)">2<span class="ch-sub">Lit. Rev.</span></div>
          <div class="ch-btn selected" data-ch="3" onclick="toggleChapter(this)">3<span class="ch-sub">Methodology</span></div>
          <div class="ch-btn selected" data-ch="4" onclick="toggleChapter(this)">4<span class="ch-sub">Results</span></div>
          <div class="ch-btn selected" data-ch="5" onclick="toggleChapter(this)">5<span class="ch-sub">Conclusions</span></div>
        </div>
        <div class="ch-quick"{% if not is_admin %} style="display:none"{% endif %}>
          <button type="button" onclick="setChapters('all')">All</button>
          <button type="button" onclick="setChapters('1')">Ch 1 only</button>
          <button type="button" onclick="setChapters('1-3')">Ch 1–3</button>
          <button type="button" onclick="setChapters('3-5')">Ch 3–5</button>
          <button type="button" onclick="setChapters('none')">Clear</button>
        </div>
        <div class="ch-summary" id="ch-summary">Chapters: 1, 2, 3, 4, 5 (complete)</div>
        {% if not is_admin %}<div class="ch-note">Your account can generate Chapter 1 only.</div>{% endif %}
      </div>

      <div class="form-group">
        <label>Front Matter Sections</label>
        <div class="fm-checks">
          <div class="fm-check active" data-fm="abstract" onclick="toggleFm(this)">
            <span class="fm-check-icon">📋</span>
            <span class="fm-check-label">Abstract</span>
          </div>
          <div class="fm-check" data-fm="declaration" onclick="toggleFm(this)">
            <span class="fm-check-icon">📜</span>
            <span class="fm-check-label">Declaration</span>
          </div>
          <div class="fm-check" data-fm="dedication" onclick="toggleFm(this)">
            <span class="fm-check-icon">❤️</span>
            <span class="fm-check-label">Dedication</span>
          </div>
          <div class="fm-check" data-fm="acknowledgements" onclick="toggleFm(this)">
            <span class="fm-check-icon">🙏</span>
            <span class="fm-check-label">Acknowledgements</span>
          </div>
        </div>
      </div>

      <div class="form-group">
        <label style="display:flex;align-items:center;gap:20px;font-weight:normal">
          TOC <input type="checkbox" id="custom-toc-toggle" onchange="toggleCustomToc()" style="width:18px;height:18px;cursor:pointer"/>
          <span style="margin-left:10px">-</span>
          CI <input type="checkbox" id="ci-toggle-cb" onchange="toggleCi()" style="width:18px;height:18px;cursor:pointer;margin-left:10px"/>
          <span style="margin-left:10px">-</span>
          AT <input type="checkbox" id="thinking-toggle" onchange="toggleThinking()" style="width:18px;height:18px;cursor:pointer;margin-left:10px"/>
          <span style="margin-left:10px">-</span>
          NALT <input type="checkbox" id="nalt-compliance-toggle" onchange="toggleNALT()" style="width:18px;height:18px;cursor:pointer;margin-left:10px"/>
          <span style="margin-left:10px">-</span>
          FN <input type="checkbox" id="fn-toggle" style="width:18px;height:18px;cursor:pointer;margin-left:10px" title="Include professional Word footnotes (hyperlinked, page-bottom)"/>
        </label>
        <div id="custom-toc-wrap">
          <textarea id="custom-toc" placeholder="Enter your TOC, one item per line. Example:&#10;CHAPTER ONE: INTRODUCTION&#10;  1.1  Background of the Study&#10;  1.2  Statement of the Problem&#10;  1.3  Research Objectives&#10;&#10;CHAPTER TWO: LITERATURE REVIEW&#10;  2.1  Conceptual Framework&#10;  ..."></textarea>
        </div>
        <div id="ci-wrap">
          <textarea id="custom-instructions"
            placeholder="Enter any specific instructions the AI should follow when writing your document.&#10;&#10;Examples:&#10;• Use Nigeria as the primary case study&#10;• Cite specific scholars or theoretical frameworks&#10;• Focus on quantitative methods only&#10;• Follow a particular institution's formatting guidelines"></textarea>
        </div>
      </div>

      <hr class="divider"/>

      <div class="row-2">
        <div class="form-group" style="margin-bottom:0">
          <label>Phone Number</label>
          <input type="tel" id="phone" placeholder="+234 800 000 0000"/>
        </div>
        <div class="form-group" style="margin-bottom:0">
          <label>Email Address</label>
          <input type="email" id="email" placeholder="client@example.com"/>
        </div>
      </div>
    </div>

    <div class="card" style="padding-top:20px;padding-bottom:20px">
      <button class="btn" id="gen-btn" onclick="start()">
        ⚡ Generate Research Document
      </button>
      <p style="color:var(--muted);font-size:.76rem;margin-top:10px;text-align:center">
        ~2–4 minutes per document · Finished document emailed on completion
      </p>
    </div>
  </div>

  <!-- ── Progress ── -->
  <div class="card" id="progress-section">
    <h2>⏳ Generating Your Document</h2>
    <div class="pbar-wrap"><div class="pbar" id="pbar"></div></div>
    <div id="log"></div>
  </div>

  <!-- ── Download ── -->
  <div id="download-section">
    <div class="dl-box">
      <div class="icon">✅</div>
      <h2 style="color:#4CAF50;margin-bottom:6px">Document Ready!</h2>
      <p id="dl-filename"></p>
      <a id="dl-link" href="#" download>
        <button class="btn btn-success" style="max-width:320px;margin:0 auto">
          📥 Download Word Document
        </button>
      </a>
      <div class="email-note" id="email-note">
        📧 The document has also been sent to the configured email address(es).
      </div>
    </div>
    <div style="text-align:center;margin-top:14px">
      <button onclick="reset()" style="background:var(--card);border:1px solid var(--border);color:var(--muted);border-radius:7px;padding:9px 20px;cursor:pointer;font-size:.88rem">
        ⬅ Generate Another
      </button>
    </div>
  </div>

</main>

<script>
const IS_ADMIN={{ "true" if is_admin else "false" }};
let jobId=null, sse=null, selectedLevel='undergraduate';

function selectLevel(el){
  document.querySelectorAll('.level-card').forEach(c=>c.classList.remove('selected'));
  el.classList.add('selected');
  selectedLevel=el.dataset.level;
}

// ── Chapter toggle helpers ─────────────────────────────────
function getSelectedChapters(){
  return [...document.querySelectorAll('.ch-btn.selected')].map(b=>parseInt(b.dataset.ch)).sort((a,b)=>a-b);
}

function buildChaptersString(sel){
  // Compress [1,2,3,5] → "1-3,5"
  if(!sel.length) return '';
  const parts=[];let i=0;
  while(i<sel.length){
    let start=sel[i],end=sel[i];
    while(i+1<sel.length&&sel[i+1]===sel[i]+1){i++;end=sel[i];}
    parts.push(start===end?String(start):start+'-'+end);
    i++;
  }
  return parts.join(',');
}

function updateChSummary(){
  const sel=getSelectedChapters();
  const el=document.getElementById('ch-summary');
  if(!sel.length){el.textContent='No chapters selected';el.style.color='var(--error)';return;}
  // Build label
  const all=[1,2,3,4,5];
  let label='Ch ';
  if(JSON.stringify(sel)===JSON.stringify(all)){label='Chapters 1-5 (complete)';}
  else if(sel.length===1){label='Chapter '+sel[0]+' only';}
  else{
    // Detect contiguous range
    const isRange=sel.every((v,i)=>i===0||v===sel[i-1]+1);
    label='Chapters '+(isRange?sel[0]+'-'+sel[sel.length-1]:sel.join(', '));
  }
  el.textContent=label;
  el.style.color='var(--accent)';
}

function toggleChapter(el){
  if(!IS_ADMIN) return;
  el.classList.toggle('selected');
  updateChSummary();
}

function setChapters(preset){
  if(!IS_ADMIN) preset='1';
  const btns=document.querySelectorAll('.ch-btn');
  btns.forEach(b=>{
    const n=parseInt(b.dataset.ch);
    if(preset==='all') b.classList.add('selected');
    else if(preset==='none') b.classList.remove('selected');
    else if(preset==='1') b.classList.toggle('selected',n===1);
    else if(preset==='1-3') b.classList.toggle('selected',n<=3);
    else if(preset==='3-5') b.classList.toggle('selected',n>=3);
  });
  updateChSummary();
}

function toggleFm(el){
  el.classList.toggle('active');
}

function getFmSections(){
  return [...document.querySelectorAll('.fm-check.active')].map(e=>e.dataset.fm);
}

function toggleCustomToc(){
  const show=document.getElementById('custom-toc-toggle').checked;
  document.getElementById('custom-toc-wrap').style.display=show?'block':'none';
}

function toggleCi(){
  const show=document.getElementById('ci-toggle-cb').checked;
  document.getElementById('ci-wrap').style.display=show?'block':'none';
}

function toggleThinking(){
  // This function just handles UI state; the actual toggle is read in start()
}

function toggleNALT(){
  // This function just handles UI state; the actual toggle is read in start()
}

function setStep(n){
  for(let i=1;i<=3;i++){
    const s=document.getElementById('step'+i);
    s.className='step'+(i<n?' done':i===n?' active':'');
  }
}

function log(msg,cls=''){
  const el=document.getElementById('log');
  el.innerHTML+=(cls?`<span class="${cls}">`+esc(msg)+'</span>':esc(msg))+'\n';
  el.scrollTop=el.scrollHeight;
}

function esc(s){return s.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;')}

async function start(){
  const topic=document.getElementById('topic').value.trim();
  const phone=document.getElementById('phone').value.trim();
  const email=document.getElementById('email').value.trim();
  if(!topic){alert('Please enter a research topic.');return;}

  document.getElementById('gen-btn').disabled=true;
  document.getElementById('gen-btn').textContent='⏳ Starting...';
  document.getElementById('form-section').style.display='none';
  document.getElementById('progress-section').style.display='block';
  document.getElementById('log').innerHTML='';
  setStep(2);

  const chArr=getSelectedChapters();
  if(!chArr.length){alert('Please select at least one chapter.');document.getElementById('form-section').style.display='block';document.getElementById('progress-section').style.display='none';document.getElementById('gen-btn').disabled=false;document.getElementById('gen-btn').textContent='⚡ Generate Research Document';setStep(1);return;}
  // Build compact string "1-5", "3", "1,3-5" — same format as PHP portal
  const chaptersStr=buildChaptersString(chArr);
  const customTocOn=document.getElementById('custom-toc-toggle').checked;
  const customToc=customTocOn?document.getElementById('custom-toc').value.trim():'';
  const fmSections=getFmSections();
  const useThinking=document.getElementById('thinking-toggle').checked;
  const naltCompliance=document.getElementById('nalt-compliance-toggle').checked;
  const useFootnotes=document.getElementById('fn-toggle').checked;
  const payload={project_topic:topic,research_level:selectedLevel,chapters:chaptersStr,front_matter_sections:fmSections,use_thinking:useThinking,nalt_compliance:naltCompliance,use_footnotes:useFootnotes};
  if(customToc) payload.custom_toc=customToc;
  if(email) payload.email=email;
  if(phone) payload.phone=phone;
  const ciOn=document.getElementById('ci-toggle-cb').checked;
  const customInstructions=ciOn?document.getElementById('custom-instructions').value.trim():'';
  if(customInstructions) payload.custom_instructions=customInstructions;

  const res=await fetch('/generate',{
    method:'POST',
    headers:{'Content-Type':'application/json'},
    body:JSON.stringify(payload)
  });
  const data=await res.json();
  if(data.error){log('Error: '+data.error,'le');return;}
  jobId=data.job_id;

  sse=new EventSource('/stream/'+jobId);
  let sseConnected=false;
  let pollTimeout;

  // Try SSE first
  sse.addEventListener('open',()=>sseConnected=true);

  sse.addEventListener('log',e=>{
    const d=JSON.parse(e.data);
    const cls={success:'ls',error:'le',accent:'la',header:'lh'}[d.tag]||'';
    log(d.msg,cls);
  });
  sse.addEventListener('done',e=>{
    sse.close();
    clearTimeout(pollTimeout);
    const d=JSON.parse(e.data);
    showDownload(d.filename,d.job_id,d.emailed);
  });
  sse.addEventListener('error_event',e=>{
    sse.close();
    clearTimeout(pollTimeout);
    log('\n❌ '+JSON.parse(e.data).msg,'le');
    document.getElementById('gen-btn').disabled=false;
    document.getElementById('gen-btn').textContent='⚡ Generate Research Document';
  });

  // Fallback: if SSE fails after 3 seconds, poll status instead
  sse.onerror=()=>{
    if(!sseConnected){
      sse.close();
      log('Connecting via polling...','la');
      pollJobStatus(jobId);
    }
  };

  setTimeout(()=>{
    if(!sseConnected){
      sse.close();
      log('Using polling for real-time updates...','la');
      pollJobStatus(jobId);
    }
  },3000);
}

function pollJobStatus(jobId){
  async function checkStatus(){
    try{
      const res=await fetch('/api/job-status/'+jobId);
      const job=await res.json();
      if(job.logs){
        job.logs.forEach(l=>{
          const cls={success:'ls',error:'le',accent:'la',header:'lh'}[l.tag]||'';
          log(l.msg,cls);
        });
      }
      if(job.status==='done'){
        showDownload(job.filename,jobId,job.emailed);
      }else if(job.status==='error'){
        log('\n❌ '+job.error,'le');
        document.getElementById('gen-btn').disabled=false;
        document.getElementById('gen-btn').textContent='⚡ Generate Research Document';
      }else{
        setTimeout(checkStatus,2000);
      }
    }catch(e){
      log('Status check failed: '+e.message,'le');
      setTimeout(checkStatus,5000);
    }
  }
  checkStatus();
}

function showDownload(filename,jid,emailed){
  document.getElementById('progress-section').style.display='none';
  document.getElementById('download-section').style.display='block';
  document.getElementById('dl-filename').textContent=filename;
  document.getElementById('dl-link').href='/download/'+jid;
  if(!emailed) document.getElementById('email-note').style.display='none';
  setStep(3);
}

function reset(){
  document.getElementById('download-section').style.display='none';
  document.getElementById('form-section').style.display='block';
  document.getElementById('gen-btn').disabled=false;
  document.getElementById('gen-btn').textContent='⚡ Generate Research Document';
  document.getElementById('topic').value='';
  document.getElementById('phone').value='';
  document.getElementById('email').value='';
  document.getElementById('custom-toc').value='';
  document.getElementById('custom-toc-toggle').checked=false;
  document.getElementById('custom-toc-wrap').style.display='none';
  document.getElementById('custom-instructions').value='';
  document.getElementById('ci-toggle-cb').checked=false;
  document.getElementById('ci-wrap').style.display='none';
  selectedLevel='undergraduate';
  document.querySelectorAll('.level-card').forEach((c,i)=>c.classList.toggle('selected',i===0));
  // Declaration, Dedication, Acknowledgements default to unselected
  document.querySelectorAll('.fm-check').forEach(c=>{
    if(['declaration','dedication','acknowledgements'].includes(c.dataset.fm)){
      c.classList.remove('active');
    }else{
      c.classList.add('active');
    }
  });
  setChapters('all');
  setStep(1);
}
if(!IS_ADMIN){
  document.querySelectorAll('.ch-btn').forEach(b=>{if(b.dataset.ch!=='1')b.classList.add('locked');});
  setChapters('1');
}
</script>
</body>
</html>
"""


# ─────────────────────────────────────────────────────────
#  ROUTES
# ─────────────────────────────────────────────────────────

@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        password = request.form.get("password", "")
        conn = _get_db()
        row = conn.execute(
            "SELECT password_hash, is_admin FROM users WHERE username = ?", (username,)
        ).fetchone()
        conn.close()
        if row and check_password_hash(row["password_hash"], password):
            session.permanent = True
            session["user"] = username
            session["is_admin"] = bool(row["is_admin"])
            return redirect(request.args.get("next") or url_for("index"))
        error = "Invalid username or password."
    return render_template_string(LOGIN_HTML, error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/admin")
@admin_required
def admin():
    conn = _get_db()
    users = conn.execute("SELECT username, is_admin FROM users ORDER BY is_admin DESC, username").fetchall()
    docs  = conn.execute(
        "SELECT username, topic, chapters, generated_at, job_id FROM documents ORDER BY generated_at DESC"
    ).fetchall()
    conn.close()
    return render_template_string(
        ADMIN_HTML,
        current_user=session["user"],
        users=users,
        docs=docs,
        flash_ok=request.args.get("ok"),
        flash_err=request.args.get("err"),
    )


@app.route("/admin/users/add", methods=["POST"])
@admin_required
def admin_add_user():
    username = request.form.get("username", "").strip().lower()
    password = request.form.get("password", "").strip()
    role     = request.form.get("role", "user")
    if not username or not password:
        return redirect(url_for("admin", err="Username and password are required."))
    try:
        conn = _get_db()
        conn.execute(
            "INSERT INTO users (username, password_hash, is_admin) VALUES (?, ?, ?)",
            (username, generate_password_hash(password), 1 if role == "admin" else 0)
        )
        conn.commit()
        conn.close()
        return redirect(url_for("admin", ok=f"User '{username}' added."))
    except sqlite3.IntegrityError:
        return redirect(url_for("admin", err=f"Username '{username}' already exists."))


@app.route("/admin/users/remove/<username>", methods=["POST"])
@admin_required
def admin_remove_user(username):
    conn = _get_db()
    row = conn.execute("SELECT is_admin FROM users WHERE username = ?", (username,)).fetchone()
    if not row:
        conn.close()
        return redirect(url_for("admin", err=f"User '{username}' not found."))
    if row["is_admin"]:
        conn.close()
        return redirect(url_for("admin", err="Admin users cannot be removed."))
    conn.execute("DELETE FROM users WHERE username = ?", (username,))
    conn.commit()
    conn.close()
    return redirect(url_for("admin", ok=f"User '{username}' removed."))


@app.route("/")
@login_required
def index():
    return render_template_string(HTML, is_admin=bool(session.get("is_admin")))


@app.route("/generate", methods=["POST"])
@login_required
def generate():
    """
    POST /generate — JSON body fields  (all names match the web UI form)
    ─────────────────────────────────────────────────────────────────────
    Field             Type      Required  Description
    ─────────────────────────────────────────────────────────────────────
    project_topic     string    YES       The full research topic title
    research_level    string    YES       "undergraduate", "postgraduate", or "phd"
    chapters          string    no        Which chapters to write.
                                          Formats:  "3"        → chapter 3 only
                                                    "3-5"      → chapters 3,4,5
                                                    "1,3,5"    → chapters 1,3 and 5
                                                    "1,3-5"    → chapters 1,3,4,5
                                                    "1-5"/"all"→ all five chapters (default)
    custom_toc        string    no        Custom TOC text (one entry per line).
                                          Omit or leave blank to use the auto-generated TOC.
    email             string    no        Client email — document is sent here on completion.
    phone             string    no        Client phone number (stored for reference).
    use_thinking      bool      no        Enable AI extended thinking (default: false).
                                          When true, enables deeper analysis (slower).
    ─────────────────────────────────────────────────────────────────────
    Returns: { "job_id": "uuid", "chapters": [1,2,3,4,5] }

    Example curl:
      curl -X POST http://localhost:5000/generate \\
           -H "Content-Type: application/json" \\
           -d '{"project_topic":"Impact of AI on Healthcare","research_level":"undergraduate","chapters":"3-5","email":"client@example.com","use_thinking":false}'
    """
    data           = request.get_json(force=True, silent=True) or {}
    topic          = (data.get("project_topic") or data.get("topic") or "").strip()
    research_level = (data.get("research_level") or data.get("level") or "undergraduate").strip().lower()
    chapters_raw          = data.get("chapters")          # flexible — see parse_chapters()
    custom_toc            = (data.get("custom_toc") or "").strip() or None
    extra_email           = (data.get("email") or "").strip() or None
    front_matter_sections = data.get("front_matter_sections")  # list or None → defaults to all
    custom_instructions   = (data.get("custom_instructions") or "").strip() or None
    use_thinking          = data.get("use_thinking", False)
    nalt_compliance       = data.get("nalt_compliance", False)
    use_footnotes         = data.get("use_footnotes", False)

    if not topic:
        return jsonify({"error": "project_topic is required"}), 400
    if research_level not in research_agent.LEVEL_PROFILES:
        research_level = "undergraduate"

    chapters_list = research_agent.parse_chapters(chapters_raw)
    if not session.get("is_admin"):
        if chapters_raw in (None, "") or chapters_list == [1]:
            chapters_list = [1]
        else:
            return jsonify({"error": "Your account can generate Chapter 1 only."}), 403
        if custom_toc:
            custom_toc = research_agent.chapter_only_toc(custom_toc, 1)
            if not custom_toc:
                return jsonify({"error": "Your table of contents has no Chapter 1 entries. "
                                         "Add a CHAPTER ONE section or number the entries 1.1, 1.2 and so on."}), 400

    username = session.get("user", "unknown")
    job_id = str(uuid.uuid4())
    JOBS[job_id] = {
        "status":    "running",
        "log_queue": queue.Queue(),
        "file_path": None,
        "filename":  None,
        "emailed":   False,
        "error":     None,
    }
    try:
        _c = _get_db()
        _c.execute(
            "INSERT OR REPLACE INTO jobs (job_id, status, created_at) VALUES (?, 'running', ?)",
            (job_id, __import__("time").time())
        )
        _c.commit(); _c.close()
    except Exception:
        pass

    threading.Thread(
        target=_run_agent,
        args=(job_id, topic, research_level, chapters_list,
              extra_email, custom_toc, front_matter_sections,
              custom_instructions, use_thinking, nalt_compliance,
              use_footnotes, username),
        daemon=True
    ).start()

    return jsonify({"job_id": job_id, "chapters": chapters_list})


@app.route("/stream/<job_id>")
def stream(job_id):
    import json as _json, time as _time

    def generate_queue_events():
        """Real-time stream — used when this worker owns the job."""
        job = JOBS[job_id]
        while True:
            try:
                item = job["log_queue"].get(timeout=30)
            except queue.Empty:
                yield "event: ping\ndata: {}\n\n"
                continue
            if item["type"] == "log":
                yield f"event: log\ndata: {_json.dumps({'msg': item['msg'], 'tag': item['tag']})}\n\n"
            elif item["type"] == "done":
                yield f"event: done\ndata: {_json.dumps({'filename': item['filename'], 'job_id': job_id, 'emailed': item['emailed']})}\n\n"
                break
            elif item["type"] == "error":
                yield f"event: error_event\ndata: {_json.dumps({'msg': item['msg']})}\n\n"
                break

    def generate_db_polling_events():
        """DB-polling fallback — used when a different worker owns the job."""
        yield f"event: log\ndata: {_json.dumps({'msg': 'Generating your document...', 'tag': 'info'})}\n\n"
        while True:
            try:
                _pc = _get_db()
                row = _pc.execute(
                    "SELECT status, file_path, filename, error, emailed FROM jobs WHERE job_id=?",
                    (job_id,)
                ).fetchone()
                _pc.close()
            except Exception:
                row = None
            if row is None:
                yield f"event: error_event\ndata: {_json.dumps({'msg': 'Job not found'})}\n\n"
                break
            if row["status"] == "done":
                yield f"event: log\ndata: {_json.dumps({'msg': '✅ ALL DONE — document ready for download!', 'tag': 'success'})}\n\n"
                yield f"event: done\ndata: {_json.dumps({'filename': row['filename'], 'job_id': job_id, 'emailed': bool(row['emailed'])})}\n\n"
                break
            elif row["status"] == "error":
                yield f"event: error_event\ndata: {_json.dumps({'msg': row['error'] or 'Unknown error'})}\n\n"
                break
            else:
                yield "event: ping\ndata: {}\n\n"
                _time.sleep(3)

    if job_id in JOBS:
        gen = generate_queue_events()
    else:
        _chk = _get_db()
        _exists = _chk.execute("SELECT 1 FROM jobs WHERE job_id=?", (job_id,)).fetchone()
        _chk.close()
        if not _exists:
            abort(404)
        gen = generate_db_polling_events()

    return Response(gen, mimetype="text/event-stream",
                    headers={
                        "Cache-Control": "no-cache, no-store, must-revalidate",
                        "Pragma": "no-cache",
                        "Expires": "0",
                        "X-Accel-Buffering": "no",
                        "Connection": "keep-alive",
                        "Access-Control-Allow-Origin": "*",
                        "Access-Control-Allow-Methods": "GET, OPTIONS",
                        "Access-Control-Allow-Headers": "Content-Type"
                    })


@app.route("/api/job-status/<job_id>")
def job_status(job_id):
    """Polling endpoint for job status (fallback if SSE fails)."""
    try:
        import json

        if job_id in JOBS:
            job = JOBS[job_id]
            logs = []
            try:
                while not job["log_queue"].empty():
                    try:
                        item = job["log_queue"].get_nowait()
                        if item["type"] == "log":
                            logs.append({"msg": item["msg"], "tag": item["tag"]})
                        elif item["type"] == "done":
                            return jsonify({"status": "done", "filename": item["filename"],
                                            "emailed": item["emailed"], "logs": logs})
                        elif item["type"] == "error":
                            return jsonify({"status": "error", "error": item["msg"], "logs": logs})
                    except:
                        break
            except:
                pass
            return jsonify({"status": "generating", "logs": logs})

        # Job not in this worker's memory — check persistent DB
        try:
            _sc = _get_db()
            row = _sc.execute(
                "SELECT status, filename, error, emailed FROM jobs WHERE job_id=?",
                (job_id,)
            ).fetchone()
            _sc.close()
        except Exception:
            row = None

        if row is None:
            return jsonify({"status": "error", "error": "Job not found"}), 404

        if row["status"] == "done":
            return jsonify({"status": "done", "filename": row["filename"],
                            "emailed": bool(row["emailed"]), "logs": []})
        elif row["status"] == "error":
            return jsonify({"status": "error", "error": row["error"] or "Unknown error", "logs": []})
        else:
            return jsonify({"status": "generating", "logs": []})
    except Exception as e:
        return jsonify({"status": "error", "error": str(e)}), 500


@app.route("/debug/jobs")
@login_required
def debug_jobs():
    """Debug endpoint: show all jobs in memory"""
    jobs_info = {}
    for jid, job in JOBS.items():
        jobs_info[jid] = {
            "status": job.get("status"),
            "filename": job.get("filename"),
            "file_path": job.get("file_path"),
            "exists": os.path.exists(job.get("file_path", "")) if job.get("file_path") else False
        }
    return jsonify(jobs_info)


@app.route("/download/<job_id>")
def download(job_id):
    DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

    def _file_response(path, filename):
        with open(path, "rb") as f:
            data = f.read()
        resp = Response(data, mimetype=DOCX_MIME)
        resp.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
        resp.headers["Content-Length"] = str(len(data))
        return resp

    # First try in-memory JOBS
    if job_id in JOBS and JOBS[job_id].get("file_path"):
        path = JOBS[job_id]["file_path"]
        filename = JOBS[job_id]["filename"]
        if os.path.exists(path):
            return _file_response(path, filename)

    # Fallback: search filesystem for file matching job_id
    try:
        for file in os.listdir(OUTPUT_DIR):
            if file.startswith(job_id) and file.endswith(".docx"):
                path = os.path.join(OUTPUT_DIR, file)
                if os.path.exists(path):
                    fname = file.split("_", 1)[1] if "_" in file else file
                    return _file_response(path, fname)
    except:
        pass

    abort(404)


# ─────────────────────────────────────────────────────────
#  BACKGROUND AGENT RUNNER
# ─────────────────────────────────────────────────────────

def _run_agent(job_id: str, topic: str, research_level: str,
               chapters_list: list = None,
               extra_email: str = None,
               custom_toc: str = None,
               front_matter_sections: list = None,
               custom_instructions: str = None,
               use_thinking: bool = False,
               nalt_compliance: bool = False,
               use_footnotes: bool = False,
               username: str = "unknown"):
    job = JOBS[job_id]
    q   = job["log_queue"]

    chapters_list = chapters_list or list(range(1, 6))

    def log(msg, tag="info"):
        q.put({"type": "log", "msg": msg, "tag": tag})

    try:
        os.environ["ANTHROPIC_API_KEY"] = config.ANTHROPIC_API_KEY
        client = research_agent.anthropic.Anthropic(
            api_key=config.ANTHROPIC_API_KEY
        )
        level_label  = research_agent.LEVEL_PROFILES[research_level]["label"]
        ch_label     = research_agent.fmt_chapters_label(chapters_list)
        toc_src      = "custom" if custom_toc else "auto-generated"

        # Resolve which optional front matter sections to include
        _fm_all = ["abstract", "declaration", "dedication", "acknowledgements"]
        if front_matter_sections is None:
            fm_include = ["abstract"]  # Default: only abstract
        else:
            fm_include = [s.lower().strip() for s in front_matter_sections
                          if s.lower().strip() in _fm_all]
        fm_label = ", ".join(s.title() for s in fm_include) if fm_include else "None"

        log("=" * 52, "header")
        log(f"  TOPIC    : {topic}", "header")
        log(f"  LEVEL    : {level_label}", "header")
        log(f"  CHAPTERS : {ch_label}", "header")
        log(f"  FRONT    : {fm_label}", "header")
        log(f"  TOC      : {toc_src}", "header")
        log(f"  MODEL    : {config.MODEL}", "header")
        log(f"  THINKING : {'ON (deeper analysis)' if use_thinking else 'OFF'}", "header")
        log(f"  NALT     : {'ON (Nigerian legal standards)' if nalt_compliance else 'OFF'}", "header")
        log(f"  FOOTNOTES: {'ON (professional Word footnotes)' if use_footnotes else 'OFF'}", "header")
        if custom_instructions:
            ci_preview = custom_instructions[:60] + ("…" if len(custom_instructions) > 60 else "")
            log(f"  CUSTOM   : {ci_preview}", "header")
        log("=" * 52, "header")
        log("")

        # THINKING ENFORCEMENT: Validate that model supports thinking if requested
        if use_thinking:
            THINKING_MODELS = ("claude-opus-5-5", "claude-sonnet-5-5")
            if config.MODEL not in THINKING_MODELS:
                error_msg = (
                    f"Extended thinking is enabled, but model '{config.MODEL}' does not support it. "
                    f"Supported models: {', '.join(THINKING_MODELS)}. "
                    f"Please switch to a supporting model or disable the thinking toggle."
                )
                log(error_msg, "error")
                q.put({"type": "error", "msg": f"❌ Error: {error_msg}"})
                return
            log(f"✓ Extended thinking validated for {config.MODEL}", "success")
            log("")

        # Front matter
        fm_parts = fm_label
        log(f"► Front matter ({fm_label})...", "accent")
        front = research_agent.generate_front_matter(
            client, topic, research_level, model=config.MODEL,
            front_matter_sections=fm_include,   # pass [] when all deselected, not None (None = include all)
            custom_instructions=custom_instructions,
            use_thinking=use_thinking,
            nalt_compliance=nalt_compliance
        )
        log(f"  ✓ Front matter — {len(front):,} chars", "success")
        log("")

        # Generate requested chapters
        chapters = {}
        for num in chapters_list:
            name = research_agent.CHAPTER_SUBTITLES[num]
            log(f"► Chapter {num}: {name}...", "accent")
            if custom_toc:
                found = research_agent._parse_chapter_sections(
                    custom_toc, num, sole_chapter=len(chapters_list) == 1)
                if found:
                    log(f"  Using your TOC: {len(found)} sections", "info")
                else:
                    log(f"  ⚠ No TOC entries found for Chapter {num}; using default sections", "error")
            chapters[num] = research_agent.generate_chapter(
                client, topic, num, research_level, model=config.MODEL,
                custom_instructions=custom_instructions,
                use_thinking=use_thinking,
                nalt_compliance=nalt_compliance,
                custom_toc=custom_toc,
                use_footnotes=use_footnotes,
                sole_chapter=len(chapters_list) == 1
            )
            log(f"  ✓ Chapter {num} complete — {len(chapters[num]):,} chars", "success")
            log("")

        # ── Extract ## REFERENCES from chapter 5 (Issue 3) ──────────────
        # Only slice the references block — stop at ## APPENDICES so the
        # appendix content stays in chapters[5] and goes through
        # parse_chapter_content (which adds page breaks, renders tables, etc.)
        references_text = ""
        if 5 in chapters:
            ref_match = re.search(r'\n## REFERENCES', chapters[5], re.IGNORECASE)
            if ref_match:
                tail = chapters[5][ref_match.start():]
                # Look for ## APPENDICES / ## APPENDIX inside that tail
                app_match = re.search(r'\n## APPENDIC', tail, re.IGNORECASE)
                if app_match:
                    # References = from ## REFERENCES up to (not including) ## APPENDICES
                    references_text = tail[:app_match.start()]
                    # Leave ## APPENDICES onwards inside chapters[5] for parse_chapter_content
                    chapters[5] = chapters[5][:ref_match.start()] + tail[app_match.start():]
                else:
                    # No appendices block found — take everything after ## REFERENCES
                    references_text = tail
                    chapters[5]     = chapters[5][:ref_match.start()]

        # Build document
        log("► Assembling Word document...", "accent")
        safe     = re.sub(r"[^\w\s-]", "", topic).strip().replace(" ", "_")[:50]
        filename = f"{safe}.docx"
        out_path = os.path.join(OUTPUT_DIR, f"{job_id}_{filename}")
        log(f"  Saving to: {out_path}", "info")

        doc = research_agent.Document()
        research_agent.set_document_defaults(doc)
        research_agent.build_title_page(doc, topic, research_level)
        research_agent.build_front_matter_page(doc, front)
        research_agent.build_toc_page(doc, research_level,
                                      chapters_list=chapters_list,
                                      custom_toc=custom_toc,
                                      front_matter_sections=fm_include,
                                      nalt_compliance=nalt_compliance)
        log("► Generating topic-specific abbreviations...", "accent")
        abbreviations = research_agent.generate_abbreviations(
            client, topic, chapters, model=config.MODEL)
        log(f"  ✓ {len(abbreviations)} abbreviations", "success")
        research_agent.build_abbreviations_page(doc, abbreviations)

        # One FootnoteManager per document — shared across all chapters
        fn_mgr = research_agent.FootnoteManager(doc)

        # Extract custom chapter titles from custom TOC if provided
        custom_chapter_titles = {}
        if custom_toc and custom_toc.strip():
            custom_chapter_titles = research_agent.extract_chapter_titles_from_custom_toc(custom_toc)

        # Add chapters to document
        for num in chapters_list:
            custom_subtitle = custom_chapter_titles.get(num)
            research_agent.build_chapter_page(doc, num, chapters[num], fn_mgr=fn_mgr, custom_subtitle=custom_subtitle)

        # Dedicated references page (always after chapters, never inside them)
        if references_text.strip():
            research_agent.build_references_page(doc, references_text)

        # Build List of Figures and Tables (after all chapters so we can count them)
        research_agent.build_list_of_figures_page(doc)
        research_agent.build_list_of_tables_page(doc)

        doc.save(out_path)

        # Inject footnotes.xml into the zip AFTER saving (zip-injection approach
        # avoids python-docx internal API issues with XmlPart._element)
        fn_mgr.inject(out_path)

        job["file_path"] = out_path
        job["filename"]  = filename
        job["status"]    = "done"
        try:
            _dc = _get_db()
            _dc.execute(
                "UPDATE jobs SET status='done', file_path=?, filename=? WHERE job_id=?",
                (out_path, filename, job_id)
            )
            _dc.commit(); _dc.close()
        except Exception:
            pass

        log(f"  ✓ Document saved: {filename}", "success")
        log("")

        # Log to persistent DB
        try:
            _conn = _get_db()
            _conn.execute(
                "INSERT INTO documents (username, topic, chapters, generated_at, job_id, filename) VALUES (?, ?, ?, ?, ?, ?)",
                (
                    username,
                    topic,
                    _fmt_chapters(chapters_list),
                    datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
                    job_id,
                    filename,
                )
            )
            _conn.commit()
            _conn.close()
        except Exception:
            pass

        # Send email (to config recipients + optional per-job client email)
        log("► Sending email...", "accent")
        send_email(
            file_path=out_path,
            filename=filename,
            topic=topic,
            research_level=research_level,
            log_fn=lambda m: log(m, "info"),
            extra_recipients=[extra_email] if extra_email else None,
        )
        job["emailed"] = True
        log("")
        log("=" * 52, "header")
        log("  ✅  ALL DONE — document ready for download!", "success")
        log("=" * 52, "header")

        q.put({"type": "done", "filename": filename, "emailed": job["emailed"]})

    except Exception as exc:
        import traceback
        job["status"] = "error"
        job["error"]  = str(exc)
        log(f"\n❌ Error: {exc}", "error")
        log(traceback.format_exc(), "error")
        q.put({"type": "error", "msg": str(exc)})
        try:
            _ec = _get_db()
            _ec.execute(
                "UPDATE jobs SET status='error', error=? WHERE job_id=?",
                (str(exc), job_id)
            )
            _ec.commit(); _ec.close()
        except Exception:
            pass


# ─────────────────────────────────────────────────────────
#  LAUNCH
# ─────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    print("=" * 56)
    print("  Academic Research Agent — Web Interface")
    print(f"  http://localhost:{port}")
    print("=" * 56)
    app.run(debug=False, host="0.0.0.0", port=port, threaded=True)
