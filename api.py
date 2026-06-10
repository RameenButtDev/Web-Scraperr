"""
ScraperPro  —  Flask REST API  v2.1  (FIXED)
=============================================
Fix: subprocess call now matches business_scraper.py's actual CLI arguments.
Fix: Added --loglevel support to business_scraper.py argument parser.
Fix: Better subprocess error reporting & job status tracking.

Routes (public)
---------------
GET  /                          → landing page (index.html)
GET  /login                     → login.html
GET  /signup                    → signup.html
GET  /dashboard                 → dashboard/home.html  (auth required)
GET  /payment                   → payment.html

Auth API
--------
POST /api/auth/signup           → create account
POST /api/auth/login            → returns session token
POST /api/auth/logout           → invalidate token
GET  /api/auth/me               → current user info + quota

Quota / package API
-------------------
GET  /api/packages              → list packages
POST /api/payment/upgrade       → placeholder payment → upgrade plan

Scrape API
----------
POST /api/scrape                → start scrape job (quota enforced)
GET  /api/scrape/<job_id>       → poll job status
GET  /api/records               → paginated scraped records (auth)
GET  /api/stats                 → stats (auth)
GET  /api/export/csv            → export CSV (auth)
GET  /api/export/json           → export JSON (auth)

Guest API (no login, IP-limited to 5 businesses total)
-------------------------------------------------------
POST /api/guest/scrape          → guest scrape (IP quota: 5 businesses)
GET  /api/guest/quota           → how many businesses this IP has used
"""

import csv
import hashlib
import io
import json
import os
import secrets
import subprocess
import sys
import threading
import time
import uuid
from datetime import datetime, timedelta
from pathlib import Path
import sqlite3

from flask import (
    Flask, Response, g, jsonify, request,
    send_from_directory, abort
)
from flask_cors import CORS

# ── App setup ──────────────────────────────────────────────────────────────────
BASE_DIR   = Path(__file__).parent
OUTPUT_DIR = BASE_DIR / "output"
DASH_DIR   = BASE_DIR / "dashboard"
DB_PATH    = BASE_DIR / "scraper.db"
OUTPUT_DIR.mkdir(exist_ok=True)

app = Flask(__name__, static_folder=str(DASH_DIR), static_url_path="")
app.secret_key = secrets.token_hex(32)
CORS(app, supports_credentials=True)

# ── In-memory job store ────────────────────────────────────────────────────────
_jobs: dict = {}

# ── Packages config ────────────────────────────────────────────────────────────
PACKAGES = {
    "free":     {"name": "Free",     "limit": 25,   "price": 0},
    "standard": {"name": "Standard", "limit": 500,  "price": 3},
    "premium":  {"name": "Premium",  "limit": 1000, "price": 5},
}
GUEST_LIMIT = 5  # businesses per IP


# ═══════════════════════════════════════════════════════════════════════════════
# DATABASE
# ═══════════════════════════════════════════════════════════════════════════════
def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(str(DB_PATH), detect_types=sqlite3.PARSE_DECLTYPES)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA journal_mode=WAL")
    return g.db


@app.teardown_appcontext
def close_db(exc=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(str(DB_PATH))
    db.row_factory = sqlite3.Row
    db.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            email         TEXT    UNIQUE NOT NULL,
            name          TEXT    NOT NULL,
            password_hash TEXT    NOT NULL,
            package       TEXT    NOT NULL DEFAULT 'free',
            used          INTEGER NOT NULL DEFAULT 0,
            created_at    TEXT    NOT NULL,
            reset_at      TEXT    NOT NULL
        );

        CREATE TABLE IF NOT EXISTS sessions (
            token      TEXT    PRIMARY KEY,
            user_id    INTEGER NOT NULL,
            expires_at TEXT    NOT NULL,
            FOREIGN KEY (user_id) REFERENCES users(id)
        );

        CREATE TABLE IF NOT EXISTS guest_usage (
            ip         TEXT PRIMARY KEY,
            used       INTEGER NOT NULL DEFAULT 0,
            updated_at TEXT    NOT NULL
        );

        CREATE TABLE IF NOT EXISTS scrape_jobs (
            job_id        TEXT    PRIMARY KEY,
            user_id       INTEGER,
            ip            TEXT,
            url           TEXT,
            results_count INTEGER DEFAULT 0,
            status        TEXT,
            created_at    TEXT
        );
    """)
    db.commit()
    db.close()

# Ensure the SQLite schema exists when the app starts under Gunicorn / Docker.
with app.app_context():
    init_db()


# ═══════════════════════════════════════════════════════════════════════════════
# AUTH HELPERS
# ═══════════════════════════════════════════════════════════════════════════════
def _hash_password(pw: str) -> str:
    return hashlib.sha256(pw.encode()).hexdigest()


def _get_token() -> str | None:
    auth = request.headers.get("Authorization", "")
    if auth.startswith("Bearer "):
        return auth[7:]
    return request.cookies.get("sp_token")


def _get_current_user():
    token = _get_token()
    if not token:
        return None
    db  = get_db()
    now = datetime.utcnow().isoformat()
    row = db.execute(
        """SELECT u.* FROM sessions s
           JOIN users u ON u.id = s.user_id
           WHERE s.token = ? AND s.expires_at > ?""",
        (token, now)
    ).fetchone()
    return dict(row) if row else None


def _require_auth():
    user = _get_current_user()
    if not user:
        abort(401, description="Authentication required")
    return user


def _get_client_ip() -> str:
    return (
        request.headers.get("X-Forwarded-For", "").split(",")[0].strip()
        or request.remote_addr
        or "unknown"
    )


# ═══════════════════════════════════════════════════════════════════════════════
# SCRAPE HELPERS
# ═══════════════════════════════════════════════════════════════════════════════
def _load_output_files() -> list:
    files   = sorted(OUTPUT_DIR.glob("scraped_*.json"), reverse=True)
    # Also support old filename pattern
    files  += sorted(OUTPUT_DIR.glob("businesses_*.json"), reverse=True)
    records = []
    seen    = set()
    for f in files:
        if f in seen:
            continue
        seen.add(f)
        try:
            data = json.loads(f.read_text(encoding="utf-8"))
            if isinstance(data, list):
                records.extend(data)
        except Exception:
            pass
    return records


def _compute_stats(records: list) -> dict:
    n = len(records)
    if n == 0:
        return {
            "total": 0, "with_phone": 0, "with_email": 0, "with_website": 0,
            "phone_pct": 0, "email_pct": 0, "website_pct": 0,
            "unique_cities": 0, "unique_categories": 0,
            "complete": 0, "partial": 0, "empty": 0,
        }
    with_phone   = sum(1 for r in records if r.get("phone") or r.get("Phone 1"))
    with_email   = sum(1 for r in records if r.get("email") or r.get("Email 1"))
    with_website = sum(1 for r in records if r.get("website") or r.get("Website"))
    cities = {r.get("city") or r.get("City") for r in records}
    cats   = {r.get("category") or r.get("Category") for r in records}
    cities.discard(None); cities.discard("")
    cats.discard(None);   cats.discard("")

    def _status(r):
        phone   = r.get("phone")   or r.get("Phone 1", "")
        email   = r.get("email")   or r.get("Email 1", "")
        address = r.get("address") or r.get("Address", "")
        website = r.get("website") or r.get("Website", "")
        c = sum(bool(v) for v in [phone, email, address, website])
        return "complete" if c >= 3 else "partial" if c >= 1 else "empty"

    statuses = [_status(r) for r in records]
    return {
        "total":              n,
        "with_phone":         with_phone,
        "with_email":         with_email,
        "with_website":       with_website,
        "phone_pct":          round(with_phone   / n * 100),
        "email_pct":          round(with_email   / n * 100),
        "website_pct":        round(with_website / n * 100),
        "unique_cities":      len(cities),
        "unique_categories":  len(cats),
        "complete":           statuses.count("complete"),
        "partial":            statuses.count("partial"),
        "empty":              statuses.count("empty"),
    }


# ══════════════════════════════════════════════════════════════════════════════
# ✅ FIX 1: _run_scrape_subprocess — correct CLI args for generic_scraper.py
#    Old code passed --loglevel which didn't exist → subprocess crashed silently
#    New code uses exact args that generic_scraper.py / business_scraper.py accepts
# ══════════════════════════════════════════════════════════════════════════════
def _find_scraper() -> str:
    """Find whichever scraper file exists in the project directory."""
    candidates = [
        BASE_DIR / "generic_scraper.py",
        BASE_DIR / "business_scraper.py",
    ]
    for c in candidates:
        if c.exists():
            return str(c)
    raise FileNotFoundError(
        "Neither generic_scraper.py nor business_scraper.py found in project directory. "
        "Place one of them next to api.py."
    )


def _run_scrape_subprocess(
    job_id:      str,
    url:         str,
    profile:     str,
    js:          str,
    pages:       int,
    delay:       float,
    fmt:         str,
    max_results: int | None = None,
):
    """
    Run the scraper CLI in a subprocess.
    Populates _jobs[job_id] with status, log, results, count.
    """
    try:
        scraper_path = _find_scraper()
    except FileNotFoundError as exc:
        _jobs[job_id]["log"].append(f"ERROR: {exc}")
        _jobs[job_id]["status"] = "error"
        return

    # ── Build CLI command ─────────────────────────────────────────────────────
    # Matches the exact flags in business_scraper.py v4.0 and generic_scraper.py
    cmd = [
        sys.executable, scraper_path,
        "--url",      url,
        "--pages",    str(pages),
        "--js",       js,
        "--delay",    str(delay),
        "--format",   fmt,
        "--output",   str(OUTPUT_DIR),
        "--loglevel", "INFO",
        "--profile",  profile,
    ]

    # --cloud flag only supported by generic_scraper.py
    scraper_name = Path(scraper_path).name
    if scraper_name == "generic_scraper.py" and os.environ.get("SCRAPER_CLOUD"):
        cmd.append("--cloud")

    _jobs[job_id]["log"].append(f"CMD: {' '.join(cmd)}")

    try:
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            cwd=str(BASE_DIR),
        )
        for line in proc.stdout:
            stripped = line.rstrip()
            _jobs[job_id]["log"].append(stripped)

        proc.wait(timeout=300)  # 5-minute max per job

        if proc.returncode == 0:
            _jobs[job_id]["status"] = "done"
        else:
            _jobs[job_id]["status"] = "error"
            _jobs[job_id]["log"].append(
                f"Scraper exited with code {proc.returncode}"
            )

    except subprocess.TimeoutExpired:
        proc.kill()
        _jobs[job_id]["log"].append("ERROR: Scraper timed out after 5 minutes")
        _jobs[job_id]["status"] = "error"
    except Exception as exc:
        _jobs[job_id]["log"].append(f"ERROR launching scraper: {exc}")
        _jobs[job_id]["status"] = "error"

    # ── Load results from newest output file ──────────────────────────────────
    # business_scraper.py  → businesses_YYYYMMDD_HHMMSS.json
    # generic_scraper.py   → scraped_YYYYMMDD_HHMMSS.json
    try:
        all_json = list(OUTPUT_DIR.glob("businesses_*.json")) +                    list(OUTPUT_DIR.glob("scraped_*.json"))
        candidates = sorted(all_json, key=os.path.getmtime, reverse=True)
        if not candidates:
            raise FileNotFoundError("No output JSON files found in " + str(OUTPUT_DIR))

        results = json.loads(candidates[0].read_text(encoding="utf-8"))
        if not isinstance(results, list):
            results = []

        # Normalise keys: generic_scraper uses "Email 1", old scraper uses "email"
        results = [_normalise_record(r) for r in results]

        if max_results:
            results = results[:max_results]

        _jobs[job_id]["results"] = results
        _jobs[job_id]["count"]   = len(results)

    except Exception as exc:
        _jobs[job_id]["log"].append(f"WARN: Could not load results: {exc}")
        _jobs[job_id]["results"] = []
        _jobs[job_id]["count"]   = 0


def _normalise_record(r: dict) -> dict:
    """
    Normalise field names so dashboard works regardless of which
    scraper produced the JSON.
    generic_scraper.py  → "Name", "Email 1", "Phone 1", "ZIP Code"
    business_scraper.py → "name", "email",   "phone",   "zip_code"
    """
    def _first(*keys):
        for k in keys:
            v = r.get(k)
            if v:
                return str(v)
        return ""

    return {
        "name":         _first("Name",    "name",    "business_name"),
        "email":        _first("Email 1", "email"),
        "email2":       _first("Email 2", "email2"),
        "phone":        _first("Phone 1", "phone"),
        "phone2":       _first("Phone 2", "phone2"),
        "address":      _first("Address", "address"),
        "zip_code":     _first("ZIP Code","zip_code"),
        "city":         _first("City",    "city"),
        "state":        _first("State",   "state"),
        "country":      _first("Country", "country"),
        "website":      _first("Website", "website"),
        "category":     _first("Category","category"),
        "rating":       _first("Rating",  "rating"),
        "facebook":     _first("Facebook","social_facebook"),
        "instagram":    _first("Instagram","social_instagram"),
        "linkedin":     _first("LinkedIn","social_linkedin"),
        "source_url":   _first("Source URL","source_url"),
        "scraped_at":   _first("Scraped At","scraped_at"),
        "fill_score":   _first("Fill Score","fill_score"),
    }


# ═══════════════════════════════════════════════════════════════════════════════
# FRONTEND ROUTES
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/")
def index():
    return send_from_directory(str(DASH_DIR), "index.html")

@app.route("/login")
def login_page():
    return send_from_directory(str(DASH_DIR), "login.html")

@app.route("/signup")
def signup_page():
    return send_from_directory(str(DASH_DIR), "signup.html")

@app.route("/dashboard")
def dashboard_page():
    return send_from_directory(str(DASH_DIR), "home.html")

@app.route("/payment")
def payment_page():
    return send_from_directory(str(DASH_DIR), "payment.html")


# ═══════════════════════════════════════════════════════════════════════════════
# AUTH API
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/auth/signup", methods=["POST"])
def api_signup():
    body  = request.get_json(force=True) or {}
    name  = (body.get("name") or "").strip()
    email = (body.get("email") or "").strip().lower()
    pw    = body.get("password") or ""

    if not name or not email or not pw:
        return jsonify({"error": "name, email and password are required"}), 400
    if len(pw) < 6:
        return jsonify({"error": "Password must be at least 6 characters"}), 400
    if "@" not in email:
        return jsonify({"error": "Invalid email address"}), 400

    db  = get_db()
    now = datetime.utcnow().isoformat()

    existing = db.execute("SELECT id FROM users WHERE email = ?", (email,)).fetchone()
    if existing:
        return jsonify({"error": "An account with that email already exists"}), 409

    db.execute(
        "INSERT INTO users (email, name, password_hash, package, used, created_at, reset_at)"
        " VALUES (?,?,?,?,?,?,?)",
        (email, name, _hash_password(pw), "free", 0, now, now),
    )
    db.commit()

    user  = db.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
    token = secrets.token_hex(32)
    exp   = (datetime.utcnow() + timedelta(days=30)).isoformat()
    db.execute(
        "INSERT INTO sessions (token, user_id, expires_at) VALUES (?,?,?)",
        (token, user["id"], exp),
    )
    db.commit()

    resp = jsonify({
        "ok": True, "token": token,
        "user": {
            "id": user["id"], "name": user["name"], "email": user["email"],
            "package": user["package"], "used": user["used"],
            "limit": PACKAGES[user["package"]]["limit"],
        },
    })
    resp.set_cookie("sp_token", token, max_age=30*24*3600, httponly=True, samesite="Lax")
    return resp, 201


@app.route("/api/auth/login", methods=["POST"])
def api_login():
    body  = request.get_json(force=True) or {}
    email = (body.get("email") or "").strip().lower()
    pw    = body.get("password") or ""

    if not email or not pw:
        return jsonify({"error": "email and password are required"}), 400

    db   = get_db()
    user = db.execute(
        "SELECT * FROM users WHERE email = ? AND password_hash = ?",
        (email, _hash_password(pw)),
    ).fetchone()

    if not user:
        return jsonify({"error": "Invalid email or password"}), 401

    token = secrets.token_hex(32)
    exp   = (datetime.utcnow() + timedelta(days=30)).isoformat()
    db.execute(
        "INSERT INTO sessions (token, user_id, expires_at) VALUES (?,?,?)",
        (token, user["id"], exp),
    )
    db.commit()

    resp = jsonify({
        "ok": True, "token": token,
        "user": {
            "id": user["id"], "name": user["name"], "email": user["email"],
            "package": user["package"], "used": user["used"],
            "limit": PACKAGES[user["package"]]["limit"],
        },
    })
    resp.set_cookie("sp_token", token, max_age=30*24*3600, httponly=True, samesite="Lax")
    return resp


@app.route("/api/auth/logout", methods=["POST"])
def api_logout():
    token = _get_token()
    if token:
        db = get_db()
        db.execute("DELETE FROM sessions WHERE token = ?", (token,))
        db.commit()
    resp = jsonify({"ok": True})
    resp.delete_cookie("sp_token")
    return resp


@app.route("/api/auth/me")
def api_me():
    user = _get_current_user()
    if not user:
        return jsonify({"authenticated": False}), 200
    pkg = PACKAGES.get(user["package"], PACKAGES["free"])
    return jsonify({
        "authenticated": True,
        "user": {
            "id":            user["id"],
            "name":          user["name"],
            "email":         user["email"],
            "package":       user["package"],
            "used":          user["used"],
            "limit":         pkg["limit"],
            "remaining":     max(0, pkg["limit"] - user["used"]),
            "package_name":  pkg["name"],
            "package_price": pkg["price"],
        },
    })


# ═══════════════════════════════════════════════════════════════════════════════
# PACKAGES
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/packages")
def api_packages():
    return jsonify(PACKAGES)


# ═══════════════════════════════════════════════════════════════════════════════
# PAYMENT  (placeholder)
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/payment/upgrade", methods=["POST"])
def api_payment():
    user = _require_auth()
    body = request.get_json(force=True) or {}
    plan = body.get("plan", "").lower()

    if plan not in PACKAGES:
        return jsonify({"error": "Invalid plan"}), 400
    if plan == "free":
        return jsonify({"error": "Cannot downgrade to free via payment"}), 400

    card_number = (body.get("card_number") or "").replace(" ", "")
    expiry      = body.get("expiry") or ""
    cvv         = body.get("cvv") or ""
    card_name   = (body.get("card_name") or "").strip()

    if not card_number or not expiry or not cvv or not card_name:
        return jsonify({"error": "All card fields are required"}), 400
    if len(card_number) < 13 or not card_number.isdigit():
        return jsonify({"error": "Invalid card number"}), 400
    if len(cvv) < 3:
        return jsonify({"error": "Invalid CVV"}), 400

    db  = get_db()
    now = datetime.utcnow().isoformat()
    db.execute(
        "UPDATE users SET package = ?, used = 0, reset_at = ? WHERE id = ?",
        (plan, now, user["id"]),
    )
    db.commit()

    pkg = PACKAGES[plan]
    return jsonify({
        "ok":      True,
        "message": f"Successfully upgraded to {pkg['name']} plan!",
        "plan":    plan,
        "limit":   pkg["limit"],
    })


# ═══════════════════════════════════════════════════════════════════════════════
# ✅ GUEST SCRAPE  — POST /api/guest/scrape  (FIXED)
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/guest/quota")
def api_guest_quota():
    ip  = _get_client_ip()
    db  = get_db()
    row = db.execute("SELECT used FROM guest_usage WHERE ip = ?", (ip,)).fetchone()
    used = row["used"] if row else 0
    return jsonify({
        "used":      used,
        "limit":     GUEST_LIMIT,
        "remaining": max(0, GUEST_LIMIT - used),
    })


@app.route("/api/guest/scrape", methods=["POST"])
def api_guest_scrape():
    ip  = _get_client_ip()
    db  = get_db()
    now = datetime.utcnow().isoformat()

    row  = db.execute("SELECT used FROM guest_usage WHERE ip = ?", (ip,)).fetchone()
    used = row["used"] if row else 0

    if used >= GUEST_LIMIT:
        return jsonify({
            "error":   "quota_exceeded",
            "message": f"You've used your {GUEST_LIMIT} free business lookups. Sign up for more!",
            "used":    used,
            "limit":   GUEST_LIMIT,
        }), 429

    body = request.get_json(force=True) or {}
    url  = (body.get("url") or "").strip()

    if not url:
        return jsonify({"error": "url is required"}), 400

    # Validate URL looks reasonable
    if not url.startswith(("http://", "https://")):
        return jsonify({"error": "url must start with http:// or https://"}), 400

    profile   = body.get("profile", "generic")
    pages     = min(int(body.get("pages", 1)), 3)   # guests capped at 3 pages
    delay     = float(body.get("delay", 1.5))
    remaining = GUEST_LIMIT - used
    job_id    = str(uuid.uuid4())[:8]

    _jobs[job_id] = {
        "status":     "running",
        "log":        [],
        "results":    [],
        "count":      0,
        "started_at": now,
        "url":        url,
        "guest":      True,
    }

    def run():
        _run_scrape_subprocess(
            job_id, url, profile, "auto", pages, delay, "json",
            max_results=remaining,
        )
        actual = _jobs[job_id].get("count", 0)
        if actual > 0:
            with sqlite3.connect(str(DB_PATH)) as conn:
                conn.execute(
                    """INSERT INTO guest_usage (ip, used, updated_at) VALUES (?,?,?)
                       ON CONFLICT(ip) DO UPDATE SET used=used+?, updated_at=?""",
                    (ip, actual, now, actual, now),
                )
                conn.commit()

    threading.Thread(target=run, daemon=True).start()
    return jsonify({
        "job_id":           job_id,
        "remaining_before": remaining,
        "message":          "Scrape job started. Poll /api/scrape/<job_id> for status.",
    }), 202


# ═══════════════════════════════════════════════════════════════════════════════
# AUTHENTICATED SCRAPE
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/scrape", methods=["POST"])
def api_scrape():
    user = _require_auth()
    pkg  = PACKAGES.get(user["package"], PACKAGES["free"])
    remaining = pkg["limit"] - user["used"]

    if remaining <= 0:
        return jsonify({
            "error":   "quota_exceeded",
            "message": f"You've used all {pkg['limit']} businesses on the {pkg['name']} plan. Please upgrade.",
            "used":    user["used"],
            "limit":   pkg["limit"],
        }), 429

    body    = request.get_json(force=True) or {}
    url     = (body.get("url") or "").strip()
    if not url:
        return jsonify({"error": "url is required"}), 400
    if not url.startswith(("http://", "https://")):
        return jsonify({"error": "url must start with http:// or https://"}), 400

    profile = body.get("profile", "generic")
    js      = body.get("js", "auto")
    pages   = int(body.get("pages", 5))
    delay   = float(body.get("delay", 1.5))
    fmt     = body.get("format", "all")
    now     = datetime.utcnow().isoformat()

    job_id = str(uuid.uuid4())[:8]
    _jobs[job_id] = {
        "status":     "running",
        "log":        [],
        "results":    [],
        "count":      0,
        "started_at": now,
        "url":        url,
        "user_id":    user["id"],
    }

    def run():
        _run_scrape_subprocess(
            job_id, url, profile, js, pages, delay, fmt,
            max_results=remaining,
        )
        actual = _jobs[job_id].get("count", 0)
        if actual > 0:
            with sqlite3.connect(str(DB_PATH)) as conn:
                conn.execute(
                    "UPDATE users SET used = used + ? WHERE id = ?",
                    (actual, user["id"]),
                )
                conn.commit()

    threading.Thread(target=run, daemon=True).start()
    return jsonify({
        "job_id":           job_id,
        "remaining_before": remaining,
        "message":          "Scrape job started. Poll /api/scrape/<job_id> for status.",
    }), 202


@app.route("/api/scrape/<job_id>")
def api_scrape_status(job_id):
    job = _jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify(job)


# ═══════════════════════════════════════════════════════════════════════════════
# RECORDS / STATS / EXPORT  (auth required)
# ═══════════════════════════════════════════════════════════════════════════════
@app.route("/api/records")
def api_records():
    _require_auth()
    records = _load_output_files()
    records = [_normalise_record(r) for r in records]

    q = request.args.get("q", "").lower().strip()
    if q:
        records = [r for r in records
                   if q in " ".join(str(v) for v in r.values()).lower()]

    status_f = request.args.get("status", "").lower()
    if status_f:
        def _matches(r):
            c = sum(bool(r.get(k)) for k in ("phone","email","address","website"))
            s = "complete" if c >= 3 else "partial" if c >= 1 else "empty"
            return s == status_f
        records = [r for r in records if _matches(r)]

    sort_col = request.args.get("sort", "scraped_at")
    sort_asc = request.args.get("dir", "desc") != "desc"
    records.sort(key=lambda r: str(r.get(sort_col, "")), reverse=not sort_asc)

    page     = max(1, int(request.args.get("page", 1)))
    per_page = min(200, max(1, int(request.args.get("per_page", 25))))
    total    = len(records)
    start    = (page - 1) * per_page

    return jsonify({
        "records":     records[start: start + per_page],
        "total":       total,
        "page":        page,
        "per_page":    per_page,
        "total_pages": (total + per_page - 1) // per_page,
    })


@app.route("/api/stats")
def api_stats():
    _require_auth()
    records = [_normalise_record(r) for r in _load_output_files()]
    stats   = _compute_stats(records)

    cats: dict = {}
    for r in records:
        cat = r.get("category")
        if cat:
            cats[cat] = cats.get(cat, 0) + 1
    top_cats = sorted(cats.items(), key=lambda x: -x[1])[:10]

    files = []
    for pat in ("scraped_*.json", "businesses_*.json"):
        for f in sorted(OUTPUT_DIR.glob(pat), reverse=True):
            try:
                data  = json.loads(f.read_text(encoding="utf-8"))
                count = len(data) if isinstance(data, list) else 0
                files.append({
                    "name":     f.name,
                    "records":  count,
                    "size_kb":  round(f.stat().st_size / 1024, 1),
                })
            except Exception:
                pass

    return jsonify({**stats, "top_categories": top_cats, "output_files": files})


@app.route("/api/export/csv")
def api_export_csv():
    _require_auth()
    records = [_normalise_record(r) for r in _load_output_files()]
    if not records:
        return jsonify({"error": "No data to export"}), 404

    fields = list(records[0].keys())
    buf    = io.StringIO()
    buf.write("\ufeff")   # UTF-8 BOM for Excel
    writer = csv.DictWriter(buf, fieldnames=fields, extrasaction="ignore")
    writer.writeheader()
    writer.writerows(records)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        buf.getvalue(),
        mimetype="text/csv",
        headers={
            "Content-Disposition": f"attachment; filename=businesses_{ts}.csv",
            "Content-Type":        "text/csv; charset=utf-8-sig",
        },
    )


@app.route("/api/export/json")
def api_export_json():
    _require_auth()
    records = [_normalise_record(r) for r in _load_output_files()]
    ts      = datetime.now().strftime("%Y%m%d_%H%M%S")
    return Response(
        json.dumps(records, indent=2, ensure_ascii=False),
        mimetype="application/json",
        headers={"Content-Disposition": f"attachment; filename=businesses_{ts}.json"},
    )


@app.route("/api/profiles")
def api_profiles():
    return jsonify(["generic", "yellowpages", "yelp", "single"])


# ── Dev server ─────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    init_db()
    print("\n  ScraperPro v2.1 starting…")
    print("  Home      →  http://localhost:5000")
    print("  Dashboard →  http://localhost:5000/dashboard\n")
    app.run(host="0.0.0.0", port=5000, debug=False)