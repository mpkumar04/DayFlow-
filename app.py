"""
DayFlow AI  -  Work Schedule & Inbox Assistant  (v3.1)

Requirements:
    pip install requests google-genai

Run:
    python dayflow_ai.py
"""
from __future__ import annotations

import base64
import csv
import hashlib
import json
import os
import queue
import re
import secrets
import subprocess
import sys
import threading
import time
import traceback
import urllib.parse
import uuid
import webbrowser
from datetime import date, datetime, timedelta
from http.server import BaseHTTPRequestHandler, HTTPServer
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

try:
    import requests
except ImportError:  # pragma: no cover
    requests = None

try:
    import winsound  # Windows only
except ImportError:  # pragma: no cover
    winsound = None

# --------------------------------------------------------------------------- #
#  Storage
# --------------------------------------------------------------------------- #
APP_NAME = "DayFlow"
APP_VERSION = "3.1"

if os.environ.get("APPDATA"):
    APP_DIR = os.path.join(os.environ["APPDATA"], "DayFlowAI_Python")  # same folder as v1/v2
else:
    APP_DIR = os.path.join(os.path.expanduser("~"), ".dayflow_ai")
os.makedirs(APP_DIR, exist_ok=True)

TASKS_FILE = os.path.join(APP_DIR, "tasks.json")
SETTINGS_FILE = os.path.join(APP_DIR, "settings.json")
TOKENS_FILE = os.path.join(APP_DIR, "tokens.json")
STATE_FILE = os.path.join(APP_DIR, "state.json")


def read_json(path, default):
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        try:  # keep the broken file instead of silently overwriting it
            os.replace(path, f"{path}.corrupt-{datetime.now():%Y%m%d%H%M%S}")
        except OSError:
            pass
        return default


def write_json(path, data, private=False):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp, path)  # atomic: never leaves a half-written file
    if private:
        try:
            os.chmod(path, 0o600)
        except OSError:
            pass


# --------------------------------------------------------------------------- #
#  Constants / helpers
# --------------------------------------------------------------------------- #
PRIORITIES = ["High", "Medium", "Low"]
STATUSES = ["To Do", "In Progress", "Completed", "On Hold"]
REPEATS = ["None", "Daily", "Weekdays", "Weekly"]
DURATIONS = [15, 30, 45, 60, 90, 120, 180, 240]
THEME_CYCLE = ["Light", "Dark", "Night", "Auto"]
THEME_ICON = {"Light": "Light", "Dark": "Dark", "Night": "Night", "Auto": "Auto"}
PRIORITY_RANK = {"High": 0, "Medium": 1, "Low": 2}
PRIORITY_ICON = {"High": "▲ High", "Medium": "● Medium", "Low": "▼ Low"}
STATUS_ICON = {"To Do": "○ To Do", "In Progress": "◐ In Progress", "Completed": "✓ Completed", "On Hold": "‖ On Hold"}

# Windows system icon fonts (monochrome, crisp at any size). If unavailable,
# fall back to plain Unicode glyphs that every font renders.
MDL2_GLYPHS = {
    "calendar": "\uE787",   # Calendar
    "mail":     "\uE715",   # Mail
    "settings": "\uE713",   # Gear
    "add":      "\uE710",   # Plus
    "edit":     "\uE70F",   # Pencil
    "delete":   "\uE74D",   # Trash
    "check":    "\uE73E",   # CheckMark
    "search":   "\uE721",   # Search
    "bolt":     "\uE945",   # LightningBolt
    "clock":    "\uE823",   # Clock
}
UNI_FALLBACK = {
    "calendar": "◷", "mail": "✉", "settings": "⚙", "add": "＋", "edit": "✎",
    "delete": "✕", "check": "✓", "search": "⌕", "bolt": "✦", "clock": "◷",
}
EMAIL_MODES = ["Automatically", "Ask me to review first"]

THEMES = {
    "Light": dict(
        bg="#F1F5F9", bar="#FFFFFF", card="#FFFFFF", card_alt="#EEF2F7", input="#FFFFFF",
        border="#D9E0EA", text="#0F172A", muted="#64748B", accent="#4F46E5", accent_hover="#4338CA",
        accent_soft="#E0E7FF", accent_text="#4338CA", success="#16A34A", success_hover="#15803D",
        warning="#D97706", danger="#DC2626", danger_hover="#B91C1C", info="#2563EB", select="#C7D2FE",
        select_fg="#1E1B4B", on_accent="#FFFFFF",
    ),
    "Dark": dict(
        bg="#0F172A", bar="#0B1220", card="#1E293B", card_alt="#273449", input="#0F172A",
        border="#334155", text="#F1F5F9", muted="#94A3B8", accent="#6366F1", accent_hover="#4F46E5",
        accent_soft="#312E81", accent_text="#C7D2FE", success="#22C55E", success_hover="#16A34A",
        warning="#F59E0B", danger="#EF4444", danger_hover="#DC2626", info="#38BDF8", select="#3730A3",
        select_fg="#FFFFFF", on_accent="#FFFFFF",
    ),
    # Night: pure black + warm, low-blue colours that are easy on the eyes in the dark.
    "Night": dict(
        bg="#000000", bar="#080808", card="#111111", card_alt="#1C1C1C", input="#000000",
        border="#2B2B2B", text="#E8DCC8", muted="#938A78", accent="#D97706", accent_hover="#B45309",
        accent_soft="#2E1C06", accent_text="#FBBF24", success="#7CB342", success_hover="#689F38",
        warning="#E8A317", danger="#D6454A", danger_hover="#B93A3F", info="#7BA7C7", select="#3A2606",
        select_fg="#FFE8C2", on_accent="#1A1000",
    ),
}

DEFAULT_SETTINGS = {
    "gemini_api_key": "",
    "gemini_model": "gemini-2.5-flash",
    "google_client_id": "",
    "google_client_secret": "",
    "microsoft_client_id": "",
    "microsoft_tenant_id": "common",
    "email_mode": "Automatically",
    "auto_scan_minutes": "30",
    "scan_on_start": True,
    "work_start": "09:00",
    "work_end": "18:00",
    "default_duration": "30",
    "reminder_sound": True,
    "reminder_lead_minutes": "10",
    "overdue_nag_minutes": "0",
    "default_priority": "Medium",
    "default_status": "To Do",
    "theme": "Dark",
}


def blend(c1, c2, a):
    """Mix two #RRGGBB colours; a=0 -> c1, a=1 -> c2."""
    x = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    y = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(int(p * (1 - a) + q * a) for p, q in zip(x, y))


def parse_date(s):
    try:
        return datetime.strptime(str(s).strip(), "%Y-%m-%d").date()
    except (ValueError, TypeError):
        return None


def parse_time(s):
    try:
        t = datetime.strptime(str(s).strip(), "%H:%M")
        return f"{t.hour:02d}:{t.minute:02d}"
    except (ValueError, TypeError):
        return None


def parse_iso(s):
    try:
        return datetime.fromisoformat(s) if s else None
    except (ValueError, TypeError):
        return None


def to_min(hhmm):
    h, m = map(int, hhmm.split(":"))
    return h * 60 + m


def from_min(m):
    m = max(0, min(m, 24 * 60 - 1))
    return f"{m // 60:02d}:{m % 60:02d}"


def dur_label(m):
    m = int(m)
    h, mm = divmod(m, 60)
    if h == 0:
        return f"{mm} min"
    return f"{h} h" if mm == 0 else f"{h} h {mm} min"


def task_dt(t):
    d, tm = parse_date(t.get("date")), parse_time(t.get("time"))
    if not d or not tm:
        return None
    h, m = map(int, tm.split(":"))
    return datetime(d.year, d.month, d.day, h, m)


def task_end(t):
    dt = task_dt(t)
    return dt + timedelta(minutes=int(t.get("duration", 30))) if dt else None


def is_overdue(t, now):
    dt = task_dt(t)
    return t.get("status") != "Completed" and dt is not None and dt < now


def friendly_date(d, today):
    if d is None:
        return "—"
    delta = (d - today).days
    if delta == 0:
        return "Today"
    if delta == 1:
        return "Tomorrow"
    if delta == -1:
        return "Yesterday"
    fmt = "%a %d %b" if d.year == today.year else "%a %d %b %Y"
    return d.strftime(fmt)


def human_delta(td):
    mins = int(td.total_seconds() // 60)
    if mins <= 0:
        return "now"
    h, m = divmod(mins, 60)
    if h >= 24:
        return f"in {h // 24}d {h % 24}h"
    return f"in {h}h {m}m" if h else f"in {m}m"


def normalize_task(t):
    """Upgrade tasks from older versions and fill any missing fields."""
    t = dict(t)
    t["id"] = str(t.get("id") or uuid.uuid4().hex)
    t["title"] = str(t.get("title") or "Untitled task").strip()
    t["date"] = t["date"] if parse_date(t.get("date")) else date.today().isoformat()
    t["time"] = parse_time(t.get("time")) or "09:00"
    try:
        t["duration"] = max(5, int(t.get("duration") or 30))
    except (ValueError, TypeError):
        t["duration"] = 30
    t["priority"] = t.get("priority") if t.get("priority") in PRIORITIES else "Medium"
    t["status"] = t.get("status") if t.get("status") in STATUSES else "To Do"
    t["source"] = str(t.get("source") or "Manual")
    t["notes"] = str(t.get("notes") or "")
    t["repeat"] = t.get("repeat") if t.get("repeat") in REPEATS else "None"
    t["reminded"] = bool(t.get("reminded", False))
    t["pre_reminded"] = bool(t.get("pre_reminded", t["reminded"]))
    t["snooze_until"] = str(t.get("snooze_until") or "")
    t["last_alert"] = str(t.get("last_alert") or "")
    t["completed_at"] = str(t.get("completed_at") or "")
    return t


def parse_json_loose(text):
    """Parse JSON that may be wrapped in code fences or surrounded by prose."""
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?\s*|\s*```$", "", text, flags=re.I)
    try:
        return json.loads(text)
    except ValueError:
        for o, c in (("[", "]"), ("{", "}")):
            a, b = text.find(o), text.rfind(c)
            if a != -1 and b > a:
                try:
                    return json.loads(text[a:b + 1])
                except ValueError:
                    continue
        raise


def label_to_min(label):
    """'1 h 30 min' -> 90"""
    h = re.search(r"(\d+)\s*h", str(label))
    m = re.search(r"(\d+)\s*min", str(label))
    return (int(h.group(1)) * 60 if h else 0) + (int(m.group(1)) if m else 0) or 30


_WD = {"monday": 0, "mon": 0, "tuesday": 1, "tue": 1, "tues": 1, "wednesday": 2, "wed": 2, "thursday": 3,
       "thu": 3, "thur": 3, "thurs": 3, "friday": 4, "fri": 4, "saturday": 5, "sat": 5, "sunday": 6, "sun": 6}


def parse_task_local(text, now=None):
    """Offline natural-language parser: 'call Rahul tomorrow 3pm for 30 min urgent weekly'."""
    now = now or datetime.now()
    raw = (text or "").strip()
    s = " " + raw + " "
    out = {"title": "", "date": None, "time": None, "duration": None, "priority": "Medium", "repeat": "None", "notes": ""}

    def grab(pattern):
        nonlocal s
        m = re.search(pattern, s, flags=re.I)
        if m:
            s = s[:m.start()] + " " + s[m.end():]
        return m

    if grab(r"\b(urgent(ly)?|asap|critical|high[ -]priority|important)\b"):
        out["priority"] = "High"
    elif grab(r"\b(low[ -]priority|no rush|whenever|someday)\b"):
        out["priority"] = "Low"
    if grab(r"\b(every weekday|weekdays)\b"):
        out["repeat"] = "Weekdays"
    elif grab(r"\b(every ?day|daily)\b"):
        out["repeat"] = "Daily"
    elif grab(r"\b(every week|weekly)\b"):
        out["repeat"] = "Weekly"

    tonight = bool(re.search(r"\btonight\b", raw, flags=re.I))
    m = grab(r"(?:\bat\s+|@\s*)?\b(\d{1,2})(?::(\d{2}))?\s*(am|pm)\b")
    if m:
        h, mi, ap = int(m.group(1)), int(m.group(2) or 0), m.group(3).lower()
        if 1 <= h <= 12 and mi <= 59:
            h = (h % 12) + (12 if ap == "pm" else 0)
            out["time"] = f"{h:02d}:{mi:02d}"
    if not out["time"]:
        m = grab(r"(?:\bat\s+|@\s*)?\b([01]?\d|2[0-3]):([0-5]\d)\b")
        if m:
            out["time"] = f"{int(m.group(1)):02d}:{m.group(2)}"
    if not out["time"]:
        m = grab(r"\bat\s+(\d{1,2})\b(?!\s*(?:min|mins|minutes|hour|hours|h)\b)")
        if m and int(m.group(1)) <= 23:
            h = int(m.group(1))
            out["time"] = f"{(h + 12 if 1 <= h < 7 else h):02d}:00"
    if not out["time"]:
        if grab(r"\bnoon\b"):
            out["time"] = "12:00"
        elif grab(r"\b(?:this\s+)?morning\b"):
            out["time"] = "09:00"
        elif grab(r"\b(?:this\s+)?afternoon\b"):
            out["time"] = "14:00"
        elif grab(r"\b(?:this\s+)?evening\b"):
            out["time"] = "18:00"

    m = grab(r"\b(?:for\s+)?(\d+(?:\.\d+)?)\s*(hours?|hrs?|h|minutes?|mins?)\b")
    if m:
        n, unit = float(m.group(1)), m.group(2).lower()
        out["duration"] = int(n * 60) if unit.startswith("h") else int(n)

    today = now.date()
    m = grab(r"\b(\d{4}-\d{2}-\d{2})\b")
    if m:
        out["date"] = m.group(1)
    elif grab(r"\bday after tomorrow\b"):
        out["date"] = (today + timedelta(days=2)).isoformat()
    elif grab(r"\b(tomorrow|tmrw|tmr)\b"):
        out["date"] = (today + timedelta(days=1)).isoformat()
    else:
        m = grab(r"\bin\s+(\d+)\s+days?\b")
        if m:
            out["date"] = (today + timedelta(days=int(m.group(1)))).isoformat()
        elif grab(r"\bnext week\b"):
            out["date"] = (today + timedelta(days=7)).isoformat()
        elif grab(r"\b(today|tonight)\b"):
            out["date"] = today.isoformat()
        else:
            m = grab(r"\b(next\s+|this\s+|on\s+)?(monday|tuesday|wednesday|thursday|friday|saturday|sunday|mon|tues?|wed|thu(?:rs?)?|fri|sat|sun)\b")
            if m:
                delta = (_WD[m.group(2).lower()] - today.weekday()) % 7
                if delta == 0 and not (m.group(1) or "").strip().lower() == "this":
                    delta = 7
                out["date"] = (today + timedelta(days=delta)).isoformat()
    if tonight and not out["time"]:
        out["time"] = "20:00"

    t = re.sub(r"\s+", " ", s).strip(" ,.;:-")
    t = re.sub(r"^(?:please|remind me to|remember to|i need to|need to|todo:?)\s+", "", t, flags=re.I)
    t = re.sub(r"(?:\s+(?:on|at|by|for|to|in|this|next|from|and))+$", "", t, flags=re.I).strip(" ,.;:-")
    out["title"] = (t[:1].upper() + t[1:]) if t else raw
    return out


def compute_conflicts(tasks):
    """IDs of open tasks whose time ranges overlap another open task on the same day."""
    by_day, out = {}, set()
    for t in tasks:
        if t["status"] in ("Completed", "On Hold"):
            continue
        d, tm = parse_date(t["date"]), parse_time(t["time"])
        if d and tm:
            s = to_min(tm)
            by_day.setdefault(d, []).append((s, s + t["duration"], t["id"]))
    for items in by_day.values():
        maxend, maxid = -1, None
        for s, e, i in sorted(items):
            if s < maxend:
                out.update((i, maxid))
            if e > maxend:
                maxend, maxid = e, i
    return out


class Cancelled(Exception):
    pass


class AuthExpired(Exception):
    pass


def api_error(resp):
    try:
        j = resp.json()
        err = j.get("error")
        msg = j.get("error_description") or (err.get("message") if isinstance(err, dict) else err) or resp.text
    except Exception:
        msg = (resp.text or "")[:300]
    return f"HTTP {resp.status_code}: {msg}"


# --------------------------------------------------------------------------- #
#  OAuth / email clients
# --------------------------------------------------------------------------- #
class TokenStore:
    def __init__(self, path):
        self.path = path
        self.lock = threading.Lock()

    def get(self, provider):
        with self.lock:
            return dict(read_json(self.path, {}).get(provider, {}))

    def set(self, provider, data):
        with self.lock:
            all_tokens = read_json(self.path, {})
            all_tokens[provider] = data
            write_json(self.path, all_tokens, private=True)

    def clear(self, provider):
        with self.lock:
            all_tokens = read_json(self.path, {})
            all_tokens.pop(provider, None)
            write_json(self.path, all_tokens, private=True)

    def connected(self, provider):
        return bool(self.get(provider).get("refresh_token"))


class GmailClient:
    AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
    TOKEN_URL = "https://oauth2.googleapis.com/token"
    SCOPE = "https://www.googleapis.com/auth/gmail.readonly"
    PORT = 42813
    REDIRECT = f"http://localhost:{PORT}/oauth2callback"

    def __init__(self, store, client_id, client_secret, cancel, log):
        self.store, self.cid, self.secret, self.cancel, self.log = store, client_id, client_secret, cancel, log

    def access_token(self, interactive=True):
        tok = self.store.get("gmail")
        if tok.get("access_token") and tok.get("expires_at", 0) > time.time() + 60:
            return tok["access_token"]
        if tok.get("refresh_token"):
            try:
                return self._refresh(tok)
            except AuthExpired:
                self.store.clear("gmail")
        if not interactive:
            raise RuntimeError("Gmail is not connected. Open the AI Assistant tab and click 'Scan Gmail' once to sign in.")
        return self._authorize()

    def _save(self, j, old=None):
        data = {
            "access_token": j["access_token"],
            "expires_at": time.time() + int(j.get("expires_in", 3600)),
            "refresh_token": j.get("refresh_token") or (old or {}).get("refresh_token", ""),
        }
        self.store.set("gmail", data)
        return data["access_token"]

    def _refresh(self, tok):
        r = requests.post(self.TOKEN_URL, timeout=30, data={
            "client_id": self.cid, "client_secret": self.secret,
            "refresh_token": tok["refresh_token"], "grant_type": "refresh_token"})
        if r.status_code != 200:
            if "invalid_grant" in r.text:
                raise AuthExpired()
            raise RuntimeError("Gmail token refresh failed — " + api_error(r))
        return self._save(r.json(), tok)

    def _authorize(self):
        verifier = secrets.token_urlsafe(64)
        challenge = base64.urlsafe_b64encode(hashlib.sha256(verifier.encode()).digest()).rstrip(b"=").decode()
        state = secrets.token_urlsafe(16)
        url = self.AUTH_URL + "?" + urllib.parse.urlencode({
            "client_id": self.cid, "redirect_uri": self.REDIRECT, "response_type": "code",
            "scope": self.SCOPE, "access_type": "offline", "prompt": "consent", "state": state,
            "code_challenge": challenge, "code_challenge_method": "S256"})
        result = {}

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self):
                parsed = urllib.parse.urlparse(self.path)
                if parsed.path != "/oauth2callback":
                    self.send_response(404)
                    self.end_headers()
                    return
                qs = urllib.parse.parse_qs(parsed.query)
                if qs.get("state", [""])[0] != state:
                    result["error"] = "State mismatch"
                elif "code" in qs:
                    result["code"] = qs["code"][0]
                else:
                    result["error"] = qs.get("error", ["Authorization failed"])[0]
                ok = "code" in result
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                msg = ("Gmail connected to DayFlow AI. You can close this tab."
                       if ok else "Sign-in failed. Return to DayFlow AI and try again.")
                self.wfile.write(
                    f"<html><body style='font-family:Segoe UI,Arial;text-align:center;margin-top:18vh'>"
                    f"<h2>{msg}</h2></body></html>".encode())

            def log_message(self, *a):
                return

        try:
            server = HTTPServer(("localhost", self.PORT), Handler)
        except OSError as e:
            raise RuntimeError(f"Could not open local port {self.PORT} for sign-in ({e}). Close other programs using it.")
        server.timeout = 1.0
        self.log("Waiting for you to sign in to Google in your browser…")
        webbrowser.open(url)
        deadline = time.time() + 180
        try:
            while time.time() < deadline and not result and not self.cancel.is_set():
                server.handle_request()
        finally:
            server.server_close()
        if self.cancel.is_set():
            raise Cancelled()
        if "code" not in result:
            raise RuntimeError("Google sign-in failed: " + result.get("error", "timed out after 3 minutes"))
        r = requests.post(self.TOKEN_URL, timeout=30, data={
            "code": result["code"], "client_id": self.cid, "client_secret": self.secret,
            "redirect_uri": self.REDIRECT, "grant_type": "authorization_code", "code_verifier": verifier})
        if r.status_code != 200:
            raise RuntimeError("Google token exchange failed — " + api_error(r))
        return self._save(r.json())

    def fetch_recent(self, processed, interactive=True, max_results=30, days=7):
        token = self.access_token(interactive)
        h = {"Authorization": f"Bearer {token}"}
        r = requests.get("https://gmail.googleapis.com/gmail/v1/users/me/messages", headers=h, timeout=30,
                         params={"maxResults": max_results, "q": f"in:inbox newer_than:{days}d"})
        if r.status_code != 200:
            raise RuntimeError("Gmail request failed — " + api_error(r))
        ids = [m["id"] for m in r.json().get("messages", []) if m["id"] not in processed]
        out = []
        for mid in ids:
            if self.cancel.is_set():
                raise Cancelled()
            d = requests.get(f"https://gmail.googleapis.com/gmail/v1/users/me/messages/{mid}", headers=h, timeout=30,
                             params=[("format", "metadata"), ("metadataHeaders", "Subject"), ("metadataHeaders", "From")])
            if d.status_code != 200:
                continue
            d = d.json()
            hd = {x["name"]: x["value"] for x in d.get("payload", {}).get("headers", [])}
            out.append({"id": mid, "text": f"From: {hd.get('From', '')} | Subject: {hd.get('Subject', '')} | "
                                            f"Snippet: {d.get('snippet', '')}"[:600]})
        return out


class OutlookClient:
    SCOPE = "https://graph.microsoft.com/Mail.Read offline_access"

    def __init__(self, store, client_id, tenant, cancel, log, show_code, close_code):
        self.store, self.cid, self.tenant = store, client_id, tenant or "common"
        self.cancel, self.log, self.show_code, self.close_code = cancel, log, show_code, close_code
        self.base = f"https://login.microsoftonline.com/{self.tenant}/oauth2/v2.0"

    def access_token(self, interactive=True):
        tok = self.store.get("outlook")
        if tok.get("access_token") and tok.get("expires_at", 0) > time.time() + 60:
            return tok["access_token"]
        if tok.get("refresh_token"):
            try:
                return self._refresh(tok)
            except AuthExpired:
                self.store.clear("outlook")
        if not interactive:
            raise RuntimeError("Outlook is not connected. Open the AI Assistant tab and click 'Scan Outlook' once to sign in.")
        return self._authorize()

    def _save(self, j, old=None):
        data = {
            "access_token": j["access_token"],
            "expires_at": time.time() + int(j.get("expires_in", 3600)),
            "refresh_token": j.get("refresh_token") or (old or {}).get("refresh_token", ""),
        }
        self.store.set("outlook", data)
        return data["access_token"]

    def _refresh(self, tok):
        r = requests.post(f"{self.base}/token", timeout=30, data={
            "grant_type": "refresh_token", "client_id": self.cid,
            "refresh_token": tok["refresh_token"], "scope": self.SCOPE})
        if r.status_code != 200:
            if r.json().get("error") in ("invalid_grant", "interaction_required"):
                raise AuthExpired()
            raise RuntimeError("Outlook token refresh failed — " + api_error(r))
        return self._save(r.json(), tok)

    def _authorize(self):
        r = requests.post(f"{self.base}/devicecode", timeout=30, data={"client_id": self.cid, "scope": self.SCOPE})
        if r.status_code != 200:
            raise RuntimeError("Microsoft sign-in could not start — " + api_error(r))
        flow = r.json()
        self.show_code(flow["verification_uri"], flow["user_code"])
        self.log("Waiting for you to finish the Microsoft sign-in…")
        interval = int(flow.get("interval", 5))
        deadline = time.time() + int(flow.get("expires_in", 900))
        try:
            while time.time() < deadline:
                if self.cancel.wait(interval):
                    raise Cancelled()
                t = requests.post(f"{self.base}/token", timeout=30, data={
                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                    "client_id": self.cid, "device_code": flow["device_code"]})
                if t.status_code == 200:
                    return self._save(t.json())
                err = t.json().get("error")
                if err == "authorization_pending":
                    continue
                if err == "slow_down":
                    interval += 5
                    continue
                raise RuntimeError("Microsoft sign-in failed — " + api_error(t))
            raise RuntimeError("Microsoft sign-in timed out.")
        finally:
            self.close_code()

    def fetch_recent(self, processed, interactive=True, max_results=30, days=7):
        token = self.access_token(interactive)
        since = (datetime.utcnow() - timedelta(days=days)).strftime("%Y-%m-%dT%H:%M:%SZ")
        r = requests.get("https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages", timeout=30,
                         headers={"Authorization": f"Bearer {token}"},
                         params={"$top": max_results, "$select": "id,subject,from,bodyPreview,receivedDateTime",
                                 "$filter": f"receivedDateTime ge {since}", "$orderby": "receivedDateTime desc"})
        if r.status_code != 200:
            raise RuntimeError("Outlook request failed — " + api_error(r))
        out = []
        for it in r.json().get("value", []):
            if it["id"] in processed:
                continue
            sender = it.get("from", {}).get("emailAddress", {}).get("address", "")
            out.append({"id": it["id"], "text": f"From: {sender} | Subject: {it.get('subject', '')} | "
                                                f"Preview: {it.get('bodyPreview', '')}"[:600]})
        return out


# --------------------------------------------------------------------------- #
#  Small UI widgets
# --------------------------------------------------------------------------- #
class PlaceholderEntry(tk.Entry):
    def __init__(self, parent, placeholder="", fg="#fff", ph_fg="#888", **kw):
        super().__init__(parent, fg=fg, **kw)
        self.placeholder, self._fg, self._ph_fg, self._active = placeholder, fg, ph_fg, False
        self.bind("<FocusIn>", self._focus_in)
        self.bind("<FocusOut>", lambda e: self._show())
        self._show()

    def _show(self):
        if not self._active and not self.get():
            self._active = True
            self.insert(0, self.placeholder)
            self.config(fg=self._ph_fg)

    def _focus_in(self, _e=None):
        if self._active:
            self.delete(0, "end")
            self._active = False
            self.config(fg=self._fg)

    def get_text(self):
        return "" if self._active else self.get().strip()

    def clear(self):
        self._focus_in()
        self.delete(0, "end")
        if self.focus_get() is not self:
            self._show()


class ScrollFrame(tk.Frame):
    def __init__(self, parent, bg):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0, bd=0)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.vsb.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        for seq in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind_all(seq, self._wheel, add="+")

    def _wheel(self, e):
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
            while w is not None and w is not self:
                w = w.master
            if w is not self:
                return
            if e.num == 4:
                self.canvas.yview_scroll(-3, "units")
            elif e.num == 5:
                self.canvas.yview_scroll(3, "units")
            else:
                self.canvas.yview_scroll(int(-e.delta / 120) if abs(e.delta) >= 120 else -e.delta, "units")
        except tk.TclError:
            pass


# --------------------------------------------------------------------------- #
#  Main application
# --------------------------------------------------------------------------- #
class DayFlowApp:
    def __init__(self, root):
        self.root = root
        root.title(f"{APP_NAME} — Schedule & Inbox Assistant")
        root.geometry("1360x840")
        root.minsize(1100, 680)
        try:  # start maximised
            root.state("zoomed")
        except tk.TclError:
            try:
                root.attributes("-zoomed", True)
            except tk.TclError:
                pass

        fams = set(tkfont.families())
        self.ff = next((f for f in ("Segoe UI", "SF Pro Text", "Helvetica Neue", "Ubuntu", "DejaVu Sans") if f in fams), "TkDefaultFont")
        self.mono = next((f for f in ("Cascadia Mono", "Consolas", "Menlo", "DejaVu Sans Mono") if f in fams), "TkFixedFont")
        self.icon_family = next((f for f in ("Segoe Fluent Icons", "Segoe MDL2 Assets") if f in fams), None)

        self.settings = dict(DEFAULT_SETTINGS)
        loaded = read_json(SETTINGS_FILE, {})
        if isinstance(loaded, dict):
            if "auto_scan_minutes" not in loaded and "auto_scan_hours" in loaded:  # migrate from v2
                try:
                    loaded["auto_scan_minutes"] = str(int(float(loaded["auto_scan_hours"]) * 60))
                except (ValueError, TypeError):
                    pass
            if loaded.get("theme") not in THEME_CYCLE:
                loaded.pop("theme", None)
            self.settings.update({k: v for k, v in loaded.items() if k in DEFAULT_SETTINGS})
        raw = read_json(TASKS_FILE, None)
        self.tasks = [normalize_task(t) for t in raw] if isinstance(raw, list) else self.sample_tasks()
        self.state = read_json(STATE_FILE, {})
        self.state.setdefault("processed", {"gmail": [], "outlook": []})
        self.state.setdefault("last_scan", {})
        self.tokens = TokenStore(TOKENS_FILE)

        self.ui_queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.busy = False
        self.toasts = []
        self.undo_stack = []
        self.log_buffer = []
        self.device_dlg = None
        self.fullscreen = False
        self.scope = "Today"
        self.status_filter = "All"
        self.prio_filter = "All"
        self.sort_col, self.sort_desc = "when", False
        self.hist_scope, self.hist_range = "All past", "Last 30 days"
        self.current_view = "schedule"
        self.theme_name = "Dark"
        self._last_minute = None
        self._last_check = 0.0
        self._last_auto_scan = time.time()
        self._status_after = None
        self._tw = {}

        root.protocol("WM_DELETE_WINDOW", self.on_close)
        root.bind("<Control-n>", lambda e: self.open_task_dialog())
        root.bind("<Control-z>", lambda e: self.undo_delete())
        root.bind("<Control-a>", self.on_ctrl_a)
        root.bind("<F11>", lambda e: self.toggle_fullscreen())
        root.bind("<Escape>", lambda e: self.toggle_fullscreen(False) if self.fullscreen else None)
        for i, name in enumerate(("schedule", "history", "ai", "settings"), 1):
            root.bind(f"<Control-Key-{i}>", lambda e, n=name: self.show_view(n))

        self.build_ui()
        self.show_view("schedule")
        root.after(100, self.poll_queue)
        root.after(300, self.tick)
        root.after(2500, self.startup_checks)

    # ------------------------------------------------------------------ data
    def sample_tasks(self):
        today = date.today().isoformat()
        return [
            normalize_task({"title": "Review priority emails & plan the day", "date": today, "time": "09:30",
                            "priority": "High", "status": "In Progress", "notes": "Morning check-in", "duration": 30}),
            normalize_task({"title": "Update project deliverables & status report", "date": today, "time": "14:00",
                            "priority": "Medium", "status": "To Do", "notes": "Afternoon block", "duration": 60}),
        ]

    def save_tasks(self):
        try:
            write_json(TASKS_FILE, self.tasks)
        except OSError as e:
            self.toast("Could not save tasks", str(e), "error")

    def save_settings(self):
        write_json(SETTINGS_FILE, self.settings, private=True)

    def save_state(self):
        try:
            write_json(STATE_FILE, self.state)
        except OSError:
            pass

    def commit(self):
        self.save_tasks()
        self.refresh_all()

    def refresh_all(self):
        self.refresh_workspace()
        self.refresh_history()

    def sget(self, key, cast=int, default=0):
        try:
            return cast(float(self.settings.get(key) or default)) if cast is int else cast(self.settings.get(key) or default)
        except (ValueError, TypeError):
            return default

    # ---------------------------------------------------------------- theming
    def resolve_theme(self):
        t = self.settings.get("theme", "Dark")
        if t == "Auto":
            h = datetime.now().hour
            return "Light" if 7 <= h < 18 else ("Dark" if 18 <= h < 21 else "Night")
        return t if t in THEMES else "Dark"

    def cycle_theme(self):
        cur = self.settings.get("theme", "Dark")
        self.settings["theme"] = THEME_CYCLE[(THEME_CYCLE.index(cur) + 1) % len(THEME_CYCLE)]
        try:
            self.save_settings()
        except OSError:
            pass
        self.rebuild()
        self.set_status(f"Theme: {self.settings['theme']}" + (f" (now {self.theme_name})" if self.settings["theme"] == "Auto" else ""))

    def rebuild(self):
        view = self.current_view
        self.build_ui()
        self.show_view(view)

    def toggle_fullscreen(self, value=None):
        self.fullscreen = (not self.fullscreen) if value is None else value
        try:
            self.root.attributes("-fullscreen", self.fullscreen)
        except tk.TclError:
            pass
        if hasattr(self, "btn_full"):
            self.btn_full.config(text="⤢" if not self.fullscreen else "⤡")

    def configure_styles(self):
        p = self.p
        st = ttk.Style()
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        ff = self.ff
        st.configure(".", background=p["bg"], foreground=p["text"], font=(ff, 10))
        st.configure("Day.Treeview", background=p["card"], fieldbackground=p["card"], foreground=p["text"],
                     borderwidth=0, rowheight=40, font=(ff, 10))
        st.layout("Day.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        st.configure("Day.Treeview.Heading", background=p["card_alt"], foreground=p["muted"], relief="flat",
                     borderwidth=0, font=(ff, 9, "bold"), padding=(12, 9))
        st.map("Day.Treeview.Heading", background=[("active", p["border"])])
        st.map("Day.Treeview", background=[("selected", p["select"])], foreground=[("selected", p["select_fg"])])
        st.configure("TCombobox", fieldbackground=p["input"], background=p["card_alt"], foreground=p["text"],
                     arrowcolor=p["muted"], bordercolor=p["border"], lightcolor=p["border"], darkcolor=p["border"],
                     padding=6, arrowsize=14)
        st.map("TCombobox", fieldbackground=[("readonly", p["input"])], foreground=[("readonly", p["text"])],
               selectbackground=[("readonly", p["input"])], selectforeground=[("readonly", p["text"])],
               bordercolor=[("focus", p["accent"])], background=[("active", p["card_alt"])])
        st.configure("Vertical.TScrollbar", background=p["border"], troughcolor=p["card"], bordercolor=p["card"],
                     arrowcolor=p["muted"], relief="flat", gripcount=0)
        st.map("Vertical.TScrollbar", background=[("active", p["muted"])])
        for name, color in (("Day", p["success"]), ("Busy", p["accent"])):
            st.configure(f"{name}.Horizontal.TProgressbar", troughcolor=p["border"], background=color,
                         bordercolor=p["border"], lightcolor=color, darkcolor=color, thickness=8)
        r = self.root
        r.option_add("*TCombobox*Listbox.background", p["card"])
        r.option_add("*TCombobox*Listbox.foreground", p["text"])
        r.option_add("*TCombobox*Listbox.selectBackground", p["accent"])
        r.option_add("*TCombobox*Listbox.selectForeground", p["on_accent"])
        r.option_add("*TCombobox*Listbox.font", (ff, 10))

    def style_tree_tags(self, tree):
        """Row colours by status: tinted background + coloured text; bold = high priority."""
        p = self.p
        base = tkfont.Font(family=self.ff, size=10)
        bold = tkfont.Font(family=self.ff, size=10, weight="bold")
        strike = tkfont.Font(family=self.ff, size=10, overstrike=True)
        self._tree_fonts = (base, bold, strike)
        card = p["card"]
        spec = {
            "todo": (p["text"], card),
            "progress": (p["info"], blend(card, p["info"], 0.14)),
            "done": (p["muted"], blend(card, p["success"], 0.11)),
            "hold": (p["warning"], blend(card, p["warning"], 0.13)),
            "over": (p["danger"], blend(card, p["danger"], 0.15)),
        }
        for k, (fg, bg) in spec.items():
            for hi in (False, True):
                font = strike if k == "done" else (bold if hi else base)
                tree.tag_configure(k + ("_hi" if hi else ""), foreground=fg, background=bg, font=font)

    def row_tag(self, t, now):
        if t["status"] == "Completed":
            return "done"
        key = ("over" if is_overdue(t, now) else {"In Progress": "progress", "On Hold": "hold"}.get(t["status"], "todo"))
        return key + ("_hi" if t["priority"] == "High" else "")

    def status_color(self, status):
        p = self.p
        return {"To Do": p["muted"], "In Progress": p["info"], "Completed": p["success"], "On Hold": p["warning"]}[status]

    def priority_color(self, prio):
        p = self.p
        return {"High": p["danger"], "Medium": p["warning"], "Low": p["muted"]}[prio]

    def F(self, size=10, bold=False):
        return (self.ff, size, "bold") if bold else (self.ff, size)

    def icon_text(self, name):
        return MDL2_GLYPHS.get(name, "") if self.icon_family else UNI_FALLBACK.get(name, "")

    def icon_font(self, size=11):
        return (self.icon_family, size) if self.icon_family else (self.ff, size)

    def icon_label(self, parent, name, fg=None, size=11, bg=None, width=None):
        p = self.p
        return tk.Label(parent, text=self.icon_text(name), font=self.icon_font(size),
                        fg=fg or p["accent"], bg=bg or parent.cget("bg"), width=width)

    def icon_tile(self, parent, color, letter=None, glyph=None, size=12, tile=30):
        """Rounded-look square badge: system icon glyph, or a bold letter."""
        tile_f = tk.Frame(parent, bg=color, width=tile, height=tile)
        tile_f.pack_propagate(False)
        if glyph:
            self.icon_label(tile_f, glyph, fg="#FFFFFF", size=size, bg=color).place(
                relx=0.5, rely=0.5, anchor="center")
        else:
            tk.Label(tile_f, text=letter, bg=color, fg="#FFFFFF",
                     font=self.F(size, True)).place(relx=0.5, rely=0.5, anchor="center")
        return tile_f

    def _asset_path(self, *parts):
        """Resolve an asset path that works both from source and from a PyInstaller bundle."""
        try:
            base = sys._MEIPASS  # bundled exe: assets extracted here
        except AttributeError:
            base = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(base, *parts)

    def set_window_icon(self):
        """Load DayFlow.ico / DayFlow_32.png as the window icon for taskbar + titlebar."""
        p = self.p
        ico = self._asset_path("assets", "icons", "DayFlow.ico")
        png32 = self._asset_path("assets", "images", "DayFlow_32.png")
        try:
            if os.path.exists(ico):
                self.root.iconbitmap(ico)
                return
        except Exception:
            pass
        try:
            if os.path.exists(png32):
                img = tk.PhotoImage(file=png32)
                self._icon_img = img
                self.root.iconphoto(True, img)
                return
        except Exception:
            pass
        # Last resort: draw a minimal accent circle
        n = 32
        img = tk.PhotoImage(width=n, height=n)
        bg, ring, core = p["bar"], p["accent"], p["on_accent"]
        for y in range(n):
            for x in range(n):
                dx, dy = x - 15.5, y - 15.5
                r2 = dx * dx + dy * dy
                c = core if r2 <= 30 else (ring if r2 <= 225 else bg)
                img.put(f"{{{c}}}", to=(x, y, x + 1, y + 1))
        self._icon_img = img
        self.root.iconphoto(True, img)

    def _load_logo_image(self, size):
        """Return a tk.PhotoImage of the DayFlow logo at the given pixel size, or None."""
        path = self._asset_path("assets", "images", f"DayFlow_{size}.png")
        if not os.path.exists(path):
            return None
        try:
            img = tk.PhotoImage(file=path)
            setattr(self, f"_logo_{size}", img)   # keep reference alive
            return img
        except Exception:
            return None

    def style_titlebar(self, win, dark, color=None):
        """Match the Windows caption bar to the app theme (dark apps get a dark title bar)."""
        if not sys.platform.startswith("win"):
            return False
        try:
            import ctypes
            hwnd = ctypes.windll.user32.GetParent(win.winfo_id())
            dwm = ctypes.windll.dwmapi
            use_dark = ctypes.c_int(1 if dark else 0)
            hr = dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(use_dark), ctypes.sizeof(use_dark))
            if color and color.startswith("#"):
                r, g, b = (int(color[i:i + 2], 16) for i in (1, 3, 5))
                cap = ctypes.c_int((b << 16) | (g << 8) | r)
                dwm.DwmSetWindowAttribute(hwnd, 34, ctypes.byref(cap), ctypes.sizeof(cap))
            return hr == 0
        except Exception:
            return False

    # ------------------------------------------------- smooth-motion helpers
    def _cancel_tween(self, key):
        tok = self._tw.pop(key, None)
        if tok:
            try:
                self.root.after_cancel(tok)
            except Exception:
                pass

    def tween_color(self, widget, attr, to, steps=8, ms=14):
        """Ease a colour-valued option (bg, highlightbackground, …) towards `to`."""
        try:
            start = str(widget.cget(attr))
        except tk.TclError:
            return
        to = str(to)
        if not start.startswith("#") or not to.startswith("#") or steps <= 0:
            try:
                widget.config({attr: to})
            except tk.TclError:
                pass
            return
        key = (id(widget), attr)
        self._cancel_tween(key)
        state = {"i": 0}

        def step():
            state["i"] += 1
            a = state["i"] / steps
            try:
                widget.config({attr: blend(start, to, a)})
            except tk.TclError:
                return
            if a < 1.0:
                self._tw[key] = self.root.after(ms, step)

        step()

    def tween_bg(self, widget, to, steps=8, ms=14):
        self.tween_color(widget, "bg", to, steps, ms)

    def tween_many(self, widgets, to, steps=8, ms=14):
        for w in widgets:
            self.tween_bg(w, to, steps, ms)

    def tween_height(self, widget, target, steps=3, ms=30):
        """Grow a thin frame (tab underline) instead of snapping it to size."""
        key = (id(widget), "height")
        self._cancel_tween(key)
        heights = [max(1, round(target * (i + 1) / steps)) for i in range(steps)]

        def step():
            if not heights:
                return
            h = heights.pop(0)
            try:
                widget.config(height=h)
            except tk.TclError:
                return
            if heights:
                self._tw[key] = self.root.after(ms, step)

        step()

    def bind_pill_hover(self, b, active_fn):
        p = self.p
        b.bind("<Enter>", lambda e: None if b["state"] == "disabled"
               else self.tween_bg(b, blend(p["card"], p["accent"], 0.35)))
        b.bind("<Leave>", lambda e: self.tween_bg(b, p["accent"] if active_fn() else p["card"]))

    def bind_soft_hover(self, widgets, base, tint):
        for w in widgets:
            w.bind("<Enter>", lambda e, w=w: self.tween_bg(w, tint))
            w.bind("<Leave>", lambda e, w=w: self.tween_bg(w, base))

    def button(self, parent, text, command, kind="secondary", px=14, py=7, size=9, anchor="center"):
        p = self.p
        scheme = {
            "primary": (p["accent"], p["on_accent"], p["accent_hover"]),
            "secondary": (p["card_alt"], p["text"], p["border"]),
            "danger": (p["danger"], "#FFFFFF", p["danger_hover"]),
            "success": (p["success"], "#FFFFFF", p["success_hover"]),
            "ghost": (parent.cget("bg"), p["muted"], p["card_alt"]),
        }[kind]
        bg, fg, hover = scheme
        b = tk.Button(parent, text=text, command=command, bg=bg, fg=fg, activebackground=hover,
                      activeforeground=fg, relief="flat", bd=0, cursor="hand2", font=self.F(size, True),
                      padx=px, pady=py, anchor=anchor, highlightthickness=0, disabledforeground=p["muted"])
        b._bg, b._hover = bg, hover
        b.bind("<Enter>", lambda e: None if b["state"] == "disabled" else self.tween_bg(b, b._hover))
        b.bind("<Leave>", lambda e: self.tween_bg(b, b._bg))
        return b

    def entry(self, parent, width=30, textvariable=None, placeholder=None):
        p = self.p
        kw = dict(bg=p["input"], insertbackground=p["text"], relief="flat", font=self.F(10), width=width,
                  highlightthickness=1, highlightbackground=p["border"], highlightcolor=p["accent"], bd=0)
        w = PlaceholderEntry(parent, placeholder=placeholder, fg=p["text"], ph_fg=p["muted"], **kw) \
            if placeholder is not None else tk.Entry(parent, fg=p["text"], textvariable=textvariable, **kw)
        w.bind("<FocusIn>", lambda e: self.tween_color(w, "highlightbackground", p["accent"]), add="+")
        w.bind("<FocusOut>", lambda e: self.tween_color(w, "highlightbackground", p["border"]), add="+")
        return w

    def combo(self, parent, values, width=14, var=None):
        return ttk.Combobox(parent, values=values, width=width, state="readonly", textvariable=var)

    def card(self, parent):
        p = self.p
        return tk.Frame(parent, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])

    # ------------------------------------------------------------------ build
    def build_ui(self):
        for w in self.root.winfo_children():
            w.destroy()
        self.toasts = []
        self._tw = {}
        self.theme_name = self.resolve_theme()
        self.p = THEMES[self.theme_name]
        p = self.p
        self.configure_styles()
        self.root.configure(bg=p["bg"])
        self.set_window_icon()
        self.style_titlebar(self.root, self.theme_name != "Light", p["bar"])

        self.build_topbar()
        bar = tk.Frame(self.root, bg=p["bar"], height=28, highlightthickness=1, highlightbackground=p["border"])
        bar.pack(side="bottom", fill="x")
        self.lbl_status = tk.Label(bar, text="Ready", bg=p["bar"], fg=p["muted"], font=self.F(9), padx=16)
        self.lbl_status.pack(side="left", pady=4)
        tk.Label(bar, text="Ctrl+N new task   ·   Ctrl+1-4 switch tabs   ·   F11 full screen   ·   Ctrl+Z undo delete",
                 bg=p["bar"], fg=p["muted"], font=self.F(8), padx=16).pack(side="right")
        self.content = tk.Frame(self.root, bg=p["bg"])
        self.content.pack(fill="both", expand=True)

        self.views = {
            "schedule": self.build_schedule_view(),
            "history": self.build_history_view(),
            "ai": self.build_ai_view(),
            "settings": self.build_settings_view(),
        }
        self.replay_log()

    def build_topbar(self):
        p = self.p
        bar = tk.Frame(self.root, bg=p["bar"])
        bar.pack(side="top", fill="x")
        tk.Frame(self.root, bg=p["border"], height=1).pack(side="top", fill="x")

        inner = tk.Frame(bar, bg=p["bar"])
        inner.pack(fill="x", padx=20)

        # ── Brand ───────────────────────────────────────────────────────────
        brand = tk.Frame(inner, bg=p["bar"])
        brand.pack(side="left", pady=0)
        logo_img = self._load_logo_image(24)
        if logo_img:
            logo_lbl = tk.Label(brand, image=logo_img, bg=p["bar"], bd=0)
            logo_lbl.pack(side="left")
        else:
            self.icon_tile(brand, p["accent"], glyph="bolt", size=12, tile=26).pack(side="left")
        tk.Label(brand, text="DayFlow", bg=p["bar"], fg=p["text"],
                 font=self.F(12, True)).pack(side="left", padx=(8, 0))

        # ── Tabs ────────────────────────────────────────────────────────────
        tabs = tk.Frame(inner, bg=p["bar"])
        tabs.pack(side="left", padx=(28, 0))
        self.nav = {}

        NAV = [
            ("schedule", "Schedule"),
            ("history",  "History"),
            ("ai",       "AI Assistant"),
            ("settings", "Settings"),
        ]
        for key, label in NAV:
            cell = tk.Frame(tabs, bg=p["bar"], cursor="hand2")
            cell.pack(side="left")

            # Pill container — gets bg tint on active/hover
            pill = tk.Frame(cell, bg=p["bar"])
            pill.pack(padx=2, pady=10)
            lbl = tk.Label(pill, text=label, bg=p["bar"], fg=p["muted"],
                           font=self.F(9, False), padx=14, pady=6)
            lbl.pack()

            # Underline strip — 0 height when inactive, tweened to 2 on active
            ind = tk.Frame(cell, bg=p["bar"], height=0)
            ind.pack(fill="x", padx=6)

            for w in (cell, pill, lbl):
                w.bind("<Button-1>", lambda e, k=key: self.show_view(k))

            # Hover: gently tint the pill
            def _enter(e, pill=pill, lbl=lbl, key=key):
                if key != self.current_view:
                    self.tween_many([pill, lbl], blend(p["bar"], p["accent"], 0.12))
            def _leave(e, pill=pill, lbl=lbl, key=key):
                if key != self.current_view:
                    self.tween_many([pill, lbl], p["bar"])

            for w in (cell, pill, lbl):
                w.bind("<Enter>", _enter)
                w.bind("<Leave>", _leave)

            self.nav[key] = (lbl, pill, ind)

        # ── Right side ──────────────────────────────────────────────────────
        right = tk.Frame(inner, bg=p["bar"])
        right.pack(side="right")

        # New Task button — pill shape with accent color
        btn_new = tk.Button(right, text="+ New Task",
                            command=self.open_task_dialog,
                            bg=p["accent"], fg=p["on_accent"],
                            activebackground=p["accent_hover"],
                            activeforeground=p["on_accent"],
                            relief="flat", bd=0, cursor="hand2",
                            font=self.F(9, True), padx=16, pady=7,
                            highlightthickness=0)
        btn_new._bg, btn_new._hover = p["accent"], p["accent_hover"]
        btn_new.bind("<Enter>", lambda e: self.tween_bg(btn_new, p["accent_hover"]))
        btn_new.bind("<Leave>", lambda e: self.tween_bg(btn_new, p["accent"]))
        btn_new.pack(side="right", padx=(12, 0))

        # Ghost icon-only utility buttons
        def ghost_btn(text, cmd, tip=""):
            b = tk.Button(right, text=text, command=cmd,
                          bg=p["bar"], fg=p["muted"],
                          activebackground=blend(p["bar"], p["accent"], 0.14),
                          activeforeground=p["text"],
                          relief="flat", bd=0, cursor="hand2",
                          font=self.F(9), padx=10, pady=7,
                          highlightthickness=0)
            b._bg = p["bar"]
            b.bind("<Enter>", lambda e: self.tween_bg(b, blend(p["bar"], p["accent"], 0.14)))
            b.bind("<Leave>", lambda e: self.tween_bg(b, b._bg))
            return b

        self.btn_full = ghost_btn(
            "⤢" if not self.fullscreen else "⤡", self.toggle_fullscreen)
        self.btn_full.pack(side="right", padx=2)
        ghost_btn("?", self.show_help).pack(side="right", padx=2)
        self.btn_theme = ghost_btn(
            THEME_ICON[self.settings.get("theme", "Dark")], self.cycle_theme)
        self.btn_theme.pack(side="right", padx=2)

        # Clock — compact, right-aligned, low weight
        clock = tk.Frame(right, bg=p["bar"])
        clock.pack(side="right", padx=(0, 14))
        self.lbl_clock = tk.Label(clock, text="00:00:00", bg=p["bar"],
                                  fg=p["text"], font=self.F(12, True))
        self.lbl_clock.pack(anchor="e")
        self.lbl_date = tk.Label(clock, text="", bg=p["bar"],
                                 fg=p["muted"], font=self.F(7))
        self.lbl_date.pack(anchor="e")

    def show_view(self, name):
        p = self.p
        self.current_view = name
        for f in self.views.values():
            f.pack_forget()
        self.views[name].pack(fill="both", expand=True)
        for k, (lb, pill, ind) in self.nav.items():
            on = k == name
            # Active: bold white label on a soft accent pill + accent underline
            lbl_fg  = p["text"]         if on else p["muted"]
            lbl_bold = True              if on else False
            pill_bg = blend(p["bar"], p["accent"], 0.18) if on else p["bar"]
            ind_bg  = p["accent"]        if on else p["bar"]
            lb.config(fg=lbl_fg, font=self.F(9, lbl_bold))
            self.tween_many([pill, lb], pill_bg)
            ind.config(bg=ind_bg)
            if on:
                ind.config(height=0)
                self.tween_height(ind, 2)
        if name == "schedule":
            self.refresh_workspace()
        elif name == "history":
            self.refresh_history()
        elif name == "ai":
            self.refresh_ai_status()
        elif name == "settings":
            self.load_settings_form()

    def page_header(self, parent, title, subtitle):
        p = self.p
        h = tk.Frame(parent, bg=p["bg"], padx=30, pady=18)
        h.pack(fill="x")
        left = tk.Frame(h, bg=p["bg"])
        left.pack(side="left")
        tk.Label(left, text=title, bg=p["bg"], fg=p["text"], font=self.F(20, True)).pack(anchor="w")
        sub = tk.Label(left, text=subtitle, bg=p["bg"], fg=p["muted"], font=self.F(10))
        sub.pack(anchor="w", pady=(2, 0))
        right = tk.Frame(h, bg=p["bg"])
        right.pack(side="right")
        return sub, right

    def stat_card(self, parent, col, key, text, color, command=None):
        p = self.p
        c = tk.Frame(parent, bg=p["card"], padx=16, pady=11, highlightthickness=1, highlightbackground=p["border"],
                     cursor="hand2" if command else "")
        c.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 10, 0))
        parent.grid_columnconfigure(col, weight=1, uniform="stat")
        strip = tk.Frame(c, bg=color, height=3)
        strip.pack(fill="x", pady=(0, 8))
        t = tk.Label(c, text=text.upper(), bg=p["card"], fg=p["muted"], font=self.F(8, True))
        t.pack(anchor="w")
        v = tk.Label(c, text="0", bg=p["card"], fg=color, font=self.F(22, True))
        v.pack(anchor="w")
        if command:
            for w in (c, t, v, strip):
                w.configure(cursor="hand2")
                w.bind("<Button-1>", lambda e, k=key: command(k))
            for w in (c, t, v):
                w.bind("<Enter>", lambda e: self.tween_color(c, "highlightbackground", p["accent"], steps=6))
                w.bind("<Leave>", lambda e: self.tween_color(
                    c, "highlightbackground",
                    p["accent"] if key == self.status_filter else p["border"], steps=6))
        return v, c

    # --------------------------------------------------------- schedule view
    def build_schedule_view(self):
        p = self.p
        f = tk.Frame(self.content, bg=p["bg"])
        self.lbl_next, hr = self.page_header(f, "Schedule", "")
        self.lbl_progress = tk.Label(hr, text="", bg=p["bg"], fg=p["muted"], font=self.F(9))
        self.lbl_progress.pack(anchor="e")
        self.pb_today = ttk.Progressbar(hr, style="Day.Horizontal.TProgressbar", maximum=100, length=220, mode="determinate")
        self.pb_today.pack(anchor="e", pady=(4, 0))

        cards = tk.Frame(f, bg=p["bg"], padx=30)
        cards.pack(fill="x")
        self.stat_labels, self.stat_cards = {}, {}
        for i, (key, text, color) in enumerate((("All", "Total", p["accent_text"]), ("To Do", "To Do", p["muted"]),
                                                ("In Progress", "In Progress", p["info"]),
                                                ("Completed", "Completed", p["success"]), ("On Hold", "On Hold", p["warning"]))):
            v, c = self.stat_card(cards, i, key, text, color, self.set_status_filter)
            self.stat_labels[key], self.stat_cards[key] = v, c

        tb = tk.Frame(f, bg=p["bg"], padx=30, pady=14)
        tb.pack(fill="x")
        seg = tk.Frame(tb, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])
        seg.pack(side="left")
        self.scope_btns = {}
        for name in ("Today", "Upcoming", "Overdue", "All"):
            b = tk.Button(seg, text=name, relief="flat", bd=0, cursor="hand2", font=self.F(9, True), padx=14, pady=6,
                          highlightthickness=0, command=lambda n=name: self.set_scope(n))
            b.pack(side="left", padx=2, pady=2)
            self.scope_btns[name] = b
            self.bind_pill_hover(b, lambda n=name: n == self.scope)
        self.var_fstatus = tk.StringVar(value=self.status_filter if self.status_filter != "All" else "All statuses")
        self.var_fprio = tk.StringVar(value=self.prio_filter if self.prio_filter != "All" else "All priorities")
        fs = self.combo(tb, ["All statuses"] + STATUSES, 13, self.var_fstatus)
        fs.pack(side="left", padx=(12, 0))
        fs.bind("<<ComboboxSelected>>", lambda e: self.apply_status_combo())
        fp = self.combo(tb, ["All priorities"] + PRIORITIES, 13, self.var_fprio)
        fp.pack(side="left", padx=(8, 0))
        fp.bind("<<ComboboxSelected>>", lambda e: self.apply_prio_combo())
        self.ent_search = self.entry(tb, width=30, placeholder="Search tasks…")
        self.ent_search.pack(side="right", ipady=6)
        self.ent_search.bind("<KeyRelease>", lambda e: self.refresh_workspace())

        ab = tk.Frame(f, bg=p["bg"], padx=30)
        ab.pack(fill="x", pady=(0, 10))
        self.ent_quick = self.entry(ab, width=40, placeholder="Type anything and press Enter — e.g. “call Rahul tomorrow 3pm for 30 min, urgent”. AI fills the rest.")
        self.ent_quick.pack(side="left", fill="x", expand=True, ipady=7)
        self.ent_quick.bind("<Return>", lambda e: self.quick_add())
        self.button(ab, "Add task", self.quick_add, "primary", py=8).pack(side="left", padx=(8, 14))
        self.button(ab, "Start", lambda: self.bulk_status("In Progress"), "secondary", py=8).pack(side="left", padx=3)
        self.button(ab, "Complete", lambda: self.bulk_status("Completed"), "success", py=8).pack(side="left", padx=3)
        self.button(ab, "Edit", self.edit_selected, "secondary", py=8).pack(side="left", padx=3)
        self.button(ab, "Delete", self.delete_selected, "danger", py=8).pack(side="left", padx=3)
        self.button(ab, "Select all", self.select_all_tasks, "secondary", py=8).pack(side="left", padx=3)
        self.button(ab, "Clear selection", self.clear_task_selection, "secondary", py=8).pack(side="left", padx=3)
        more = self.button(ab, "More ▾", None, "secondary", py=8)
        more.config(command=lambda: self.show_more_menu(more))
        more.pack(side="left", padx=3)

        legend = tk.Frame(f, bg=p["bg"], padx=30)
        legend.pack(side="bottom", fill="x", pady=(0, 10))
        for text, color in (("● To Do", p["text"]), ("● In Progress", p["info"]), ("● Completed", p["success"]),
                            ("● On Hold", p["warning"]), ("● Overdue", p["danger"]), ("● Time clash", p["warning"]),
                            ("Bold = high priority", p["muted"]), ("Click the box in a row to complete", p["muted"])):
            tk.Label(legend, text=text, bg=p["bg"], fg=color, font=self.F(8, True)).pack(side="left", padx=(0, 16))

        wrap = tk.Frame(f, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])
        wrap.pack(fill="both", expand=True, padx=30, pady=(0, 8))
        cols = ("done", "when", "title", "priority", "status", "source", "notes")
        self.col_titles = {"done": "", "when": "WHEN", "title": "TASK", "priority": "PRIORITY", "status": "STATUS",
                           "source": "SOURCE", "notes": "NOTES"}
        self.tree = ttk.Treeview(wrap, style="Day.Treeview", columns=cols, show="headings", selectmode="extended")
        for c, w, stretch in (("done", 46, False), ("when", 215, False), ("title", 420, True), ("priority", 105, False),
                              ("status", 130, False), ("source", 90, False), ("notes", 260, True)):
            self.tree.column(c, width=w, minwidth=40, anchor="center" if c == "done" else "w", stretch=stretch)
            self.tree.heading(c, text=self.col_titles[c], anchor="center" if c == "done" else "w")
            if c != "done":
                self.tree.heading(c, command=lambda c=c: self.sort_by(c))
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.style_tree_tags(self.tree)

        self.lbl_empty = tk.Label(wrap, text="No tasks here.\nType in the Quick add box above, or press Ctrl+N.", bg=p["card"],
                                  fg=p["muted"], font=self.F(11), justify="center")

        self.tree.bind("<Button-1>", self.on_tree_click)
        self.tree.bind("<Double-1>", lambda e: self.edit_selected() if self.tree.identify_column(e.x) != "#1" else None)
        self.tree.bind("<Return>", lambda e: self.edit_selected())
        self.tree.bind("<Delete>", lambda e: self.delete_selected())
        self.tree.bind("<Button-3>", self.on_tree_right_click)
        self.tree.bind("<Button-2>", self.on_tree_right_click)

        self.ctx = tk.Menu(self.root, tearoff=0, bg=p["card"], fg=p["text"], activebackground=p["accent"],
                           activeforeground=p["on_accent"], bd=0, font=self.F(10))
        self.ctx.add_command(label="Edit…", command=self.edit_selected)
        self.ctx.add_command(label="Select all", command=self.select_all_tasks)
        self.ctx.add_command(label="Clear selection", command=self.clear_task_selection)
        for s in STATUSES:
            self.ctx.add_command(label=f"Mark as {s}", command=lambda s=s: self.bulk_status(s))
        self.ctx.add_separator()
        self.ctx.add_command(label="Move to next free slot", command=self.move_to_free_slot)
        self.ctx.add_command(label="Move to tomorrow", command=self.move_to_tomorrow)
        self.ctx.add_command(label="Duplicate", command=self.duplicate_selected)
        self.ctx.add_separator()
        self.ctx.add_command(label="Delete", command=self.delete_selected)
        return f

    def style_scope_buttons(self, counts):
        p = self.p
        for name, b in self.scope_btns.items():
            active = name == self.scope
            b.config(text=f"{name}  {counts.get(name, 0)}", bg=p["accent"] if active else p["card"],
                     fg=p["on_accent"] if active else p["muted"], activebackground=p["accent_hover"],
                     activeforeground=p["on_accent"])

    def set_scope(self, name):
        self.scope = name
        self.refresh_workspace()

    def set_status_filter(self, key):
        self.status_filter = "All" if key == self.status_filter else key
        if hasattr(self, "var_fstatus"):
            self.var_fstatus.set(self.status_filter if self.status_filter != "All" else "All statuses")
        self.refresh_workspace()

    def apply_status_combo(self):
        val = self.var_fstatus.get()
        self.status_filter = "All" if val == "All statuses" else val
        self.refresh_workspace()

    def apply_prio_combo(self):
        val = self.var_fprio.get()
        self.prio_filter = "All" if val == "All priorities" else val
        self.refresh_workspace()

    def active_tree(self):
        return getattr(self, "htree", None) if self.current_view == "history" else getattr(self, "tree", None)

    def select_all_tasks(self):
        tree = self.active_tree()
        if tree is not None and tree.get_children():
            tree.selection_set(tree.get_children())
            self.set_status("Selected every row in view. Ctrl+A toggles it off.")

    def clear_task_selection(self):
        tree = self.active_tree()
        if tree is not None:
            tree.selection_set(())
            self.set_status("Selection cleared.")

    def on_ctrl_a(self, _e=None):
        w = self.root.focus_get()
        if isinstance(w, (tk.Entry, tk.Text)):
            return None
        tree = self.active_tree()
        if tree is None:
            return None
        if tree.selection() and len(tree.selection()) == len(tree.get_children()):
            self.clear_task_selection()
        else:
            self.select_all_tasks()
        return "break"

    def sort_by(self, col):
        self.sort_desc = (not self.sort_desc) if self.sort_col == col else False
        self.sort_col = col
        self.refresh_workspace()

    @staticmethod
    def is_history(t, today):
        d = parse_date(t["date"])
        return t["status"] == "Completed" and d is not None and d < today

    def in_scope(self, t, scope, today, now):
        d = parse_date(t["date"])
        if scope == "All":
            return not self.is_history(t, today)
        if scope == "Today":
            return d == today
        if scope == "Upcoming":
            return d is not None and d > today
        return is_overdue(t, now)

    def sort_key(self, t):
        c = self.sort_col
        if c == "when":
            return (t["date"], t["time"])
        if c == "priority":
            return PRIORITY_RANK.get(t["priority"], 9)
        if c == "status":
            return STATUSES.index(t["status"])
        return str(t.get(c, "")).lower()

    def when_text(self, t, today, clash):
        d = parse_date(t["date"])
        end = task_end(t)
        rng = f"{t['time']}–{end:%H:%M}" if end else t["time"]
        return f"{'! ' if t['id'] in clash else ''}{friendly_date(d, today)}  {rng}"

    def refresh_workspace(self):
        if not hasattr(self, "tree"):
            return
        now = datetime.now()
        today = now.date()
        query = self.ent_search.get_text().lower()
        clash = compute_conflicts(self.tasks)

        counts = {s: sum(1 for t in self.tasks if self.in_scope(t, s, today, now)) for s in self.scope_btns}
        self.style_scope_buttons(counts)

        scoped = [t for t in self.tasks if self.in_scope(t, self.scope, today, now)
                  and (self.prio_filter == "All" or t["priority"] == self.prio_filter)
                  and (not query or query in (t["title"] + " " + t["notes"] + " " + t["source"]).lower())]
        for key, lbl in self.stat_labels.items():
            lbl.config(text=str(len(scoped) if key == "All" else sum(1 for t in scoped if t["status"] == key)))
        for key, c in self.stat_cards.items():
            on = key == self.status_filter
            c.config(highlightbackground=self.p["accent"] if on else self.p["border"], highlightthickness=2 if on else 1)

        items = scoped if self.status_filter == "All" else [t for t in scoped if t["status"] == self.status_filter]
        items.sort(key=self.sort_key, reverse=self.sort_desc)

        selected = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        for t in items:
            title = ("↻ " if t["repeat"] != "None" else "") + t["title"]
            self.tree.insert("", "end", iid=t["id"], tags=(self.row_tag(t, now),), values=(
                "✓" if t["status"] == "Completed" else "○", self.when_text(t, today, clash), title,
                PRIORITY_ICON[t["priority"]], STATUS_ICON[t["status"]], t["source"], t["notes"].replace("\n", " ")))
        keep = [i for i in selected if self.tree.exists(i)]
        if keep:
            self.tree.selection_set(keep)

        for c, title in self.col_titles.items():
            if c != "done":
                arrow = (" ▼" if self.sort_desc else " ▲") if c == self.sort_col else ""
                self.tree.heading(c, text=title + arrow)

        if items:
            self.lbl_empty.place_forget()
        else:
            self.lbl_empty.place(relx=0.5, rely=0.5, anchor="center")

        today_tasks = [t for t in self.tasks if parse_date(t["date"]) == today]
        done = sum(1 for t in today_tasks if t["status"] == "Completed")
        self.pb_today["value"] = (done / len(today_tasks) * 100) if today_tasks else 0
        self.lbl_progress.config(text=f"Today:  {done} of {len(today_tasks)} done")
        self.update_next_up()

    def update_next_up(self):
        if not hasattr(self, "lbl_next"):
            return
        now = datetime.now()
        upcoming = [(task_dt(t), t) for t in self.tasks if t["status"] not in ("Completed", "On Hold") and task_dt(t) and task_dt(t) >= now]
        n_over = sum(1 for t in self.tasks if is_overdue(t, now))
        if upcoming:
            dt, t = min(upcoming, key=lambda x: x[0])
            text = f"Next up: {t['time']} · {t['title'][:70]}  ({human_delta(dt - now)})"
        else:
            text = "Nothing scheduled ahead — you're all clear."
        if n_over:
            text += f"   ·   {n_over} overdue"
        self.lbl_next.config(text=text)

    def selected_tasks(self, tree=None):
        tree = tree or self.tree
        by_id = {t["id"]: t for t in self.tasks}
        return [by_id[i] for i in tree.selection() if i in by_id]

    def on_tree_click(self, e):
        if self.tree.identify_region(e.x, e.y) == "cell" and self.tree.identify_column(e.x) == "#1":
            row = self.tree.identify_row(e.y)
            t = next((x for x in self.tasks if x["id"] == row), None)
            if t:
                self.set_task_status(t, "To Do" if t["status"] == "Completed" else "Completed")
                self.commit()
            return "break"

    def on_tree_right_click(self, e):
        row = self.tree.identify_row(e.y)
        if row and row not in self.tree.selection():
            self.tree.selection_set(row)
        if self.tree.selection():
            self.ctx.tk_popup(e.x_root, e.y_root)

    def show_more_menu(self, widget):
        p = self.p
        m = tk.Menu(self.root, tearoff=0, bg=p["card"], fg=p["text"], activebackground=p["accent"],
                    activeforeground=p["on_accent"], bd=0, font=self.F(10))
        m.add_command(label="Export all tasks to CSV…", command=self.export_csv)
        m.add_command(label="Clear completed tasks", command=self.clear_completed)
        m.add_command(label="Undo last delete  (Ctrl+Z)", command=self.undo_delete)
        m.tk_popup(widget.winfo_rootx(), widget.winfo_rooty() + widget.winfo_height())

    # ------------------------------------------------------ scheduling helpers
    def busy_blocks(self, day, ignore_id=None):
        out = []
        for t in self.tasks:
            if t["id"] == ignore_id or t["status"] in ("Completed", "On Hold") or parse_date(t["date"]) != day:
                continue
            s = to_min(t["time"])
            out.append((s, s + t["duration"]))
        return out

    def find_free_slot(self, day, dur, extra=(), ignore_id=None, max_days=7):
        ws = to_min(parse_time(self.settings["work_start"]) or "09:00")
        we = to_min(parse_time(self.settings["work_end"]) or "18:00")
        now = datetime.now()
        day = max(day, now.date())
        for k in range(max_days):
            d = day + timedelta(days=k)
            busy = self.busy_blocks(d, ignore_id) + [(s, e) for dd, s, e in extra if dd == d]
            cur = ws
            if d == now.date():
                cur = max(cur, ((now.hour * 60 + now.minute + 5 + 4) // 5) * 5)
            while cur + dur <= we:
                clash = [e for s, e in busy if cur < e and s < cur + dur]
                if not clash:
                    return d, from_min(cur)
                cur = ((max(clash) + 4) // 5) * 5
        return day, from_min(ws)

    def overlapping(self, day, start_min, dur, ignore_id=None):
        res = []
        for t in self.tasks:
            if t["id"] == ignore_id or t["status"] in ("Completed", "On Hold") or parse_date(t["date"]) != day:
                continue
            s = to_min(t["time"])
            if start_min < s + t["duration"] and s < start_min + dur:
                res.append(t)
        return res

    # ----------------------------------------------------------- task actions
    def quick_add(self):
        raw = self.ent_quick.get_text()
        if not raw:
            return
        local = parse_task_local(raw)
        self.ent_quick.clear()
        self.ent_quick.focus_set()
        if not self.has_ai():
            self.create_from_fill(local, note="   (add a Gemini key for smarter AI fill)")
            return
        self.set_status("AI is organising your task…", ms=15000)

        def done(res, err):
            if err or not res:
                self.create_from_fill(local, note="   (AI unavailable — filled offline)")
            else:
                self.create_from_fill(res, ai=True)

        self.ai_async(lambda: self.ai_parse_task(raw), done)

    def add_task(self, commit=True, **kw):
        t = normalize_task({
            "title": kw.get("title", ""), "date": kw.get("date", date.today().isoformat()),
            "time": kw.get("time", "09:00"), "duration": kw.get("duration", self.sget("default_duration", int, 30) or 30),
            "priority": kw.get("priority", self.settings["default_priority"]),
            "status": kw.get("status", self.settings["default_status"]), "source": kw.get("source", "Manual"),
            "notes": kw.get("notes", ""), "repeat": kw.get("repeat", "None")})
        self.tasks.append(t)
        if commit:
            self.commit()
        return t

    def next_occurrence(self, t):
        d = parse_date(t["date"])
        if not d or t["repeat"] == "None":
            return None
        if t["repeat"] == "Daily":
            nd = d + timedelta(days=1)
        elif t["repeat"] == "Weekly":
            nd = d + timedelta(days=7)
        else:
            nd = d + timedelta(days=1)
            while nd.weekday() >= 5:
                nd += timedelta(days=1)
        if any(x["title"] == t["title"] and x["date"] == nd.isoformat() and x["repeat"] == t["repeat"] for x in self.tasks):
            return None
        n = dict(t, id=uuid.uuid4().hex, date=nd.isoformat(), status="To Do", reminded=False, pre_reminded=False,
                 snooze_until="", last_alert="", completed_at="")
        return normalize_task(n)

    def set_task_status(self, t, status):
        prev = t["status"]
        t["status"] = status
        if status == "Completed" and prev != "Completed":
            t["completed_at"] = datetime.now().isoformat(timespec="seconds")
            nxt = self.next_occurrence(t)
            if nxt:
                self.tasks.append(nxt)
                self.set_status(f"Repeating task scheduled for {nxt['date']}")
        elif status != "Completed":
            t["completed_at"] = ""

    def reset_alerts(self, t):
        t["reminded"], t["pre_reminded"], t["snooze_until"], t["last_alert"] = False, False, "", ""

    def bulk_status(self, status):
        sel = self.selected_tasks()
        if not sel:
            self.set_status("Select one or more tasks first.")
            return
        for t in sel:
            self.set_task_status(t, status)
        self.commit()

    def move_to_tomorrow(self):
        for t in self.selected_tasks():
            d = parse_date(t["date"]) or date.today()
            t["date"] = (max(d, date.today()) + timedelta(days=1)).isoformat()
            self.reset_alerts(t)
        self.commit()

    def move_to_free_slot(self):
        for t in self.selected_tasks():
            d, tm = self.find_free_slot(date.today(), t["duration"], ignore_id=t["id"])
            t["date"], t["time"] = d.isoformat(), tm
            self.reset_alerts(t)
        self.commit()
        self.set_status("Moved to the next free slot.")

    def duplicate_selected(self):
        for t in self.selected_tasks():
            c = dict(t, id=uuid.uuid4().hex, status="To Do", title=t["title"] + " (copy)")
            c = normalize_task(c)
            self.reset_alerts(c)
            c["completed_at"] = ""
            self.tasks.append(c)
        self.commit()

    def delete_tasks(self, sel, tree_label="task(s)"):
        ids = {t["id"] for t in sel}
        self.undo_stack.append([dict(t) for t in sel])
        self.tasks = [t for t in self.tasks if t["id"] not in ids]
        self.commit()
        self.set_status(f"Deleted {len(sel)} {tree_label} — press Ctrl+Z to undo")

    def delete_selected(self):
        sel = self.selected_tasks()
        if not sel:
            return
        if len(sel) > 1 and not messagebox.askyesno("Delete tasks", f"Delete {len(sel)} selected tasks?", parent=self.root):
            return
        self.delete_tasks(sel)

    def undo_delete(self):
        if not self.undo_stack:
            self.set_status("Nothing to undo.")
            return
        self.tasks.extend(self.undo_stack.pop())
        self.commit()
        self.set_status("Restored deleted task(s).")

    def clear_completed(self):
        today = date.today()
        done = [t for t in self.tasks if t["status"] == "Completed" and not self.is_history(t, today)]
        if not done:
            self.set_status("No completed tasks to clear (older ones are kept in History).")
            return
        if messagebox.askyesno("Clear completed", f"Remove {len(done)} completed task(s)?", parent=self.root):
            self.delete_tasks(done)

    def export_csv(self):
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".csv", initialfile="dayflow_tasks.csv",
                                            filetypes=[("CSV file", "*.csv")])
        if not path:
            return
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["Date", "Time", "Duration (min)", "Task", "Priority", "Status", "Source", "Repeat", "Notes"])
                for t in sorted(self.tasks, key=lambda x: (x["date"], x["time"])):
                    w.writerow([t["date"], t["time"], t["duration"], t["title"], t["priority"], t["status"],
                                t["source"], t["repeat"], t["notes"]])
            self.set_status(f"Exported {len(self.tasks)} tasks to {path}")
        except OSError as e:
            messagebox.showerror("Export failed", str(e), parent=self.root)

    def edit_selected(self):
        sel = self.selected_tasks()
        if sel:
            self.open_task_dialog(sel[0])

    # ------------------------------------------------------------ AI smart fill
    def has_ai(self):
        return bool(self.settings.get("gemini_api_key", "").strip())

    def ai_async(self, work, done):
        """Run `work` in a thread; call done(result, error) on the UI thread."""
        def run():
            try:
                res, err = work(), None
            except Exception as e:  # noqa: BLE001
                res, err = None, e
            self.ui(done, res, err)
        threading.Thread(target=run, daemon=True).start()

    def clean_fill(self, d, original=""):
        """Validate/normalise a task description coming from the AI or the offline parser."""
        now = datetime.now()
        title = str(d.get("title") or original or "").strip()[:200] or "New task"
        day = parse_date(d.get("date")) or now.date()
        try:
            dur = int(float(d.get("duration")))
        except (TypeError, ValueError):
            dur = 0
        dur = max(5, min(480, dur)) if dur else (self.sget("default_duration", int, 30) or 30)
        return {
            "title": title, "date": day.isoformat(), "time": parse_time(d.get("time")), "duration": dur,
            "priority": d.get("priority") if d.get("priority") in PRIORITIES else "Medium",
            "repeat": d.get("repeat") if d.get("repeat") in REPEATS else "None",
            "notes": str(d.get("notes") or "").strip()[:600]}

    def ai_parse_task(self, text):
        client, types = self.gemini()
        now = datetime.now()
        prompt = (
            f"Today is {now:%A %Y-%m-%d} and the time is {now:%H:%M}. Turn the user's words into ONE work task. "
            "Return ONLY a JSON object with keys: "
            "title (short, imperative, typos fixed, no date/time words), "
            "date (YYYY-MM-DD; today if not stated), time (HH:MM 24h, or null if not stated), "
            "duration (minutes; estimate sensibly if not stated), priority (High, Medium or Low), "
            "repeat (None, Daily, Weekdays or Weekly), "
            "notes (one short helpful line or mini-checklist, may be empty).\n\nUser text: " + text)
        r = client.models.generate_content(model=self.model(), contents=prompt,
                                           config=types.GenerateContentConfig(response_mime_type="application/json"))
        data = parse_json_loose(r.text or "{}")
        if isinstance(data, list):
            data = data[0] if data else {}
        if not isinstance(data, dict):
            raise RuntimeError("AI returned an unexpected answer")
        return self.clean_fill(data, text)

    def local_suggestions(self):
        now = datetime.now()
        open_titles = {t["title"].lower() for t in self.tasks if t["status"] != "Completed"}
        out = []
        n_over = sum(1 for t in self.tasks if is_overdue(t, now))
        if n_over:
            out.append({"title": f"Review {n_over} overdue task{'s' if n_over != 1 else ''}", "priority": "High",
                        "duration": 15, "notes": "Reschedule, delegate or close anything that is stuck."})
        if now.hour >= 15:
            out.append({"title": "Plan tomorrow's priorities", "priority": "Medium", "duration": 15,
                        "notes": "Pick the top 3 outcomes for tomorrow."})
        if now.weekday() == 4:
            out.append({"title": "Weekly review & wrap-up", "priority": "Medium", "duration": 30,
                        "notes": "What got done, what slipped, what's next week?"})
        cutoff = (now.date() - timedelta(days=3)).isoformat()
        for t in sorted(self.tasks, key=lambda x: x["date"], reverse=True):
            if t["status"] == "Completed" and t["date"] >= cutoff and not t["title"].lower().startswith("follow up"):
                out.append({"title": f"Follow up: {t['title'][:40]}", "priority": "Low", "duration": 15, "notes": ""})
                break
        out += [
            {"title": "Check & reply to emails", "priority": "Medium", "duration": 30, "notes": ""},
            {"title": "Focus block — deep work", "priority": "High", "duration": 90, "notes": "Notifications off."},
            {"title": "Short break / walk", "priority": "Low", "duration": 10, "notes": ""},
        ]
        return [o for o in out if o["title"].lower() not in open_titles][:5]

    def ai_suggest(self, tasks):
        client, types = self.gemini()
        now = datetime.now()
        horizon = now.date() + timedelta(days=3)
        open_ = [t for t in tasks if t["status"] not in ("Completed",) and (parse_date(t["date"]) or now.date()) <= horizon]
        recent = [t for t in tasks if t["status"] == "Completed" and (parse_date(t["date"]) or now.date()) >= now.date() - timedelta(days=3)]
        fmt = lambda t: f"- {t['date']} {t['time']} | {t['priority']} | {t['title']}"  # noqa: E731
        prompt = (
            f"Today is {now:%A %Y-%m-%d}, time {now:%H:%M}. You help someone plan their work day. "
            "Based on their schedule, suggest 5 NEW useful tasks they may be forgetting: follow-ups, preparation, reviews, "
            "admin, or a break. Do not repeat tasks already listed. Return ONLY a JSON array of objects with keys: "
            "title (short, imperative), priority (High/Medium/Low), duration (minutes), notes (one short line).\n\n"
            "OPEN TASKS:\n" + ("\n".join(fmt(t) for t in open_[:25]) or "(none)") +
            "\n\nRECENTLY COMPLETED:\n" + ("\n".join(fmt(t) for t in recent[:15]) or "(none)"))
        r = client.models.generate_content(model=self.model(), contents=prompt,
                                           config=types.GenerateContentConfig(response_mime_type="application/json"))
        data = parse_json_loose(r.text or "[]")
        if isinstance(data, dict):
            data = data.get("tasks") or data.get("suggestions") or []
        return [{k: it.get(k) for k in ("title", "priority", "duration", "notes")} for it in data
                if isinstance(it, dict) and str(it.get("title") or "").strip()][:5]

    def create_from_fill(self, d, ai=False, note=""):
        d = self.clean_fill(d)
        day, tm = parse_date(d["date"]) or date.today(), d["time"]
        if not tm:
            day, tm = self.find_free_slot(day, d["duration"])
        self.add_task(title=d["title"], date=day.isoformat(), time=tm, duration=d["duration"],
                      priority=d["priority"], repeat=d["repeat"], notes=d["notes"],
                      source="Manual")
        self.set_status(f"Added “{d['title']}” — {friendly_date(day, date.today())} at {tm}{note}")

    # ------------------------------------------------------------- task dialog
    def center_on_root(self, win):
        win.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - win.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - win.winfo_reqheight()) // 3
        win.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def choice_buttons(self, parent, values, var, color_fn):
        """A row of coloured toggle buttons bound to a StringVar."""
        p = self.p
        btns = {}

        def paint(*_):
            for v, b in btns.items():
                on = var.get() == v
                col = color_fn(v)
                b.config(bg=col if on else p["card_alt"], fg="#FFFFFF" if on else p["muted"],
                         activebackground=col, activeforeground="#FFFFFF")

        for v in values:
            b = tk.Button(parent, text=v, relief="flat", bd=0, cursor="hand2", font=self.F(9, True), padx=12, pady=7,
                          highlightthickness=0, command=lambda v=v: var.set(v))
            b.pack(side="left", padx=(0, 6))
            btns[v] = b
            b.bind("<Enter>", lambda e, v=v: self.tween_bg(b, blend(p["card_alt"], p["accent"], 0.30)))
            b.bind("<Leave>", lambda e, v=v: self.tween_bg(
                b, color_fn(v) if var.get() == v else p["card_alt"]))
        var.trace_add("write", paint)
        paint()

    def open_task_dialog(self, task=None):
        p = self.p
        dlg = tk.Toplevel(self.root)
        dlg.title("Edit task" if task else "New task")
        dlg.configure(bg=p["bg"])
        dlg.transient(self.root)
        dlg.resizable(False, False)
        box = self.card(dlg)
        box.pack(padx=18, pady=18)
        today = date.today()
        dflt_dur = self.sget("default_duration", int, 30) or 30
        dur_vals = [dur_label(d) for d in sorted(set(DURATIONS + [task["duration"] if task else dflt_dur]))]
        if task:
            init_day, init_time = task["date"], task["time"]
        else:
            d0, init_time = self.find_free_slot(today, dflt_dur)
            init_day = d0.isoformat()
        v = {
            "title": tk.StringVar(value=task["title"] if task else ""),
            "date": tk.StringVar(value=init_day),
            "time": tk.StringVar(value=init_time),
            "duration": tk.StringVar(value=dur_label(task["duration"] if task else dflt_dur)),
            "priority": tk.StringVar(value=task["priority"] if task else self.settings["default_priority"]),
            "status": tk.StringVar(value=task["status"] if task else self.settings["default_status"]),
            "repeat": tk.StringVar(value=task["repeat"] if task else "None"),
        }
        anim = {}  # per-field typing animation tokens

        # ------------------------------------------------ AI smart-fill panel
        aip = tk.Frame(box, bg=p["accent_soft"], padx=24, pady=14)
        aip.pack(fill="x")
        hr = tk.Frame(aip, bg=p["accent_soft"])
        hr.pack(fill="x")
        self.icon_label(hr, "bolt", fg=p["accent_text"], size=10, bg=p["accent_soft"]).pack(side="left")
        tk.Label(hr, text="  AI SMART FILL", bg=p["accent_soft"], fg=p["accent_text"], font=self.F(9, True)).pack(side="left")
        lbl_ai = tk.Label(hr, bg=p["accent_soft"], fg=p["muted"], font=self.F(8),
                          text="Powered by Gemini" if self.has_ai() else "Offline mode — add a Gemini key in Settings for smarter results")
        lbl_ai.pack(side="right")
        er = tk.Frame(aip, bg=p["accent_soft"])
        er.pack(fill="x", pady=(8, 0))
        e_ai = self.entry(er, width=64, placeholder="Describe it in your own words — e.g. “send budget to Priya friday 11am, 1 hour, urgent”"
                          if not task else "Tell AI what to change — e.g. “move to tomorrow morning, make it high priority”")
        e_ai.pack(side="left", fill="x", expand=True, ipady=8)
        btn_fill = self.button(er, "Fill with AI", lambda: smart_fill(), "primary", px=18, py=8)
        btn_fill.pack(side="left", padx=(8, 0))
        chips_row = tk.Frame(aip, bg=p["accent_soft"], height=46)
        if not task:
            chips_row.pack(fill="x", pady=(10, 0))
            chips_row.pack_propagate(False)  # late AI chips must never resize the dialog

        body = tk.Frame(box, bg=p["card"], padx=24, pady=16)
        body.pack()

        def lab(text, r, c=0):
            tk.Label(body, text=text.upper(), bg=p["card"], fg=p["muted"], font=self.F(8, True)).grid(
                row=r, column=c, sticky="w", pady=(12, 4), padx=(0, 14))

        lab("Task title", 0)
        e_title = self.entry(body, width=70, textvariable=v["title"])
        e_title.grid(row=1, column=0, columnspan=4, sticky="ew", ipady=7)

        lab("Date (YYYY-MM-DD)", 2)
        lab("Start time", 2, 1)
        lab("Duration", 2, 2)
        e_date = self.entry(body, width=15, textvariable=v["date"])
        e_date.grid(row=3, column=0, sticky="w", ipady=6)
        e_time = self.entry(body, width=8, textvariable=v["time"])
        e_time.grid(row=3, column=1, sticky="w", ipady=6)
        cmb_dur = self.combo(body, dur_vals, 11, v["duration"])
        cmb_dur.grid(row=3, column=2, sticky="w")
        quick = tk.Frame(body, bg=p["card"])
        quick.grid(row=4, column=0, columnspan=4, sticky="w", pady=(8, 0))
        for text, days in (("Today", 0), ("Tomorrow", 1), ("Next week", 7)):
            self.button(quick, text, lambda d=days: v["date"].set((today + timedelta(days=d)).isoformat()),
                        "secondary", px=10, py=5, size=8).pack(side="left", padx=(0, 6))

        def free_slot():
            d = parse_date(v["date"].get()) or today
            nd, tm = self.find_free_slot(d, label_to_min(v["duration"].get()), ignore_id=task["id"] if task else None)
            v["date"].set(nd.isoformat())
            v["time"].set(tm)

        self.button(quick, "Find free slot", free_slot, "primary", px=10, py=5, size=8).pack(side="left", padx=(8, 0))

        lab("Status", 5)
        sr = tk.Frame(body, bg=p["card"])
        sr.grid(row=6, column=0, columnspan=4, sticky="w")
        self.choice_buttons(sr, STATUSES, v["status"], self.status_color)
        lab("Priority", 7)
        pr = tk.Frame(body, bg=p["card"])
        pr.grid(row=8, column=0, columnspan=2, sticky="w")
        self.choice_buttons(pr, PRIORITIES, v["priority"], self.priority_color)
        lab("Repeat", 7, 2)
        self.combo(body, REPEATS, 12, v["repeat"]).grid(row=8, column=2, sticky="w")

        lab("Notes", 9)
        notes = tk.Text(body, height=4, width=70, bg=p["input"], fg=p["text"], insertbackground=p["text"], relief="flat",
                        font=self.F(10), highlightthickness=1, highlightbackground=p["border"],
                        highlightcolor=p["accent"], padx=8, pady=6, wrap="word")
        notes.grid(row=10, column=0, columnspan=4, sticky="ew")
        if task:
            notes.insert("1.0", task["notes"])

        btns = tk.Frame(body, bg=p["card"])
        btns.grid(row=11, column=0, columnspan=4, sticky="e", pady=(20, 0))

        # ------------------------------------------------ AI helpers (typing effect)
        def alive():
            try:
                return dlg.winfo_exists()
            except tk.TclError:
                return False

        def type_text(field, setter, text, step=2, delay=14):
            anim[field] = anim.get(field, 0) + 1
            tok = anim[field]

            def tick(i):
                if tok != anim[field] or not alive():
                    return
                setter(text[:i])
                if i < len(text):
                    dlg.after(delay, tick, min(i + step, len(text)))
            tick(0)

        def set_notes(txt):
            notes.delete("1.0", "end")
            notes.insert("1.0", txt)

        def ensure_dur(m):
            lbl = dur_label(m)
            if lbl not in dur_vals:
                dur_vals.append(lbl)
                dur_vals.sort(key=label_to_min)
                cmb_dur.config(values=dur_vals)
            return lbl

        def apply_fill(d):
            d = self.clean_fill(d)
            v["duration"].set(ensure_dur(d["duration"]))
            day, tm = parse_date(d["date"]) or today, d["time"]
            if not tm:
                day, tm = self.find_free_slot(day, d["duration"], ignore_id=task["id"] if task else None)
            v["date"].set(day.isoformat())
            v["time"].set(tm)
            v["priority"].set(d["priority"])
            v["repeat"].set(d["repeat"])
            type_text("title", v["title"].set, d["title"])
            if d["notes"]:
                type_text("notes", set_notes, d["notes"], step=3, delay=10)

        def smart_fill():
            text = e_ai.get_text() or v["title"].get().strip()
            if not text:
                lbl_ai.config(text="Type a few words first, then press Fill.", fg=p["warning"])
                e_ai.focus_set()
                return
            local = parse_task_local(text)
            if not self.has_ai():
                apply_fill(local)
                lbl_ai.config(text="✓ Filled offline — add a Gemini key in Settings for smarter results", fg=p["success"])
                return
            lbl_ai.config(text="AI is thinking…", fg=p["accent_text"])
            btn_fill.config(state="disabled")

            def done(res, err):
                if not alive():
                    return
                btn_fill.config(state="normal")
                if err or not res:
                    apply_fill(local)
                    lbl_ai.config(text="AI unavailable — filled offline instead. Check your key in Settings.", fg=p["warning"])
                else:
                    apply_fill(res)
                    lbl_ai.config(text="✓ Filled by AI — review it, then Save", fg=p["success"])

            self.ai_async(lambda: self.ai_parse_task(text), done)

        e_ai.bind("<Return>", lambda e: smart_fill())

        def render_chips(items, ai=False, loading=False):
            if not alive():
                return
            for w in chips_row.winfo_children():
                w.destroy()
            tk.Label(chips_row, text="AI IDEAS" if ai else "IDEAS", bg=p["accent_soft"], fg=p["accent_text"],
                     font=self.F(8, True)).pack(side="left", padx=(0, 10))
            if loading:
                tk.Label(chips_row, text="thinking of more…", bg=p["accent_soft"], fg=p["muted"], font=self.F(8)).pack(side="right")
            for it in items[:3]:
                t = it["title"]
                b = tk.Button(chips_row, text="+ " + (t if len(t) <= 26 else t[:25] + "…"), relief="flat", bd=0, cursor="hand2",
                              bg=p["card"], fg=p["text"], activebackground=p["accent"], activeforeground=p["on_accent"],
                              font=self.F(9, True), padx=10, pady=5, highlightthickness=0,
                              command=lambda it=it: (apply_fill(it), lbl_ai.config(text="✓ Suggestion applied — edit if needed, then Save", fg=p["success"])))
                b.pack(side="left", padx=(0, 6))

        if not task:
            render_chips(self.local_suggestions(), loading=self.has_ai())
            if self.has_ai():
                snap = [dict(t) for t in self.tasks]

                def got(res, err):
                    if res:
                        render_chips(res, ai=True)
                    else:
                        render_chips(self.local_suggestions())

                self.ai_async(lambda: self.ai_suggest(snap), got)

        # ------------------------------------------------ save
        def save():
            title = v["title"].get().strip()
            d, tm = parse_date(v["date"].get()), parse_time(v["time"].get())
            if not title:
                messagebox.showwarning("Missing title", "Please enter a task title (or use AI Smart Fill above).", parent=dlg)
                return
            if not d:
                messagebox.showwarning("Invalid date", "Use the format YYYY-MM-DD, e.g. 2026-12-31.", parent=dlg)
                return
            if not tm:
                messagebox.showwarning("Invalid time", "Use 24-hour format HH:MM, e.g. 14:30.", parent=dlg)
                return
            dur = label_to_min(v["duration"].get())
            if v["status"].get() not in ("Completed", "On Hold"):
                clashes = self.overlapping(d, to_min(tm), dur, task["id"] if task else None)
                if clashes:
                    c = clashes[0]
                    if not messagebox.askyesno(
                            "Time clash", f"This overlaps with “{c['title']}” ({c['time']}–{from_min(to_min(c['time']) + c['duration'])}).\n\n"
                                          "Save anyway?  (Choose No, then use ‘Find free slot’.)", parent=dlg):
                        return
            fields = dict(title=title, date=d.isoformat(), time=tm, duration=dur, priority=v["priority"].get(),
                          repeat=v["repeat"].get(), notes=notes.get("1.0", "end").strip())
            if task:
                if (task["date"], task["time"]) != (fields["date"], fields["time"]) or task["status"] == "Completed":
                    self.reset_alerts(task)
                task.update(fields)
                self.set_task_status(task, v["status"].get())
                self.commit()
            else:
                t = self.add_task(**fields)
                if v["status"].get() != t["status"]:
                    self.set_task_status(t, v["status"].get())
                    self.commit()
            dlg.destroy()

        self.button(btns, "Cancel", dlg.destroy, "secondary", px=18, py=8).pack(side="left", padx=(0, 8))
        self.button(btns, "Save task", save, "primary", px=22, py=8).pack(side="left")
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        dlg.bind("<Control-Return>", lambda e: save())
        e_title.bind("<Return>", lambda e: save())
        self.center_on_root(dlg)
        dlg.grab_set()
        (e_ai if not task else e_title).focus_set()

        def freeze_size():
            if not alive():
                return
            try:
                dlg.geometry(f"{dlg.winfo_width()}x{dlg.winfo_height()}")
            except tk.TclError:
                pass
        dlg.after(80, freeze_size)
        self.style_titlebar(dlg, self.theme_name != "Light", p["bar"])

    # ------------------------------------------------------------ history view
    def build_history_view(self):
        p = self.p
        f = tk.Frame(self.content, bg=p["bg"])
        self.lbl_hist_sub, hr = self.page_header(f, "History", "Everything from previous days — completed and missed tasks.")
        self.button(hr, "Export CSV", self.export_csv, "secondary", py=8).pack(side="right")

        cards = tk.Frame(f, bg=p["bg"], padx=30)
        cards.pack(fill="x")
        self.hist_labels = {}
        for i, (key, text, color) in enumerate((("total", "Past tasks", p["accent_text"]), ("done", "Completed", p["success"]),
                                                ("missed", "Missed", p["danger"]), ("rate", "Completion rate", p["info"]))):
            v, _ = self.stat_card(cards, i, key, text, color)
            self.hist_labels[key] = v

        tb = tk.Frame(f, bg=p["bg"], padx=30, pady=14)
        tb.pack(fill="x")
        seg = tk.Frame(tb, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])
        seg.pack(side="left")
        self.hist_btns = {}
        for name in ("All past", "Completed", "Missed"):
            b = tk.Button(seg, text=name, relief="flat", bd=0, cursor="hand2", font=self.F(9, True), padx=14, pady=6,
                          highlightthickness=0, command=lambda n=name: self.set_hist_scope(n))
            b.pack(side="left", padx=2, pady=2)
            self.hist_btns[name] = b
            self.bind_pill_hover(b, lambda n=name: n == self.hist_scope)
        self.var_range = tk.StringVar(value=self.hist_range)
        rc = self.combo(tb, ["Last 7 days", "Last 30 days", "Last 90 days", "All time"], 14, self.var_range)
        rc.pack(side="left", padx=14)
        rc.bind("<<ComboboxSelected>>", lambda e: (setattr(self, "hist_range", self.var_range.get()), self.refresh_history()))
        self.ent_hsearch = self.entry(tb, width=30, placeholder="Search history…")
        self.ent_hsearch.pack(side="right", ipady=6)
        self.ent_hsearch.bind("<KeyRelease>", lambda e: self.refresh_history())

        ab = tk.Frame(f, bg=p["bg"], padx=30)
        ab.pack(fill="x", pady=(0, 10))
        self.button(ab, "Restore to today", self.restore_history, "primary", py=8).pack(side="left")
        self.button(ab, "Delete selected", self.delete_history_selected, "danger", py=8).pack(side="left", padx=8)
        self.button(ab, "Select all", self.select_all_tasks, "secondary", py=8).pack(side="left", padx=3)
        self.button(ab, "Clear selection", self.clear_task_selection, "secondary", py=8).pack(side="left", padx=3)
        tk.Label(ab, text="Tip: restoring puts the task back on Today in the next free slot.", bg=p["bg"], fg=p["muted"],
                 font=self.F(9)).pack(side="left", padx=10)

        wrap = tk.Frame(f, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])
        wrap.pack(fill="both", expand=True, padx=30, pady=(0, 18))
        cols = ("when", "title", "priority", "status", "source", "notes")
        self.htree = ttk.Treeview(wrap, style="Day.Treeview", columns=cols, show="headings", selectmode="extended")
        for c, t, w, st in (("when", "DATE", 215, False), ("title", "TASK", 420, True), ("priority", "PRIORITY", 105, False),
                            ("status", "RESULT", 130, False), ("source", "SOURCE", 90, False), ("notes", "NOTES", 260, True)):
            self.htree.heading(c, text=t, anchor="w")
            self.htree.column(c, width=w, minwidth=60, anchor="w", stretch=st)
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.htree.yview)
        self.htree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self.htree.pack(side="left", fill="both", expand=True)
        self.style_tree_tags(self.htree)
        self.htree.bind("<Double-1>", lambda e: self.restore_history())
        self.htree.bind("<Delete>", lambda e: self.delete_history_selected())
        self.lbl_hempty = tk.Label(wrap, text="No past tasks in this range yet.", bg=p["card"], fg=p["muted"], font=self.F(11))
        return f

    def set_hist_scope(self, name):
        self.hist_scope = name
        self.refresh_history()

    def refresh_history(self):
        if not hasattr(self, "htree"):
            return
        p = self.p
        now = datetime.now()
        today = now.date()
        days = {"Last 7 days": 7, "Last 30 days": 30, "Last 90 days": 90}.get(self.hist_range)
        query = self.ent_hsearch.get_text().lower()
        past = [t for t in self.tasks if (parse_date(t["date"]) or today) < today
                and (days is None or (today - parse_date(t["date"])).days <= days)]
        done = [t for t in past if t["status"] == "Completed"]
        missed = [t for t in past if t["status"] != "Completed"]
        for k, val in (("total", len(past)), ("done", len(done)), ("missed", len(missed)),
                       ("rate", f"{round(len(done) / len(past) * 100)}%" if past else "—")):
            self.hist_labels[k].config(text=str(val))
        for name, b in self.hist_btns.items():
            on = name == self.hist_scope
            b.config(text=name, bg=p["accent"] if on else p["card"], fg=p["on_accent"] if on else p["muted"],
                     activebackground=p["accent_hover"], activeforeground=p["on_accent"])
        shown = {"All past": past, "Completed": done, "Missed": missed}[self.hist_scope]
        shown = [t for t in shown if not query or query in (t["title"] + " " + t["notes"] + " " + t["source"]).lower()]
        shown.sort(key=lambda t: (t["date"], t["time"]), reverse=True)
        sel = set(self.htree.selection())
        self.htree.delete(*self.htree.get_children())
        for t in shown:
            ok = t["status"] == "Completed"
            d = parse_date(t["date"])
            self.htree.insert("", "end", iid=t["id"], tags=("done" if ok else "over",), values=(
                f"{friendly_date(d, today)}  {t['time']}", t["title"], PRIORITY_ICON[t["priority"]],
                "✓ Completed" if ok else "✗ Missed", t["source"], t["notes"].replace("\n", " ")))
        keep = [i for i in sel if self.htree.exists(i)]
        if keep:
            self.htree.selection_set(keep)
        if shown:
            self.lbl_hempty.place_forget()
        else:
            self.lbl_hempty.place(relx=0.5, rely=0.5, anchor="center")

    def restore_history(self):
        sel = self.selected_tasks(self.htree)
        if not sel:
            self.set_status("Select a past task first.")
            return
        for t in sel:
            d, tm = self.find_free_slot(date.today(), t["duration"], ignore_id=t["id"])
            t["date"], t["time"] = d.isoformat(), tm
            t["status"], t["completed_at"] = "To Do", ""
            self.reset_alerts(t)
        self.commit()
        self.set_status(f"Restored {len(sel)} task(s) to your schedule.")

    def delete_history_selected(self):
        sel = self.selected_tasks(self.htree)
        if sel:
            self.delete_tasks(sel)

    # ------------------------------------------------------------------ AI view
    def build_ai_view(self):
        p = self.p
        f = tk.Frame(self.content, bg=p["bg"])
        _, hr = self.page_header(f, "AI Assistant", "Gemini reads your new emails, finds the work in them and schedules it for you.")
        self.job_buttons = []
        b = self.button(hr, "Scan all inboxes now", self.start_scan_all, "primary", px=18, py=9, size=10)
        b.pack()
        self.job_buttons.append(b)

        self.setup_card = self.card(f)
        self.setup_card.pack(fill="x", padx=30, pady=(0, 14))

        row = tk.Frame(f, bg=p["bg"], padx=30)
        row.pack(fill="x")
        for i in range(3):
            row.grid_columnconfigure(i, weight=1, uniform="c")
        self.conn = {}
        for i, (key, badge, title, desc) in enumerate((
                ("gmail", ("mail", None), "Gmail", "Read-only access to your inbox"),
                ("outlook", (None, "O"), "Outlook / Microsoft 365", "Read-only access via Microsoft Graph"))):
            c = self.card(row)
            c.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 12, 0))
            inner = tk.Frame(c, bg=p["card"], padx=18, pady=16)
            inner.pack(fill="both", expand=True)
            head = tk.Frame(inner, bg=p["card"])
            head.pack(anchor="w", fill="x")
            glyph, letter = badge
            tile_color = p["info"] if key == "gmail" else p["accent"]
            self.icon_tile(head, tile_color, glyph=glyph, letter=letter, size=10, tile=24).pack(side="left")
            tk.Label(head, text=title, bg=p["card"], fg=p["text"], font=self.F(12, True)).pack(side="left", padx=(9, 0))
            tk.Label(inner, text=desc, bg=p["card"], fg=p["muted"], font=self.F(9)).pack(anchor="w", pady=(6, 10))
            st = tk.Label(inner, text="", bg=p["card"], font=self.F(10, True))
            st.pack(anchor="w")
            last = tk.Label(inner, text="", bg=p["card"], fg=p["muted"], font=self.F(9))
            last.pack(anchor="w", pady=(2, 12))
            br = tk.Frame(inner, bg=p["card"])
            br.pack(anchor="w")
            scan = self.button(br, f"Scan {title.split()[0]}", lambda k=key: self.start_scan(k), "secondary", py=8)
            scan.pack(side="left")
            disc = self.button(br, "Disconnect", lambda k=key: self.disconnect(k), "ghost", py=8)
            disc.pack(side="left", padx=(8, 0))
            self.conn[key] = {"status": st, "last": last, "disc": disc}
            self.job_buttons.append(scan)

        c = self.card(row)
        c.grid(row=0, column=2, sticky="nsew", padx=(12, 0))
        inner = tk.Frame(c, bg=p["card"], padx=18, pady=16)
        inner.pack(fill="both", expand=True)
        head = tk.Frame(inner, bg=p["card"])
        head.pack(anchor="w", fill="x")
        self.icon_tile(head, p["success"], glyph="bolt", size=10, tile=24).pack(side="left")
        tk.Label(head, text="Gemini Daily Plan", bg=p["card"], fg=p["text"], font=self.F(12, True)).pack(side="left", padx=(9, 0))
        tk.Label(inner, text="A short, prioritised plan for today", bg=p["card"], fg=p["muted"], font=self.F(9)).pack(anchor="w", pady=(6, 10))
        self.lbl_gemini = tk.Label(inner, text="", bg=p["card"], font=self.F(10, True))
        self.lbl_gemini.pack(anchor="w")
        tk.Label(inner, text="", bg=p["card"]).pack(pady=3)
        br = tk.Frame(inner, bg=p["card"])
        br.pack(anchor="w")
        b1 = self.button(br, "Generate plan", self.start_plan, "secondary", py=8)
        b1.pack(side="left")
        b2 = self.button(br, "Test key", self.start_gemini_test, "ghost", py=8)
        b2.pack(side="left", padx=(8, 0))
        self.job_buttons += [b1, b2]

        logc = self.card(f)
        logc.pack(fill="both", expand=True, padx=30, pady=(14, 18))
        head = tk.Frame(logc, bg=p["card"], padx=18, pady=10)
        head.pack(fill="x")
        tk.Label(head, text="ACTIVITY", bg=p["card"], fg=p["muted"], font=self.F(8, True)).pack(side="left")
        self.button(head, "Clear", self.clear_log, "ghost", px=8, py=2, size=8).pack(side="right")
        self.btn_cancel = self.button(head, "Cancel", self.cancel_job, "danger", px=10, py=2, size=8)
        self.progress = ttk.Progressbar(head, style="Busy.Horizontal.TProgressbar", mode="indeterminate", length=160)
        body = tk.Frame(logc, bg=p["card"])
        body.pack(fill="both", expand=True, padx=2, pady=(0, 2))
        self.txt_log = tk.Text(body, bg=p["input"], fg=p["text"], relief="flat", font=self.F(10), padx=16, pady=12,
                               wrap="word", state="disabled", highlightthickness=0, cursor="arrow", spacing3=4)
        sb = ttk.Scrollbar(body, orient="vertical", command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(side="left", fill="both", expand=True)
        for tag, color, font in (("muted", p["muted"], self.F(10)), ("ok", p["success"], self.F(10, True)),
                                 ("err", p["danger"], self.F(10, True)), ("head", p["accent_text"], self.F(10, True)),
                                 ("plan", p["text"], self.F(10)), ("plain", p["text"], self.F(10))):
            self.txt_log.tag_configure(tag, foreground=color, font=font)
        self.txt_log.tag_configure("time", foreground=p["muted"], font=(self.mono, 9))
        if not self.log_buffer:
            self.log_buffer.append((datetime.now().strftime("%H:%M"),
                                    "Ready. Connect an inbox above — new emails are then turned into scheduled tasks automatically.", "muted"))
        return f

    def refresh_ai_status(self):
        p = self.p
        s = self.settings
        for key, cfg in (("gmail", bool(s["google_client_id"] and s["google_client_secret"])),
                         ("outlook", bool(s["microsoft_client_id"]))):
            w = self.conn[key]
            if not cfg:
                w["status"].config(text="● Setup required — see Settings", fg=p["danger"])
            elif self.tokens.connected(key):
                w["status"].config(text="● Connected", fg=p["success"])
            else:
                w["status"].config(text="● Not connected — click Scan to sign in", fg=p["warning"])
            last = self.state["last_scan"].get(key)
            w["last"].config(text=f"Last scan: {last}" if last else "Never scanned")
            w["disc"].config(state="normal" if self.tokens.connected(key) else "disabled")
        if s["gemini_api_key"]:
            self.lbl_gemini.config(text=f"● Key saved ({s['gemini_model']})", fg=p["success"])
        else:
            self.lbl_gemini.config(text="● API key missing — see Settings", fg=p["danger"])

        for w in self.setup_card.winfo_children():
            w.destroy()
        inner = tk.Frame(self.setup_card, bg=p["card"], padx=18, pady=12)
        inner.pack(fill="x")
        mins = self.sget("auto_scan_minutes", int, 0)
        auto_txt = ("Auto-add: every %d min" % mins if mins > 0 else "Auto-scan: off") + \
                   ("" if s["email_mode"] == "Automatically" else " (review first)")
        steps = [("Gemini key", bool(s["gemini_api_key"])),
                 ("Inbox connected", self.tokens.connected("gmail") or self.tokens.connected("outlook")),
                 (auto_txt, mins > 0)]
        tk.Label(inner, text="SETUP", bg=p["card"], fg=p["muted"], font=self.F(8, True)).pack(side="left", padx=(0, 18))
        for text, ok in steps:
            tk.Label(inner, text=("✓  " if ok else "○  ") + text, bg=p["card"], fg=p["success"] if ok else p["warning"],
                     font=self.F(10, True)).pack(side="left", padx=(0, 26))
        if not all(ok for _, ok in steps):
            self.button(inner, "Open Settings", lambda: self.show_view("settings"), "secondary", px=12, py=5, size=8).pack(side="right")

    def log(self, msg, tag=""):
        stamp = datetime.now().strftime("%H:%M")
        self.log_buffer.append((stamp, msg, tag))
        del self.log_buffer[:-300]
        self._write_log(stamp, msg, tag)

    def _write_log(self, stamp, msg, tag):
        t = self.txt_log
        t.config(state="normal")
        t.insert("end", stamp + "  ", "time")
        t.insert("end", msg + "\n", tag or "plain")
        t.config(state="disabled")
        t.see("end")

    def replay_log(self):
        for stamp, msg, tag in self.log_buffer:
            self._write_log(stamp, msg, tag)

    def clear_log(self):
        self.log_buffer.clear()
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.config(state="disabled")

    def set_busy(self, busy):
        for b in self.job_buttons:
            b.config(state="disabled" if busy else "normal", bg=b._bg)
        if busy:
            self.btn_cancel.pack(side="right", padx=(0, 8))
            self.progress.pack(side="right", padx=12)
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.pack_forget()
            self.btn_cancel.pack_forget()
            self.refresh_ai_status()

    def cancel_job(self):
        self.cancel_event.set()
        self.log("Cancelling…", "muted")

    # --------------------------------------------------------- background jobs
    def ui(self, fn, *args):
        self.ui_queue.put((fn, args))

    def wlog(self, msg, tag=""):
        self.ui(self.log, msg, tag)

    def poll_queue(self):
        try:
            while True:
                fn, args = self.ui_queue.get_nowait()
                try:
                    fn(*args)
                except Exception:
                    traceback.print_exc()
        except queue.Empty:
            pass
        self.root.after(100, self.poll_queue)

    def run_job(self, label, fn, *args, quiet=False):
        if requests is None:
            messagebox.showerror("Missing package", "Please install requests:\n\npip install requests", parent=self.root)
            return
        if self.busy:
            if not quiet:
                self.toast("Please wait", "Another AI job is still running.", "warn")
            return
        self.busy = True
        self.cancel_event.clear()
        self.set_busy(True)

        def worker():
            try:
                fn(*args)
            except Cancelled:
                self.wlog("Cancelled.", "muted")
            except Exception as e:
                self.wlog(f"✖ {label} failed: {e}", "err")
                if not quiet:
                    self.ui(self.toast, f"{label} failed", str(e)[:200], "error")
            finally:
                self.busy = False
                self.ui(self.set_busy, False)

        threading.Thread(target=worker, daemon=True).start()

    def gemini(self):
        key = self.settings.get("gemini_api_key", "").strip()
        if not key:
            raise RuntimeError("Add your Gemini API key in Settings first.")
        try:
            from google import genai
            from google.genai import types
        except ImportError:
            raise RuntimeError("The 'google-genai' package is missing. Run:  pip install google-genai")
        return genai.Client(api_key=key), types

    def model(self):
        return self.settings.get("gemini_model", "").strip() or "gemini-2.5-flash"

    def start_gemini_test(self):
        self.log("Testing Gemini connection…", "head")
        self.run_job("Gemini test", self.job_gemini_test)

    def job_gemini_test(self):
        client, _ = self.gemini()
        r = client.models.generate_content(model=self.model(), contents="Reply with the single word: OK")
        self.wlog(f"✓ Gemini responded: {(r.text or '').strip()[:60]}", "ok")

    def start_plan(self):
        snapshot = [dict(t) for t in self.tasks]
        self.log("Generating today's priority plan…", "head")
        self.run_job("Plan", self.job_plan, snapshot)

    def job_plan(self, tasks):
        client, _ = self.gemini()
        now = datetime.now()
        horizon = now.date() + timedelta(days=2)
        rel = [t for t in tasks if t["status"] not in ("Completed", "On Hold") and (parse_date(t["date"]) or now.date()) <= horizon]
        if not rel:
            self.wlog("No open tasks for today or the next two days — nothing to plan.", "muted")
            return
        lines = "\n".join(f"- {t['date']} {t['time']} ({t['duration']} min) | {t['priority']} | {t['status']} | {t['title']}"
                          + (" | OVERDUE" if is_overdue(t, now) else "") for t in sorted(rel, key=lambda x: (x["date"], x["time"])))
        prompt = (f"You are a concise productivity coach. Now is {now:%A %Y-%m-%d %H:%M}. "
                  "Using the tasks below, write a short priority plan: at most 6 bullets starting with '•', "
                  "in the order the person should do them, flag overdue items first, and add one practical tip at the end. "
                  "Plain text only, no markdown symbols like ** or #.\n\nTasks:\n" + lines)
        r = client.models.generate_content(model=self.model(), contents=prompt)
        self.wlog("Priority plan\n" + (r.text or "No plan returned.").strip(), "plan")

    def configured(self, provider):
        s = self.settings
        if provider == "gmail":
            return bool(s["google_client_id"].strip() and s["google_client_secret"].strip())
        return bool(s["microsoft_client_id"].strip())

    def start_scan(self, provider):
        label = "Gmail" if provider == "gmail" else "Outlook"
        self.log(f"Scanning {label}…", "head")
        try:
            self.make_client(provider)
        except RuntimeError as e:
            self.log(f"✖ {e}", "err")
            self.toast("Setup required", str(e), "warn")
            return
        self.run_job(f"{label} scan", self.job_scan, provider, True)

    def start_scan_all(self):
        self.log("Scanning all connected inboxes…", "head")
        self.run_job("Inbox scan", self.job_scan_all)

    def make_client(self, provider):
        s = self.settings
        if provider == "gmail":
            if not self.configured("gmail"):
                raise RuntimeError("Add your Google Client ID and Client Secret in Settings first.")
            return GmailClient(self.tokens, s["google_client_id"].strip(), s["google_client_secret"].strip(),
                               self.cancel_event, self.wlog)
        if not self.configured("outlook"):
            raise RuntimeError("Add your Microsoft Client ID in Settings first.")
        return OutlookClient(self.tokens, s["microsoft_client_id"].strip(), s["microsoft_tenant_id"].strip(),
                             self.cancel_event, self.wlog,
                             lambda uri, code: self.ui(self.show_device_dialog, uri, code),
                             lambda: self.ui(self.close_device_dialog))

    def connected_providers(self):
        return [k for k in ("gmail", "outlook") if self.configured(k) and self.tokens.connected(k)]

    def job_scan_all(self):
        provs = self.connected_providers()
        if not provs:
            self.wlog("No inbox is connected yet. Use 'Scan Gmail' or 'Scan Outlook' once to sign in.", "muted")
            return
        for k in provs:
            try:
                self.job_scan(k, False)
            except Cancelled:
                raise
            except Exception as e:
                self.wlog(f"✖ {k.title()} scan failed: {e}", "err")

    def job_scan(self, provider, interactive):
        label = "Gmail" if provider == "gmail" else "Outlook"
        client = self.make_client(provider)
        processed = set(self.state["processed"].get(provider, []))
        items = client.fetch_recent(processed, interactive=interactive)
        if not items:
            self.wlog(f"✓ {label}: no new emails since the last scan.", "ok")
            self.ui(self.mark_scanned, provider, [])
            return
        self.wlog(f"Analysing {len(items)} new email(s) from {label} with Gemini…")
        candidates = self.extract_tasks(items)
        self.ui(self.finish_scan, provider, label, [i["id"] for i in items], candidates)

    def extract_tasks(self, items):
        client, types = self.gemini()
        now = datetime.now()
        digest = "\n".join(f"[{i + 1}] {it['text']}" for i, it in enumerate(items))[:15000]
        prompt = (
            f"Today is {now:%A %Y-%m-%d} and the time is {now:%H:%M}. Extract actionable WORK tasks from the emails below "
            "(requests to the reader, deadlines, meetings, follow-ups, approvals, things to prepare or reply to). "
            "Ignore spam, newsletters, promotions, receipts and automatic notifications. "
            "Return ONLY a JSON array of objects with keys:\n"
            "- title: short imperative sentence\n"
            "- date: YYYY-MM-DD (the due date or meeting date; today if unknown)\n"
            "- time: HH:MM 24h ONLY if the email states a specific meeting/deadline time, otherwise null\n"
            "- duration: estimated minutes (15, 30, 45, 60, 90, 120 ...)\n"
            "- priority: High, Medium or Low (High = urgent/deadline soon/from a manager or client)\n"
            "- notes: one line of context including the sender\n"
            "Return [] if nothing is actionable.\n\nEMAILS:\n" + digest)
        r = client.models.generate_content(model=self.model(), contents=prompt,
                                           config=types.GenerateContentConfig(response_mime_type="application/json"))
        data = parse_json_loose(r.text or "[]")
        if isinstance(data, dict):
            data = data.get("tasks") or []
        out = []
        for it in data if isinstance(data, list) else []:
            if not isinstance(it, dict):
                continue
            title = str(it.get("title") or "").strip()
            if not title:
                continue
            try:
                dur = max(5, min(480, int(float(it.get("duration") or 30))))
            except (ValueError, TypeError):
                dur = 30
            tm = parse_time(it.get("time"))
            out.append({
                "title": title[:200], "date": (parse_date(it.get("date")) or now.date()).isoformat(),
                "time": tm, "fixed": bool(tm), "duration": dur,
                "priority": it.get("priority") if it.get("priority") in PRIORITIES else "Medium",
                "notes": str(it.get("notes") or "")[:300]})
        return out

    def schedule_candidates(self, cands):
        """Give every candidate a time. Fixed-time items keep it; the rest go into the next free work slot."""
        extra, out = [], []
        today = date.today()
        for c in sorted(cands, key=lambda x: (PRIORITY_RANK[x["priority"]], x["date"])):
            d = parse_date(c["date"]) or today
            if c["fixed"] and c["time"]:
                tm = c["time"]
                if d < today:
                    d = today
            else:
                d, tm = self.find_free_slot(d, c["duration"], extra=extra)
            extra.append((d, to_min(tm), to_min(tm) + c["duration"]))
            out.append({"title": c["title"], "date": d.isoformat(), "time": tm, "duration": c["duration"],
                        "priority": c["priority"], "notes": c["notes"]})
        return sorted(out, key=lambda x: (x["date"], x["time"]))

    def mark_scanned(self, provider, ids):
        proc = self.state["processed"].setdefault(provider, [])
        proc.extend(i for i in ids if i not in proc)
        del proc[:-500]
        self.state["last_scan"][provider] = datetime.now().strftime("%d %b %Y, %H:%M")
        self.save_state()
        if self.current_view == "ai":
            self.refresh_ai_status()

    def finish_scan(self, provider, label, ids, candidates):
        cutoff = (date.today() - timedelta(days=7)).isoformat()
        existing = {t["title"].lower() for t in self.tasks if t["status"] != "Completed" or t["date"] >= cutoff}
        fresh = [c for c in candidates if c["title"].lower() not in existing]
        if not fresh:
            self.mark_scanned(provider, ids)
            self.log(f"✓ {label}: analysed {len(ids)} email(s) — no new actionable tasks.", "ok")
            return
        placed = self.schedule_candidates(fresh)

        def add_all(selected):
            for c in selected:
                self.add_task(commit=False, source=label, status="To Do", **c)
            self.mark_scanned(provider, ids)
            self.commit()
            self.log(f"✓ {label}: added {len(selected)} task(s) to your schedule.", "ok")
            for c in selected[:6]:
                self.log(f"   • {c['date']} {c['time']}  {c['title']}", "muted")
            if selected:
                self.toast(f"{len(selected)} new task(s) from {label}", "Scheduled into your free time slots.", "success",
                           actions=[("View schedule", "primary", lambda: (self.set_scope("All"), self.show_view("schedule")))])

        if self.settings.get("email_mode") == "Automatically":
            add_all(placed)
        else:
            self.log(f"Gemini found {len(placed)} possible task(s) — review them in the dialog.", "head")

            def done(selected):
                if selected is None:
                    self.log("Review cancelled — nothing added (emails will be re-scanned next time).", "muted")
                else:
                    add_all(selected)

            self.open_review_dialog(label, placed, done)

    def disconnect(self, provider):
        self.tokens.clear(provider)
        self.refresh_ai_status()
        self.log(f"Disconnected {'Gmail' if provider == 'gmail' else 'Outlook'}. Stored sign-in removed.", "muted")

    # ------------------------------------------------------ review / device UI
    def open_review_dialog(self, source, cands, on_done):
        p = self.p
        dlg = tk.Toplevel(self.root)
        dlg.title(f"Review tasks from {source}")
        dlg.configure(bg=p["bg"])
        dlg.transient(self.root)
        dlg.geometry("880x500")
        tk.Label(dlg, text=f"Gemini found {len(cands)} possible task(s) in your {source} inbox",
                 bg=p["bg"], fg=p["text"], font=self.F(13, True)).pack(anchor="w", padx=20, pady=(18, 0))
        tk.Label(dlg, text="Times were chosen from your free slots. Click a row to include or exclude it.",
                 bg=p["bg"], fg=p["muted"], font=self.F(9)).pack(anchor="w", padx=20, pady=(2, 12))
        wrap = tk.Frame(dlg, bg=p["card"], highlightthickness=1, highlightbackground=p["border"])
        wrap.pack(fill="both", expand=True, padx=20)
        tv = ttk.Treeview(wrap, style="Day.Treeview", columns=("use", "title", "when", "priority"), show="headings",
                          selectmode="browse")
        for c, t, w, st in (("use", "ADD", 55, False), ("title", "TASK", 420, True), ("when", "SCHEDULED", 190, False),
                            ("priority", "PRIORITY", 100, False)):
            tv.heading(c, text=t)
            tv.column(c, width=w, anchor="center" if c == "use" else "w", stretch=st)
        tv.pack(fill="both", expand=True)
        checked = set(range(len(cands)))

        def fill():
            tv.delete(*tv.get_children())
            for i, c in enumerate(cands):
                end = from_min(to_min(c["time"]) + c["duration"])
                tv.insert("", "end", iid=str(i), values=("✓" if i in checked else "○", c["title"],
                                                         f"{c['date']}  {c['time']}–{end}", PRIORITY_ICON[c["priority"]]))

        def toggle(e):
            row = tv.identify_row(e.y)
            if row:
                i = int(row)
                checked.symmetric_difference_update({i})
                tv.set(row, "use", "✓" if i in checked else "○")

        tv.bind("<Button-1>", toggle)
        fill()
        bar = tk.Frame(dlg, bg=p["bg"], pady=14)
        bar.pack(fill="x", padx=20)
        self.button(bar, "Select all", lambda: (checked.update(range(len(cands))), fill()), "ghost", py=6).pack(side="left")
        self.button(bar, "Select none", lambda: (checked.clear(), fill()), "ghost", py=6).pack(side="left")
        finished = {"v": False}

        def cancel():
            if not finished["v"]:
                finished["v"] = True
                on_done(None)
            dlg.destroy()

        def add():
            finished["v"] = True
            on_done([cands[i] for i in sorted(checked)])
            dlg.destroy()

        self.button(bar, "Add selected tasks", add, "primary", px=20, py=8).pack(side="right")
        self.button(bar, "Cancel", cancel, "secondary", px=16, py=8).pack(side="right", padx=8)
        dlg.protocol("WM_DELETE_WINDOW", cancel)
        self.center_on_root(dlg)
        dlg.grab_set()
        self.style_titlebar(dlg, self.theme_name != "Light", p["bar"])

    def show_device_dialog(self, uri, code):
        self.close_device_dialog()
        p = self.p
        dlg = tk.Toplevel(self.root)
        dlg.title("Sign in to Microsoft")
        dlg.configure(bg=p["bg"])
        dlg.transient(self.root)
        dlg.resizable(False, False)
        box = tk.Frame(dlg, bg=p["card"], padx=30, pady=24, highlightthickness=1, highlightbackground=p["border"])
        box.pack(padx=16, pady=16)
        head = tk.Frame(box, bg=p["card"])
        head.pack(anchor="w")
        self.icon_tile(head, p["accent"], glyph="mail", size=11, tile=26).pack(side="left")
        tk.Label(head, text="Sign in to Outlook", bg=p["card"], fg=p["text"], font=self.F(14, True)).pack(side="left", padx=(10, 0))
        tk.Label(box, text=f"1.  Open {uri}\n2.  Enter this code and approve access:", bg=p["card"], fg=p["muted"],
                 font=self.F(10), justify="left").pack(pady=(10, 8))
        tk.Label(box, text=code, bg=p["input"], fg=p["accent_text"], font=(self.mono, 26, "bold"), padx=24, pady=10).pack(pady=6)
        tk.Label(box, text="This window closes automatically once you are signed in.", bg=p["card"], fg=p["muted"],
                 font=self.F(9)).pack(pady=(6, 14))
        br = tk.Frame(box, bg=p["card"])
        br.pack()

        def copy():
            self.root.clipboard_clear()
            self.root.clipboard_append(code)
            self.set_status("Code copied to clipboard")

        self.button(br, "Copy code", copy, "secondary").pack(side="left", padx=4)
        self.button(br, "Open page", lambda: webbrowser.open(uri), "primary").pack(side="left", padx=4)
        self.button(br, "Cancel", self.cancel_job, "danger").pack(side="left", padx=4)
        dlg.protocol("WM_DELETE_WINDOW", self.cancel_job)
        self.center_on_root(dlg)
        self.device_dlg = dlg
        self.style_titlebar(dlg, self.theme_name != "Light", p["bar"])
        webbrowser.open(uri)

    def close_device_dialog(self):
        if self.device_dlg is not None:
            try:
                self.device_dlg.destroy()
            except tk.TclError:
                pass
            self.device_dlg = None

    def show_help(self):
        p = self.p
        dlg = tk.Toplevel(self.root)
        dlg.title("Quick guide")
        dlg.configure(bg=p["bg"])
        dlg.transient(self.root)
        dlg.resizable(False, False)
        box = self.card(dlg)
        box.pack(padx=16, pady=16)
        body = tk.Frame(box, bg=p["card"], padx=28, pady=22)
        body.pack()
        tk.Label(body, text="Quick guide", bg=p["card"], fg=p["text"], font=self.F(15, True)).pack(anchor="w")
        text = (
            "ADD TASKS (AI does the typing)\n"
            "  •  Quick add: write it any way you like — “call Rahul tomorrow 3pm for 30 min, urgent” — and press Enter.\n"
            "  •  Ctrl+N opens the full form with AI Smart Fill: describe the task, press Fill, and watch every field type itself.\n"
            "  •  Click an IDEAS chip to add an AI-suggested task. No Gemini key? An offline parser still fills the form.\n\n"
            "MANAGE TASKS\n"
            "  •  Click the box at the start of a row to complete a task.  Double-click a row to edit.  Right-click for more.\n"
            "  •  Row colours show status: grey To Do · blue In Progress · green Completed · amber On Hold · red Overdue.\n"
            "  •  Past tasks move to the History tab automatically, where you can restore them.\n\n"
            "AI & EMAIL\n"
            "  •  Settings → add your Gemini key and connect Gmail/Outlook once.\n"
            "  •  DayFlow then reads new emails every few minutes and schedules the work for you.\n\n"
            "NOTIFICATIONS\n"
            "  •  You get a heads-up before a task starts, an alert when it's due, and (optionally) overdue nudges.\n"
            "  •  Use Start, Done or Snooze right from the pop-up.\n\n"
            "SHORTCUTS\n"
            "  Ctrl+N new task   ·   Ctrl+1/2/3/4 switch tabs   ·   F11 full screen   ·   Ctrl+Z undo delete\n"
            "  Theme button (top right): Light → Dark → Night → Auto")
        tk.Label(body, text=text, bg=p["card"], fg=p["text"], font=self.F(10), justify="left").pack(anchor="w", pady=(10, 14))
        self.button(body, "Got it", dlg.destroy, "primary", px=24, py=8).pack(anchor="e")
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        self.center_on_root(dlg)
        self.style_titlebar(dlg, self.theme_name != "Light", p["bar"])

    # ------------------------------------------------------------ settings view
    def build_settings_view(self):
        p = self.p
        f = tk.Frame(self.content, bg=p["bg"])
        self.page_header(f, "Settings", "Connect your accounts, tune notifications and choose how the app looks.")

        foot = tk.Frame(f, bg=p["bar"], padx=30, pady=12, highlightthickness=1, highlightbackground=p["border"])
        foot.pack(side="bottom", fill="x")
        self.button(foot, "Save settings", self.save_settings_form, "primary", px=24, py=9, size=10).pack(side="right")
        self.button(foot, "Discard changes", self.load_settings_form, "secondary", px=16, py=9, size=10).pack(side="right", padx=8)

        sf = ScrollFrame(f, p["bg"])
        sf.pack(fill="both", expand=True)
        body = tk.Frame(sf.inner, bg=p["bg"], padx=30)
        body.pack(fill="x")

        str_keys = ("gemini_api_key", "gemini_model", "google_client_id", "google_client_secret", "microsoft_client_id",
                    "microsoft_tenant_id", "email_mode", "auto_scan_minutes", "work_start", "work_end", "default_duration",
                    "reminder_lead_minutes", "overdue_nag_minutes", "default_priority", "default_status", "theme")
        self.vars = {k: tk.StringVar() for k in str_keys}
        self.var_sound = tk.BooleanVar(value=True)
        self.var_scan_start = tk.BooleanVar(value=True)

        def section(title, hint=None):
            c = self.card(body)
            c.pack(fill="x", pady=(0, 14))
            inner = tk.Frame(c, bg=p["card"], padx=22, pady=18)
            inner.pack(fill="x")
            inner.grid_columnconfigure(0, minsize=250)
            inner.grid_columnconfigure(1, weight=1)
            head = tk.Frame(inner, bg=p["card"])
            head.grid(row=0, column=0, columnspan=3, sticky="w")
            tk.Frame(head, bg=p["accent"], width=10, height=10).pack(side="left")
            tk.Label(head, text="  " + title, bg=p["card"], fg=p["text"], font=self.F(12, True)).pack(side="left")
            r = 1
            if hint:
                tk.Label(inner, text=hint, bg=p["card"], fg=p["muted"], font=self.F(9), justify="left",
                         wraplength=1000).grid(row=1, column=0, columnspan=3, sticky="w", pady=(4, 6))
                r = 2
            return inner, r

        def label(inner, r, text):
            tk.Label(inner, text=text, bg=p["card"], fg=p["text"], font=self.F(10, True)).grid(row=r, column=0, sticky="w", pady=8, padx=(0, 20))

        def note(inner, r, text):
            tk.Label(inner, text=text, bg=p["card"], fg=p["muted"], font=self.F(8)).grid(row=r, column=1, sticky="w")

        def field(inner, r, text, key, secret=False, width=54, hint=None):
            label(inner, r, text)
            e = self.entry(inner, width=width, textvariable=self.vars[key])
            if secret:
                e.config(show="•")
            e.grid(row=r, column=1, sticky="ew" if width > 40 else "w", pady=8, ipady=6)
            if secret:
                bt = self.button(inner, "Show", None, "ghost", px=10, py=4, size=8)
                bt.config(command=lambda e=e, bt=bt: (e.config(show="" if e.cget("show") else "•"),
                                                      bt.config(text="Hide" if not e.cget("show") else "Show")))
                bt.grid(row=r, column=2, padx=(8, 0))
            if hint:
                note(inner, r + 1, hint)

        s, r = section("Gemini AI", "Get a free API key at aistudio.google.com/apikey. Used to read your emails and build your daily plan.")
        field(s, r, "API key", "gemini_api_key", secret=True)
        field(s, r + 1, "Model", "gemini_model", width=30, hint="Default: gemini-2.5-flash")

        s, r = section("Gmail", "Google Cloud Console → create an OAuth client of type 'Desktop app', enable the Gmail API, and add your "
                                "account as a test user. If you use a 'Web application' client instead, add this redirect URI: "
                                f"{GmailClient.REDIRECT}")
        field(s, r, "Client ID", "google_client_id")
        field(s, r + 1, "Client secret", "google_client_secret", secret=True)

        s, r = section("Outlook / Microsoft 365", "Azure portal → App registrations → New registration (accounts in any directory + personal). "
                                                   "Authentication → enable 'Allow public client flows'. API permissions → Microsoft Graph → delegated Mail.Read.")
        field(s, r, "Application (client) ID", "microsoft_client_id")
        field(s, r + 1, "Tenant ID", "microsoft_tenant_id", width=30, hint="Use 'common' for personal + work accounts")

        s, r = section("Email → tasks & scheduling", "Gemini reads new emails, extracts the work, estimates its length and drops it into free time inside your working hours.")
        label(s, r, "When tasks are found")
        self.combo(s, EMAIL_MODES, 24, self.vars["email_mode"]).grid(row=r, column=1, sticky="w")
        field(s, r + 1, "Check inboxes every … minutes", "auto_scan_minutes", width=10,
              hint="0 = off. Only runs for inboxes you've already connected (sign in once from the AI Assistant tab).")
        label(s, r + 3, "Scan when the app starts")
        tk.Checkbutton(s, text="Yes, check my inboxes on startup", variable=self.var_scan_start, bg=p["card"], fg=p["text"],
                       selectcolor=p["input"], activebackground=p["card"], activeforeground=p["text"], font=self.F(10),
                       highlightthickness=0, bd=0).grid(row=r + 3, column=1, sticky="w")
        label(s, r + 4, "Working hours")
        wh = tk.Frame(s, bg=p["card"])
        wh.grid(row=r + 4, column=1, sticky="w")
        self.entry(wh, width=8, textvariable=self.vars["work_start"]).pack(side="left", ipady=5)
        tk.Label(wh, text="  to  ", bg=p["card"], fg=p["muted"], font=self.F(10)).pack(side="left")
        self.entry(wh, width=8, textvariable=self.vars["work_end"]).pack(side="left", ipady=5)
        tk.Label(wh, text="   (HH:MM, 24-hour)", bg=p["card"], fg=p["muted"], font=self.F(8)).pack(side="left")

        s, r = section("Notifications & timing", "Pop-ups appear in the corner of your screen, even when the app is in the background.")
        field(s, r, "Heads-up before a task starts (minutes)", "reminder_lead_minutes", width=10, hint="0 = only alert at the start time")
        field(s, r + 2, "Nag about overdue tasks every (minutes)", "overdue_nag_minutes", width=10, hint="0 = off. Repeats until you complete, snooze or reschedule it.")
        label(s, r + 4, "Sound")
        sr = tk.Frame(s, bg=p["card"])
        sr.grid(row=r + 4, column=1, sticky="w")
        tk.Checkbutton(sr, text="Play a sound with alerts", variable=self.var_sound, bg=p["card"], fg=p["text"],
                       selectcolor=p["input"], activebackground=p["card"], activeforeground=p["text"], font=self.F(10),
                       highlightthickness=0, bd=0).pack(side="left")
        self.button(sr, "Send test alert", lambda: self.toast("Test alert", "Reminders will pop up like this.", "warn", sound=True,
                                                               actions=[("Snooze 10 min", "secondary", lambda: None), ("Done", "success", lambda: None)]),
                    "secondary", py=5, size=8).pack(side="left", padx=14)

        s, r = section("Task defaults & appearance")
        label(s, r, "New-task defaults")
        dfr = tk.Frame(s, bg=p["card"])
        dfr.grid(row=r, column=1, sticky="w", pady=8)
        self.combo(dfr, PRIORITIES, 12, self.vars["default_priority"]).pack(side="left")
        self.combo(dfr, STATUSES, 14, self.vars["default_status"]).pack(side="left", padx=10)
        tk.Label(dfr, text="Length (min):", bg=p["card"], fg=p["muted"], font=self.F(9)).pack(side="left", padx=(8, 4))
        self.entry(dfr, width=6, textvariable=self.vars["default_duration"]).pack(side="left", ipady=5)
        label(s, r + 1, "Theme")
        self.combo(s, THEME_CYCLE, 12, self.vars["theme"]).grid(row=r + 1, column=1, sticky="w")
        note(s, r + 2, "Light · Dark · Night (black, warm colours for dark rooms) · Auto (switches by time of day)")
        label(s, r + 3, "Data folder")
        dr = tk.Frame(s, bg=p["card"])
        dr.grid(row=r + 3, column=1, sticky="w")
        tk.Label(dr, text=APP_DIR, bg=p["card"], fg=p["muted"], font=self.F(9)).pack(side="left")
        self.button(dr, "Open", self.open_data_folder, "secondary", py=4, size=8).pack(side="left", padx=10)
        tk.Label(s, text="Note: API keys and sign-in tokens are stored on this computer only, inside the data folder.",
                 bg=p["card"], fg=p["muted"], font=self.F(8)).grid(row=r + 4, column=0, columnspan=3, sticky="w", pady=(6, 0))
        return f

    def open_data_folder(self):
        try:
            if sys.platform.startswith("win"):
                os.startfile(APP_DIR)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.Popen(["open", APP_DIR])
            else:
                subprocess.Popen(["xdg-open", APP_DIR])
        except Exception as e:
            self.toast("Could not open folder", str(e), "error")

    def load_settings_form(self):
        for k, var in self.vars.items():
            var.set(str(self.settings.get(k, DEFAULT_SETTINGS.get(k, ""))))
        self.var_sound.set(bool(self.settings.get("reminder_sound", True)))
        self.var_scan_start.set(bool(self.settings.get("scan_on_start", True)))

    def save_settings_form(self):
        new = {k: v.get().strip() for k, v in self.vars.items()}
        try:
            for k in ("reminder_lead_minutes", "overdue_nag_minutes", "auto_scan_minutes"):
                n = int(float(new[k] or 0))
                if n < 0:
                    raise ValueError
                new[k] = str(n)
            dur = int(float(new["default_duration"] or 30))
            if dur < 5:
                raise ValueError
            new["default_duration"] = str(dur)
        except ValueError:
            messagebox.showwarning("Invalid value", "Minutes must be whole numbers (0 or more); default length must be at least 5.", parent=self.root)
            return
        ws, we = parse_time(new["work_start"]), parse_time(new["work_end"])
        if not ws or not we or to_min(ws) >= to_min(we):
            messagebox.showwarning("Working hours", "Use HH:MM for both times, and make sure the start is before the end.", parent=self.root)
            return
        new["work_start"], new["work_end"] = ws, we
        new["microsoft_tenant_id"] = new["microsoft_tenant_id"] or "common"
        new["gemini_model"] = new["gemini_model"] or "gemini-2.5-flash"
        theme_changed = new["theme"] != self.settings.get("theme")
        self.settings.update(new)
        self.settings["reminder_sound"] = bool(self.var_sound.get())
        self.settings["scan_on_start"] = bool(self.var_scan_start.get())
        try:
            self.save_settings()
        except OSError as e:
            messagebox.showerror("Save failed", str(e), parent=self.root)
            return
        self._last_auto_scan = time.time()
        if theme_changed:
            self.rebuild()
        self.set_status("Settings saved.")
        self.toast("Settings saved", "Your preferences were updated.", "success")

    # ------------------------------------------------------------- toasts/sound
    def set_status(self, msg, ms=6000):
        try:
            self.lbl_status.config(text=msg)
            if self._status_after:
                self.root.after_cancel(self._status_after)
            self._status_after = self.root.after(ms, lambda: self.lbl_status.config(text="Ready"))
        except tk.TclError:
            pass

    def play_sound(self, urgent=True):
        try:
            if winsound:
                winsound.MessageBeep(winsound.MB_ICONEXCLAMATION if urgent else winsound.MB_OK)
            else:
                self.root.bell()
        except Exception:
            pass

    def toast(self, title, body="", kind="info", actions=None, duration=12000, sound=False):
        """actions: list of (label, button-kind, callback). Each action closes the toast."""
        p = self.p
        color = {"info": p["info"], "success": p["success"], "warn": p["warning"], "error": p["danger"]}.get(kind, p["accent"])
        win = tk.Toplevel(self.root)
        win.overrideredirect(True)
        win.attributes("-topmost", True)
        win.configure(bg=color)
        outer = tk.Frame(win, bg=p["card"])
        outer.pack(padx=1, pady=1)
        tk.Frame(outer, bg=color, width=7).pack(side="left", fill="y")
        inner = tk.Frame(outer, bg=p["card"], padx=16, pady=14)
        inner.pack(side="left")
        tk.Label(inner, text=title, bg=p["card"], fg=p["text"], font=self.F(11, True), anchor="w", wraplength=340,
                 justify="left").pack(anchor="w")
        if body:
            tk.Label(inner, text=body, bg=p["card"], fg=p["muted"], font=self.F(9), wraplength=340, justify="left").pack(anchor="w", pady=(3, 0))
        br = tk.Frame(inner, bg=p["card"])
        br.pack(anchor="w", pady=(10, 0))

        def close():
            if win in self.toasts:
                self.toasts.remove(win)
            tok = getattr(win, "_slide", None)
            if tok:
                try:
                    self.root.after_cancel(tok)
                except Exception:
                    pass
            try:
                win.destroy()
            except tk.TclError:
                pass
            self.layout_toasts()

        def act(fn):
            try:
                fn()
            finally:
                close()

        for label, kind_, fn in actions or []:
            self.button(br, label, lambda fn=fn: act(fn), kind_, px=10, py=5, size=8).pack(side="left", padx=(0, 6))
        self.button(br, "Dismiss", close, "ghost", px=10, py=5, size=8).pack(side="left")
        win.after(duration, close)
        self.toasts.append(win)
        self.layout_toasts()
        try:
            win.update_idletasks()
            sw = self.root.winfo_screenwidth()
            tx, ty = sw - win.winfo_reqwidth() - 20, win.winfo_y()
            off = sw + 12
            win.geometry(f"+{off}+{ty}")
            ease = (0.25, 0.5, 0.7, 0.85, 0.95, 1.0)

            def slide(i=0):
                if win not in self.toasts:
                    return
                a = ease[min(i, len(ease) - 1)]
                try:
                    win.geometry(f"+{int(off + (tx - off) * a)}+{ty}")
                except tk.TclError:
                    return
                if i + 1 < len(ease):
                    win._slide = self.root.after(18, lambda: slide(i + 1))

            win._slide = self.root.after(18, slide)
        except tk.TclError:
            pass
        if sound:
            self.play_sound(urgent=kind in ("warn", "error"))

    def layout_toasts(self):
        self.toasts = [w for w in self.toasts if w.winfo_exists()]
        try:
            sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
            y = sh - 80
            for w in reversed(self.toasts):
                w.update_idletasks()
                y -= w.winfo_reqheight() + 10
                w.geometry(f"+{sw - w.winfo_reqwidth() - 24}+{y}")
        except tk.TclError:
            pass

    # ---------------------------------------------------------------- reminders
    def snooze_task(self, t, minutes):
        t["snooze_until"] = (datetime.now() + timedelta(minutes=minutes)).isoformat(timespec="seconds")
        t["reminded"], t["pre_reminded"] = False, True
        self.save_tasks()
        self.set_status(f"Snoozed “{t['title']}” for {minutes} minutes")

    def alert_task(self, t, mode, lead=0):
        now = datetime.now()
        t["last_alert"] = now.isoformat(timespec="seconds")
        end = task_end(t)
        span = f"{t['time']}–{end:%H:%M}" if end else t["time"]
        notes = (t["notes"].splitlines() or [""])[0][:90]
        body = f"{t['title']}\n{span}  ·  {t['priority']} priority" + (f"\n{notes}" if notes else "")

        def start():
            self.set_task_status(t, "In Progress")
            self.commit()

        def done():
            self.set_task_status(t, "Completed")
            self.commit()

        def snooze(m):
            return lambda: self.snooze_task(t, m)

        def tomorrow():
            d = parse_date(t["date"]) or date.today()
            t["date"] = (max(d, date.today()) + timedelta(days=1)).isoformat()
            self.reset_alerts(t)
            self.commit()

        if mode == "pre":
            t["pre_reminded"] = True
            self.toast(f"⏳  Starts in {lead} min", body, "info", duration=45000, sound=bool(self.settings.get("reminder_sound")),
                       actions=[("Start now", "primary", start), ("Snooze 5 min", "secondary", snooze(5))])
        elif mode == "due":
            t["reminded"], t["pre_reminded"], t["snooze_until"] = True, True, ""
            self.toast("It's time", body, "warn", duration=120000, sound=bool(self.settings.get("reminder_sound")),
                       actions=[("Start", "primary", start), ("Done", "success", done), ("Snooze 10 min", "secondary", snooze(10))])
        else:
            late = human_delta(timedelta(seconds=1) + (now - task_dt(t))).replace("in ", "")
            self.toast(f"Overdue by {late}", body, "error", duration=120000, sound=bool(self.settings.get("reminder_sound")),
                       actions=[("Done", "success", done), ("Snooze 15 min", "secondary", snooze(15)), ("Tomorrow", "secondary", tomorrow)])

    def check_reminders(self, now):
        lead = self.sget("reminder_lead_minutes", int, 0)
        nag = self.sget("overdue_nag_minutes", int, 0)
        changed = False
        for t in self.tasks:
            if t["status"] in ("Completed", "On Hold"):
                continue
            dt = task_dt(t)
            if not dt:
                continue
            snooze = parse_iso(t["snooze_until"])
            if snooze:
                if now >= snooze:
                    self.alert_task(t, "due")
                    changed = True
                continue
            if not t["reminded"]:
                if now >= dt:
                    if now - dt > timedelta(minutes=60):  # long overdue: stay quiet, it shows red in the list
                        t["reminded"] = t["pre_reminded"] = True
                    else:
                        self.alert_task(t, "due")
                    changed = True
                elif lead > 0 and not t["pre_reminded"] and now >= dt - timedelta(minutes=lead):
                    self.alert_task(t, "pre", lead)
                    changed = True
            elif nag > 0 and now > dt and now - dt < timedelta(hours=24):
                last = parse_iso(t["last_alert"])
                if last is None or now - last >= timedelta(minutes=nag):
                    self.alert_task(t, "nag")
                    changed = True
        if changed:
            self.save_tasks()
            self.refresh_all()

    def tick(self):
        now = datetime.now()
        try:
            self.lbl_clock.config(text=now.strftime("%H:%M:%S"))
            self.lbl_date.config(text=now.strftime("%A, %d %B %Y"))
            if time.time() - self._last_check >= 10:
                self._last_check = time.time()
                self.check_reminders(now)
            if now.minute != self._last_minute:
                self._last_minute = now.minute
                self.refresh_all()
                self.maybe_auto_scan()
                self.maybe_auto_theme()
        except Exception:
            traceback.print_exc()
        self.root.after(1000, self.tick)

    def maybe_auto_theme(self):
        if self.settings.get("theme") != "Auto" or self.resolve_theme() == self.theme_name:
            return
        if any(isinstance(w, tk.Toplevel) and not w.overrideredirect() for w in self.root.winfo_children()):
            return  # don't destroy an open dialog
        self.rebuild()
        self.set_status(f"Auto theme switched to {self.theme_name}")

    def maybe_auto_scan(self):
        mins = self.sget("auto_scan_minutes", int, 0)
        if mins <= 0 or self.busy or time.time() - self._last_auto_scan < mins * 60:
            return
        self._last_auto_scan = time.time()
        if self.connected_providers():
            self.log("Scheduled inbox check…", "head")
            self.run_job("Scheduled scan", self.job_scan_all, quiet=True)

    def startup_checks(self):
        now = datetime.now()
        today = now.date()
        open_today = sorted((t for t in self.tasks if parse_date(t["date"]) == today and t["status"] not in ("Completed", "On Hold")),
                            key=lambda t: t["time"])
        n_over = sum(1 for t in self.tasks if is_overdue(t, now))
        greet = "Good morning" if now.hour < 12 else ("Good afternoon" if now.hour < 18 else "Good evening")
        if open_today or n_over:
            lines = []
            upcoming = [t for t in open_today if task_dt(t) and task_dt(t) >= now]
            if open_today:
                lines.append(f"{len(open_today)} open task(s) today" + (f" — next at {upcoming[0]['time']}: {upcoming[0]['title'][:50]}" if upcoming else ""))
            if n_over:
                lines.append(f"{n_over} overdue")
            self.toast(f"{greet}!", "\n".join(lines), "info", duration=15000,
                       actions=[("Open schedule", "primary", lambda: self.show_view("schedule"))])
        if self.settings.get("scan_on_start") and self.sget("auto_scan_minutes", int, 0) > 0 and self.connected_providers():
            self.log("Checking inboxes on startup…", "head")
            self._last_auto_scan = time.time()
            self.run_job("Startup scan", self.job_scan_all, quiet=True)

    def on_close(self):
        self.save_tasks()
        self.save_state()
        self.cancel_event.set()
        self.root.destroy()


def main():
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # crisp text on HiDPI screens
        except Exception:
            pass
    root = tk.Tk()
    DayFlowApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
