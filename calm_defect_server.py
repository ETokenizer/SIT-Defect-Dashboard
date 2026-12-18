"""
CALM Defect Status Dashboard - local Python server
One tool for Data Migration (Scope = MOCK1/MOCK2) and SIT2 (any other Scope) defects.
Defects with a blank Scope are shown separately for correction.
Connect PPG Phase 2 · PMO Governance Toolkit
Developed by Leon, Powered by AI

- Serves the SPA (dm_defect_dashboard.html) on http://127.0.0.1:8767
  (8766 is used by SIT2 Defect Quality Check - both tools can run at the same time)
- Reads the CALM "Export to Excel" file (read-only, via a temp copy - never locks the source)
- Re-reads automatically when the Excel file changes (polled by the SPA)
- Stores every NEW Excel content as a historical snapshot in SQLite (SHA-256 fingerprint)
- Computes New / Closed since the prior report by comparing snapshots
- Builds CALM links with the same URL template as SIT2 Defect Quality Check
- Creates Outlook reminder DRAFTS (never sends) through the local Outlook desktop app
  using inline PowerShell (-Command): no .ps1 file, no script signing needed.

Run:  python dm_defect_server.py            (opens browser)
      python dm_defect_server.py --no-browser
Requirements: Python 3.9+ and openpyxl
"""
import argparse
import hashlib
import json
import os
import platform
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import webbrowser
from datetime import datetime, date, timedelta
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs

try:
    import openpyxl
    import defect_quality_rules as dq
except ImportError:
    print("ERROR: openpyxl is not installed. Run:  python -m pip install --user openpyxl")
    input("Press Enter to exit...")
    sys.exit(1)

APP_NAME = "CALM Defect Status Dashboard"
LEGACY_APP_NAMES = {"Data Migration Defect Dashboard"}
APP_VERSION = "V2.3"
APP_DIR = os.path.dirname(os.path.abspath(__file__))
HTML_FILE = os.path.join(APP_DIR, "calm_defect_dashboard.html")
CONFIG_FILE = os.path.join(APP_DIR, "dm_config.json")
RULES_FILE = os.path.join(APP_DIR, "workstream_rules.json")
QUALITY_FILE = os.path.join(APP_DIR, "quality_rules.json")
EMAIL_MAP_FILE = os.path.join(APP_DIR, "people_email_map.json")
DB_FILE = os.path.join(APP_DIR, "dm_defect_history.db")

PRIORITIES = ["Very High", "High", "Medium", "Low"]
LOCK = threading.RLock()
CACHE = {"key": None, "payload": None}
SERVER = {"srv": None}

CALM_URL_TEMPLATE = ("https://ppg-industries-inc-cloudalm.eu10.alm.cloud.sap/launchpad#ptmDefect-management"
                     "?sap-ui-app-id-hint=com.sap.calm.imp.ptm.defects.ui&/taskDetail/{id}")

DEFAULT_CONFIG = {
    "excel_path": "",
    "port": 8767,
    "report_weekdays": [1, 4],        # Tue=1, Fri=4 (Monday=0)
    "calm_url_template": CALM_URL_TEMPLATE,
    "email": {
        "sender_name": "PMO",
        "default_cc": "",
    },
    # Scope values that mean "Data Migration". Every other non-blank Scope is SIT2.
    "dm_scopes": ["MOCK1", "MOCK2"],
    "default_view": "DM",
    "forecast_window_days": 28,
    "views": {
        "DM": {"label": "Data Migration", "milestone_label": "Dress Rehearsal", "milestone_date": "", "aging_days": 7,
               "subject_prefix": "[Data Migration Defect Reminder]"},
        "SIT2": {"label": "SIT2", "milestone_label": "SIT2 Exit", "milestone_date": "", "aging_days": 7,
                 "subject_prefix": "[SIT2 Defect Reminder]"},
        "BLANK": {"label": "Scope blank", "milestone_label": "", "milestone_date": "", "aging_days": 7,
                  "subject_prefix": "[CALM Defect Correction]"},
    },
    # Preferred row order of SIT2 workstreams (= Scope values). Others are appended alphabetically.
    "sit2_workstream_order": ["OTC", "PTP", "FTP", "STM", "RTR", "EHS", "PLM", "TECH", "DATA"],
}


# ----------------------------------------------------------------- config
def load_config():
    cfg = json.loads(json.dumps(DEFAULT_CONFIG))
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                user = json.load(f)
            email = dict(cfg["email"])
            email.update(user.get("email") or {})
            views = json.loads(json.dumps(cfg["views"]))
            for k, v in (user.get("views") or {}).items():
                views.setdefault(k, {}).update(v or {})
            # V1.x migration: Dress Rehearsal date + subject prefix belong to the DM view now
            if user.get("dress_rehearsal_date") and not (user.get("views") or {}).get("DM", {}).get("milestone_date"):
                views["DM"]["milestone_date"] = user["dress_rehearsal_date"]
            old_prefix = (user.get("email") or {}).get("subject_prefix")
            if old_prefix and not (user.get("views") or {}).get("DM", {}).get("subject_prefix"):
                views["DM"]["subject_prefix"] = old_prefix
            cfg.update(user)
            cfg["email"] = email
            cfg["views"] = views
            cfg.pop("dress_rehearsal_date", None)
            cfg["email"].pop("subject_prefix", None)
            if cfg.get("port") == 8766:          # V1 used 8766 by mistake (Quality Check port)
                cfg["port"] = 8767
        except Exception:
            pass
    if not cfg.get("calm_url_template"):
        cfg["calm_url_template"] = CALM_URL_TEMPLATE
    return cfg


def save_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def load_rules():
    with open(RULES_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def load_quality():
    with open(QUALITY_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def load_email_map():
    if not os.path.exists(EMAIL_MAP_FILE):
        return {}
    try:
        with open(EMAIL_MAP_FILE, "r", encoding="utf-8") as f:
            raw = json.load(f)
        return {k.strip().lower(): v.strip() for k, v in raw.items()
                if isinstance(v, str) and not k.startswith("_")}
    except Exception:
        return {}


def normalise_path(p):
    p = (p or "").strip().strip('"').strip("'")
    return os.path.expandvars(os.path.expanduser(p))


# ----------------------------------------------------------------- database
def db():
    con = sqlite3.connect(DB_FILE)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    with db() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS snapshots(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            file_hash TEXT UNIQUE,
            file_name TEXT,
            as_of TEXT,
            imported_at TEXT,
            is_official INTEGER DEFAULT 0,
            row_count INTEGER
        );
        CREATE TABLE IF NOT EXISTS snapshot_defects(
            snapshot_id INTEGER,
            defect_id TEXT,
            title TEXT,
            priority TEXT,
            defect_status TEXT,
            workstream TEXT,
            is_open INTEGER,
            PRIMARY KEY(snapshot_id, defect_id)
        );
        CREATE TABLE IF NOT EXISTS overrides(
            defect_id TEXT PRIMARY KEY,
            workstream TEXT,
            updated_at TEXT
        );
        """)
        cols = {r[1] for r in con.execute("PRAGMA table_info(snapshot_defects)")}
        for c in ("view", "scope", "closed_date"):
            if c not in cols:          # upgrade V1.x database in place; old rows = Data Migration
                con.execute(f"ALTER TABLE snapshot_defects ADD COLUMN {c} TEXT")


# ----------------------------------------------------------------- parsing
_HONORIFIC = re.compile(r"^(Mr|Ms|Mrs|Miss|Dr)\.?\s+", re.IGNORECASE)


def norm(v):
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return v.isoformat()
    return str(v).replace("\u00a0", " ").strip()


def clean_person(name):
    return _HONORIFIC.sub("", norm(name)).strip()


def parse_dt(v):
    """CALM exports dates like 'Thu Jul 02 2026 11:01:13 GMT+0800 (China Standard Time)'."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, (int, float)) and 20000 < v < 80000:   # Excel serial date
        return datetime(1899, 12, 30) + timedelta(days=float(v))
    s = str(v).strip()
    for fmt, n in (("%a %b %d %Y %H:%M:%S", 24), ("%Y-%m-%d %H:%M:%S", 19),
                   ("%Y-%m-%dT%H:%M:%S", 19), ("%Y-%m-%d", 10), ("%m/%d/%Y", 10), ("%b %d, %Y", 12)):
        try:
            return datetime.strptime(s[:n], fmt)
        except ValueError:
            continue
    return None


def last_comment(text):
    """Comments column is numbered newest-first: '20. ...   Created at: ... Created by: X'."""
    if not text:
        return ""
    m = re.split(r"\n(?=\d+\.\s)", text.strip())
    return m[0][:600] if m else ""


def kw_match(kw, text):
    """Keyword must start at a word boundary (avoids 'STO' matching 'cuSTOmer')."""
    return re.search(r"(?<![A-Za-z0-9])" + re.escape(kw.strip()), text or "", re.I) is not None


def classify(rec, rules, overrides):
    did = rec["id"]
    if did in overrides:
        return overrides[did], "Manual override"
    title = rec["title"]
    tokens = [t.strip() for t in title.split("_")]
    # 1) title prefix tokens, e.g. MC2_FTP_..., MC2_SCH_STM_..., MC2_P0202_...
    if len(tokens) > 1 and re.match(r"^MC\d?$", tokens[0].upper().split(" ")[0]):
        hits = []
        for t in tokens[1:4]:
            key = t.upper().split(" ")[0].split("-")[0]
            if key in rules["title_tokens"]:
                hits.append(rules["title_tokens"][key])
            m = re.match(r"^(P\d{2})\d{2}", key)
            if m and m.group(1) in rules["object_code_prefix"]:
                hits.append(rules["object_code_prefix"][m.group(1)])
        if hits:
            business = [h for h in hits if h != "MDM"]   # MDM is generic; prefer a business workstream
            return (business[0] if business else hits[0]), "Title prefix"
    for kw, ws in rules["tags"]:
        if kw_match(kw, rec["tags"]):
            return ws, "Tags"
    for kw, ws in rules["team"]:
        if kw.lower() in rec["team"].lower():
            return ws, "Team"
    for kw, ws in rules["title_keywords"]:
        if kw_match(kw, title):
            return ws, "Title keyword"
    return rules.get("fallback", "CROSSSTREAM/OTHERS"), "Not mapped"


def open_workbook(path):
    try:
        return openpyxl.load_workbook(path, read_only=True, data_only=True)
    except TypeError:
        # Some re-saved files carry a stylesheet openpyxl cannot parse; values are still readable.
        import openpyxl.reader.excel as rx
        orig = rx.apply_stylesheet
        rx.apply_stylesheet = lambda archive, wb: wb
        try:
            return openpyxl.load_workbook(path, read_only=True, data_only=True)
        finally:
            rx.apply_stylesheet = orig


def find_sheet(wb):
    for ws in wb.worksheets:
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
            heads = [norm(c) for c in row]
            if "ID" in heads and "Title" in heads and "Priority" in heads:
                return ws, r_idx, heads
    raise ValueError("No sheet with columns 'ID', 'Title' and 'Priority' was found. "
                     "Please use the CALM Defects list 'Export to Excel' file.")


def read_excel(path, rules, overrides, url_template="", dm_scopes=None, qcfg=None):
    """Read via a temp copy: works while the file is open in Excel and never modifies it."""
    tmpdir = tempfile.mkdtemp(prefix="dm_")
    tmp = os.path.join(tmpdir, "snapshot.xlsx")
    shutil.copy2(path, tmp)
    try:
        wb = open_workbook(tmp)
        try:
            return _read_rows(wb, rules, overrides, url_template, dm_scopes, qcfg)
        finally:
            wb.close()
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def view_of(scope, dm_scopes):
    s = (scope or "").strip()
    if not s:
        return "BLANK"
    return "DM" if s.upper() in dm_scopes else "SIT2"


def _read_rows(wb, rules, overrides, url_template, dm_scopes=None, qcfg=None):
    dm_scopes = {x.strip().upper() for x in (dm_scopes or ["MOCK1", "MOCK2"])}
    ws, header_row, heads = find_sheet(wb)
    col = {h: i for i, h in enumerate(heads) if h}

    def g(row, name):
        i = col.get(name)
        return row[i] if i is not None and i < len(row) else None

    closed = {s.lower() for s in rules.get("closed_statuses", [])}
    recs = []
    for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
        did = norm(g(row, "ID"))
        if not did:
            continue
        created = parse_dt(g(row, "Created On"))
        changed = parse_dt(g(row, "Changed On"))
        planned = parse_dt(g(row, "Planned Completion"))
        actual = parse_dt(g(row, "Actual Completion Date"))
        dstatus = norm(g(row, "Defect Status")) or norm(g(row, "Status"))
        rec = {
            "id": did,
            "title": norm(g(row, "Title")),
            "scope": norm(g(row, "Scope")),
            "priority": norm(g(row, "Priority")),
            "status": norm(g(row, "Status")),
            "defect_status": dstatus,
            "team": re.sub(r"^\[[^\]]*\]\s*", "", norm(g(row, "Team"))),
            "tags": norm(g(row, "Tags")).replace("\n", " | "),
            "responsible": clean_person(g(row, "Responsible")),
            "involved": norm(g(row, "Involved Parties")).replace("\n", ", "),
            "classification": norm(g(row, "Classification")),
            "planned_completion": planned.strftime("%Y-%m-%d") if planned else "",
            "description": norm(g(row, "Description"))[:1500],
            "last_comment": last_comment(norm(g(row, "Comments"))),
            "created_by": norm(g(row, "Created By")),
            "created_on": created.strftime("%Y-%m-%d %H:%M") if created else "",
            "changed_by": norm(g(row, "Changed By")),
            "changed_on": changed.strftime("%Y-%m-%d %H:%M") if changed else "",
        }
        rec["url"] = url_template.replace("{id}", did) if url_template else ""
        if rec["priority"] not in PRIORITIES:
            rec["priority_raw"] = rec["priority"]
            rec["priority"] = "Not Set"
        rec["is_open"] = dstatus.lower() not in closed
        rec["view"] = view_of(rec["scope"], dm_scopes)
        # Closed date: Actual Completion Date; fallback Changed On (flagged in Data Quality)
        rec["closed_date"], rec["closed_src"] = "", ""
        if not rec["is_open"]:
            if actual:
                rec["closed_date"], rec["closed_src"] = actual.strftime("%Y-%m-%d"), "Actual Completion Date"
            elif changed:
                rec["closed_date"], rec["closed_src"] = changed.strftime("%Y-%m-%d"), "Changed On (fallback)"
            else:
                rec["closed_src"] = "Unknown"
        if rec["view"] == "DM":
            rec["workstream"], rec["ws_source"] = classify(rec, rules, overrides)
        elif rec["view"] == "SIT2":
            rec["workstream"], rec["ws_source"] = rec["scope"], "Scope"
        else:
            rec["workstream"], rec["ws_source"] = "(Scope blank)", "Scope blank"
        rec["release"] = norm(g(row, "Release"))
        rec["subclass"] = norm(g(row, "Sub-Classifications"))
        rec["qc"] = None
        if qcfg:
            rec["qc"] = dq.evaluate({
                "is_open": rec["is_open"], "title": rec["title"], "scope": rec["scope"],
                "status": dstatus, "priority": norm(g(row, "Priority")), "release": rec["release"],
                "team": rec["team"], "responsible": rec["responsible"], "tags_raw": norm(g(row, "Tags")),
                "workstream_raw": norm(g(row, "Workstream")), "classification": rec["classification"],
                "subclass": rec["subclass"],
                "created": (created or parse_dt(g(row, "Start"))).date() if (created or parse_dt(g(row, "Start"))) else None,
                "changed": changed.date() if changed else None,
                "planned": planned.date() if planned else None}, qcfg, rec["view"])
        recs.append(rec)
    return recs


def file_hash(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ----------------------------------------------------------------- snapshots
def store_snapshot(fhash, fname, as_of, recs):
    with db() as con:
        r = con.execute("SELECT id FROM snapshots WHERE file_hash=?", (fhash,)).fetchone()
        if r:
            return r["id"], False
        cur = con.execute(
            "INSERT INTO snapshots(file_hash,file_name,as_of,imported_at,row_count) VALUES(?,?,?,?,?)",
            (fhash, fname, as_of, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), len(recs)))
        sid = cur.lastrowid
        con.executemany(
            "INSERT OR REPLACE INTO snapshot_defects(snapshot_id,defect_id,title,priority,defect_status,"
            "workstream,is_open,view,scope,closed_date) VALUES(?,?,?,?,?,?,?,?,?,?)",
            [(sid, x["id"], x["title"], x["priority"], x["defect_status"], x["workstream"],
              1 if x["is_open"] else 0, x["view"], x["scope"], x["closed_date"]) for x in recs])
        return sid, True


def list_snapshots():
    with db() as con:
        rows = con.execute("SELECT * FROM snapshots ORDER BY as_of, id").fetchall()
        out = []
        for r in rows:
            d = dict(r)
            d.pop("file_hash", None)
            stats = con.execute(
                "SELECT COALESCE(view,'DM') view, workstream, priority, COUNT(*) c FROM snapshot_defects "
                "WHERE snapshot_id=? AND is_open=1 GROUP BY 1, workstream, priority", (r["id"],)).fetchall()
            d["open_by"] = [dict(s) for s in stats]
            d["open_total"] = sum(s["c"] for s in stats)
            out.append(d)
        return out


def snapshot_defects(sid, view=None):
    with db() as con:
        rows = con.execute("SELECT * FROM snapshot_defects WHERE snapshot_id=?"
                           + (" AND COALESCE(view,'DM')=?" if view else ""),
                           (sid, view) if view else (sid,)).fetchall()
        return {r["defect_id"]: dict(r) for r in rows}


def get_overrides():
    with db() as con:
        return {r["defect_id"]: r["workstream"] for r in con.execute("SELECT * FROM overrides")}


def build_payload(force=False):
    cfg = load_config()
    path = normalise_path(cfg.get("excel_path", ""))
    if not path:
        return {"ok": False, "error": "NO_SOURCE", "message": "Excel data source is not configured.",
                "version": APP_VERSION}
    if not os.path.exists(path):
        return {"ok": False, "error": "NOT_FOUND", "message": f"File not found: {path}", "version": APP_VERSION}
    mtime = os.path.getmtime(path)
    key = (path, mtime, os.path.getmtime(RULES_FILE), os.path.getmtime(CONFIG_FILE),
           os.path.getmtime(QUALITY_FILE), date.today().isoformat())
    with LOCK:
        if not force and CACHE["key"] == key and CACHE["payload"]:
            return CACHE["payload"]
        rules = load_rules()
        qcfg = load_quality()
        recs = read_excel(path, rules, get_overrides(), cfg.get("calm_url_template", ""), cfg.get("dm_scopes"), qcfg)
        as_of = datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S")
        sid, is_new = store_snapshot(file_hash(path), os.path.basename(path), as_of, recs)
        payload = {
            "ok": True,
            "version": APP_VERSION,
            "source": {"path": path, "file_name": os.path.basename(path), "as_of": as_of,
                       "read_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                       "snapshot_id": sid, "snapshot_created": is_new, "rows": len(recs)},
            "config": cfg,
            "rules": {"workstreams": rules["workstreams"], "fallback": rules.get("fallback"),
                      "rag": rules.get("rag", {}), "stale_days": rules.get("stale_days", 7)},
            "quality": {"reference": dq.reference(qcfg), "today": date.today().isoformat(),
                        "stale_after_days": qcfg.get("stale_after_days", 7),
                        "unassigned_error_after_days": qcfg.get("unassigned_error_after_days", 2),
                        "release_check_created_from": qcfg.get("release_check_created_from", "")},
            "defects": recs,
        }
        CACHE["key"], CACHE["payload"] = key, payload
        return payload


def compare(current_sid, base_sid, view=None):
    cur = snapshot_defects(current_sid, view)
    base = snapshot_defects(base_sid, view) if base_sid else {}
    cur_open = {k for k, v in cur.items() if v["is_open"]}
    base_open = {k for k, v in base.items() if v["is_open"]}
    closed = []
    for k in sorted(base_open - cur_open):
        b = base[k]
        reason = ("Status: " + cur[k]["defect_status"]) if k in cur else "No longer in export"
        closed.append({"id": k, "title": b["title"], "priority": b["priority"],
                       "workstream": b["workstream"], "reason": reason})
    prio_changes = [{"id": k, "from": base[k]["priority"], "to": cur[k]["priority"]}
                    for k in cur_open & base_open if cur[k]["priority"] != base[k]["priority"]]
    return {"new_ids": sorted(cur_open - base_open), "closed": closed, "priority_changes": prio_changes}


# ----------------------------------------------------------------- Outlook draft
PS_DRAFT = (
    "$ErrorActionPreference='Stop'; "
    "$o = New-Object -ComObject Outlook.Application; "
    "$m = $o.CreateItem(0); "
    "$m.To = $env:DM_TO; "
    "if ($env:DM_CC) { $m.CC = $env:DM_CC }; "
    "$m.Subject = $env:DM_SUBJECT; "
    "$body = Get-Content -Path $env:DM_BODYFILE -Raw -Encoding UTF8; "
    "$m.Display($false); "
    "$sig = $m.HTMLBody; "
    "$pos = $sig.ToLower().IndexOf('<body'); "
    "if ($pos -ge 0) { $end = $sig.IndexOf('>', $pos) + 1; $m.HTMLBody = $sig.Insert($end, $body) } "
    "else { $m.HTMLBody = $body }; "
    "[void]$m.Recipients.ResolveAll(); "
    "$m.Save(); "
    "$bad = @(); foreach ($r in $m.Recipients) { if (-not $r.Resolved) { $bad += $r.Name } }; "
    "Write-Output ('DRAFT_OK|' + ($bad -join ';'))"
)


def resolve_recipients(names, email_map):
    out, seen = [], set()
    for n in names:
        for part in re.split(r"[;,\n]+", n or ""):
            part = part.strip()
            if not part:
                continue
            v = part if "@" in part else email_map.get(clean_person(part).lower(), clean_person(part))
            if v.lower() not in seen:
                seen.add(v.lower())
                out.append(v)
    return out


def create_outlook_draft(to_names, cc_names, subject, html):
    if platform.system() != "Windows":
        raise RuntimeError("Outlook draft needs Windows + Outlook desktop. Use 'Copy' or 'mailto' instead.")
    email_map = load_email_map()
    to_list = resolve_recipients(to_names, email_map)
    cc_list = resolve_recipients(cc_names, email_map)
    fd, body_path = tempfile.mkstemp(prefix="dm_mail_", suffix=".html")
    os.close(fd)
    with open(body_path, "w", encoding="utf-8") as f:
        f.write(html)
    env = dict(os.environ)
    env.update({"DM_TO": "; ".join(to_list), "DM_CC": "; ".join(cc_list),
                "DM_SUBJECT": subject, "DM_BODYFILE": body_path})
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", PS_DRAFT],
                           env=env, capture_output=True, text=True, timeout=90,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    finally:
        try:
            os.remove(body_path)
        except OSError:
            pass
    out = (r.stdout or "").strip()
    if r.returncode != 0 or "DRAFT_OK" not in out:
        raise RuntimeError((r.stderr or out or "PowerShell/Outlook failed").strip()[-800:])
    unresolved = [x for x in out.split("DRAFT_OK|", 1)[1].split(";") if x.strip()]
    return {"to": to_list, "cc": cc_list, "unresolved": unresolved}


# ----------------------------------------------------------------- HTTP
class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass

    def _json(self, obj, code=200):
        body = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _body(self):
        n = int(self.headers.get("Content-Length", "0") or 0)
        return json.loads(self.rfile.read(n).decode("utf-8") or "{}") if n else {}

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        try:
            if u.path in ("/", "/index.html"):
                with open(HTML_FILE, "rb") as f:
                    body = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
            elif u.path == "/favicon.ico":
                self.send_response(204)
                self.end_headers()
            elif u.path == "/api/ping":
                self._json({"ok": True, "app": APP_NAME, "version": APP_VERSION, "folder": APP_DIR})
            elif u.path == "/api/status":
                pass_q = os.path.getmtime(QUALITY_FILE)
                p = normalise_path(load_config().get("excel_path", ""))
                self._json({"ok": True, "version": APP_VERSION,
                            "mtime": os.path.getmtime(p) if p and os.path.exists(p) else None,
                            "rules_mtime": os.path.getmtime(RULES_FILE) + pass_q})
            elif u.path == "/api/data":
                self._json(build_payload(force=q.get("force", ["0"])[0] == "1"))
            elif u.path == "/api/snapshots":
                self._json({"ok": True, "snapshots": list_snapshots()})
            elif u.path == "/api/compare":
                cur = int(q.get("current", ["0"])[0])
                base = q.get("base", [""])[0]
                view = q.get("view", [""])[0] or None
                self._json({"ok": True, **compare(cur, int(base) if base else None, view)})
            elif u.path == "/api/config":
                self._json({"ok": True, "config": load_config()})
            else:
                self._json({"ok": False, "message": "Not found"}, 404)
        except Exception as e:
            self._json({"ok": False, "error": "SERVER", "message": f"{type(e).__name__}: {e}"}, 500)

    def do_POST(self):
        u = urlparse(self.path)
        try:
            data = self._body()
        except Exception:
            return self._json({"ok": False, "message": "Invalid JSON"}, 400)
        try:
            if u.path == "/api/shutdown":
                self._json({"ok": True})
                threading.Thread(target=lambda: SERVER["srv"] and SERVER["srv"].shutdown(), daemon=True).start()
            elif u.path == "/api/config":
                cfg = load_config()
                if "excel_path" in data:
                    p = normalise_path(str(data["excel_path"]))
                    if p:
                        if not os.path.exists(p):
                            return self._json({"ok": False, "message": f"File not found: {p}"}, 400)
                        if not p.lower().endswith((".xlsx", ".xlsm")):
                            return self._json({"ok": False, "message": "Please select an .xlsx file."}, 400)
                        try:
                            read_excel(p, load_rules(), {}, "", cfg.get("dm_scopes"))
                        except Exception as e:
                            return self._json({"ok": False, "message": f"Cannot read Excel: {e}"}, 400)
                    cfg["excel_path"] = p
                for k in ("calm_url_template", "report_weekdays", "default_view", "forecast_window_days"):
                    if k in data:
                        cfg[k] = data[k]
                if isinstance(data.get("dm_scopes"), list):
                    cfg["dm_scopes"] = [str(x).strip().upper() for x in data["dm_scopes"] if str(x).strip()] or ["MOCK1", "MOCK2"]
                if isinstance(data.get("views"), dict):
                    for k, v in data["views"].items():
                        if isinstance(v, dict):
                            v = dict(v)
                            if "aging_days" in v:
                                try:
                                    n = int(v["aging_days"])
                                except (TypeError, ValueError):
                                    return self._json({"ok": False, "message": "Aged threshold must be a whole number of days."}, 400)
                                if not 1 <= n <= 365:
                                    return self._json({"ok": False, "message": "Aged threshold must be between 1 and 365 days."}, 400)
                                v["aging_days"] = n
                            cfg["views"].setdefault(k, {}).update(v)
                if not cfg.get("calm_url_template"):
                    cfg["calm_url_template"] = CALM_URL_TEMPLATE
                if isinstance(data.get("email"), dict):
                    cfg["email"].update(data["email"])
                save_config(cfg)
                CACHE["key"] = None
                self._json({"ok": True, "config": cfg})
            elif u.path == "/api/draft":
                to = data.get("to") or []
                if not [t for t in to if str(t).strip()]:
                    return self._json({"ok": False, "message": "Please enter at least one recipient in To."}, 400)
                try:
                    res = create_outlook_draft(to, data.get("cc") or [], str(data.get("subject", "")),
                                               str(data.get("html", "")))
                except Exception as e:
                    return self._json({"ok": False, "message": str(e)})
                self._json({"ok": True, **res})
            elif u.path == "/api/snapshot/official":
                with db() as con:
                    con.execute("UPDATE snapshots SET is_official=? WHERE id=?",
                                (1 if data.get("official") else 0, int(data["id"])))
                self._json({"ok": True})
            elif u.path == "/api/snapshot/delete":
                with db() as con:
                    con.execute("DELETE FROM snapshot_defects WHERE snapshot_id=?", (int(data["id"]),))
                    con.execute("DELETE FROM snapshots WHERE id=?", (int(data["id"]),))
                CACHE["key"] = None
                self._json({"ok": True})
            elif u.path == "/api/override":
                did, ws = str(data["id"]), str(data.get("workstream", "")).strip()
                with db() as con:
                    if ws:
                        con.execute("INSERT OR REPLACE INTO overrides VALUES(?,?,?)",
                                    (did, ws, datetime.now().isoformat(timespec="seconds")))
                        con.execute("UPDATE snapshot_defects SET workstream=? WHERE defect_id=? AND "
                                    "snapshot_id=(SELECT MAX(id) FROM snapshots)", (ws, did))
                    else:
                        con.execute("DELETE FROM overrides WHERE defect_id=?", (did,))
                CACHE["key"] = None
                self._json({"ok": True})
            else:
                self._json({"ok": False, "message": "Not found"}, 404)
        except Exception as e:
            self._json({"ok": False, "error": "SERVER", "message": f"{type(e).__name__}: {e}"}, 500)


# ----------------------------------------------------------------- start-up / replace old instance
def probe(port):
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/ping", timeout=2) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError:
        return {}
    except Exception:
        return None


def port_free(port):
    import socket
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    if platform.system() != "Windows":
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    try:
        s.bind(("127.0.0.1", port))
        return True
    except OSError:
        return False
    finally:
        s.close()


def kill_port_owner(port):
    if platform.system() != "Windows":
        return False
    try:
        out = subprocess.run(["netstat", "-ano", "-p", "TCP"], capture_output=True, text=True, timeout=15).stdout
    except Exception:
        return False
    pids = set()
    for line in out.splitlines():
        parts = line.split()
        if len(parts) >= 5 and parts[3].upper() == "LISTENING" and re.search(rf"[:.]{port}$", parts[1]):
            pids.add(parts[4])
    for pid in pids - {str(os.getpid()), "0"}:
        subprocess.run(["taskkill", "/PID", pid, "/F"], capture_output=True, text=True, timeout=15)
    return bool(pids)


def free_port_for_me(port):
    """Return True if we should start. Opens browser + returns False if the same version already runs."""
    info = probe(port)
    if info is None:          # nothing answers on the port -> just start
        return True
    if info and info.get("app") == APP_NAME and info.get("version") == APP_VERSION \
            and os.path.normcase(info.get("folder", "")) == os.path.normcase(APP_DIR):
        return False
    if info and info.get("app") not in (None, APP_NAME) and info.get("app") not in LEGACY_APP_NAMES:
        print(f"[ERROR] Port {port} is used by another tool: {info.get('app')} {info.get('version')}.")
        print(f"        Change \"port\" in dm_config.json (e.g. 8768) and start again.")
        input("Press Enter to close...")
        sys.exit(1)
    print(f"Port {port} is used by an older version ({info.get('app')} {info.get('version')}). "
          f"Replacing it with {APP_NAME} {APP_VERSION} ...")
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/shutdown", data=b"{}", method="POST",
                                     headers={"Content-Type": "application/json"})
        urllib.request.urlopen(req, timeout=3).read()
    except Exception:
        pass
    for _ in range(10):
        if port_free(port):
            return True
        time.sleep(0.3)
    kill_port_owner(port)
    for _ in range(15):
        if port_free(port):
            return True
        time.sleep(0.3)
    print(f"[ERROR] Port {port} is still in use. Close the old server window and try again.")
    input("Press Enter to close...")
    sys.exit(1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--port", type=int, default=None)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args()
    init_db()
    if not os.path.exists(CONFIG_FILE):
        save_config(load_config())
    port = a.port or int(load_config().get("port", 8767))
    url = f"http://127.0.0.1:{port}/"
    if not free_port_for_me(port):
        print(f"{APP_NAME} {APP_VERSION} is already running - opening {url}")
        if not a.no_browser:
            webbrowser.open(url)
        return
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", port), Handler)
    except OSError as e:
        print(f"[ERROR] Cannot use port {port}: {e}")
        print("        Another program uses this port. Change \"port\" in dm_config.json (e.g. 8768) and start again.")
        input("Press Enter to close...")
        sys.exit(1)
    SERVER["srv"] = srv
    print("=" * 64)
    print(f" {APP_NAME}  {APP_VERSION}")
    print(" Developed by Leon, Powered by AI")
    print(" Open: " + url)
    print(" History database: " + DB_FILE)
    print(" Keep this window open (minimised). Close it to stop the server.")
    print("=" * 64)
    if not a.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
