"""
HR Resume Platform  -  single file (Python Flask + HTML + CSS + JS)

Flow
  1. HR uploads a resume (PDF / DOCX / TXT)
  2. Python reads the resume and auto-extracts Name, Contact, Apply For,
     Experience, Current CTC, Expected CTC, Location
  3. HR checks / edits the values and clicks Save
  4. Resume -> Google Drive (link), row -> Google Sheet  (via Apps Script)
     (If Apps Script is not configured, it falls back to a local candidates.xlsx
      + local resumes/ folder so you can test immediately.)
  5. The remaining columns (interview rounds, remarks, joining date ...) are
     filled by HR in the "Candidates" tab and sync to the sheet automatically.
     Anything edited directly in the Google Sheet shows up in the dashboard too.

Run:  pip install -r requirements.txt   then   python app.py
"""
import io
import json
import os
import re
import threading
from datetime import datetime, date, time as dtime
from pathlib import Path

import requests
from flask import Flask, Response, jsonify, request, send_file, send_from_directory
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE = Path(__file__).resolve().parent

# ----------------------------------------------------------------------------
# Config  (.env file, environment variables, or config.json - in that priority)
# ----------------------------------------------------------------------------
def _load_dotenv(path):
    """Tiny .env reader (no extra package). Real environment variables win."""
    try:
        for line in path.read_text(encoding="utf-8-sig").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            k, v = k.strip(), v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            os.environ.setdefault(k, v)
    except FileNotFoundError:
        pass


_load_dotenv(BASE / ".env")

try:
    _FILE_CFG = json.loads((BASE / "config.json").read_text(encoding="utf-8"))
except Exception:
    _FILE_CFG = {}


def cfg(key, default=""):
    return (os.getenv(key.upper()) or str(_FILE_CFG.get(key, default)) or "").strip()


APPS_SCRIPT_URL = cfg("apps_script_url")
APPS_SCRIPT_TOKEN = cfg("apps_script_token")
SHEET_URL = cfg("sheet_url")
PORT = int(cfg("port", "5000") or 5000)
MAX_FILE_MB = 8

# key, sheet header  (order = column order in the sheet)
FIELDS = [
    ("sl", "SL NO"),
    ("name", "NAME"),
    ("contact", "CONTACT NO"),
    ("apply_for", "APPLY FOR"),
    ("resume", "RESUME"),
    ("experience", "Work Experience"),
    ("current_ctc", "Current Salary (CTC)"),
    ("expected_ctc", "Expected Salary (CTC)"),
    ("location", "Applied Location"),
    ("sel_int", "SELECTED FOR INTERVIEW"),
    ("int_date", "INTERVIEW DATE"),
    ("int_time", "INTERVIEW TIME"),
    ("attend", "ATTEND INTERVIEW"),
    ("remark1", "REMARK - 1"),
    ("sel_2nd", "SELECTED FOR 2ND ROUND"),
    ("int_date2", "INTERVIEW DATE (2ND)"),
    ("int_time2", "INTERVIEW TIME (2ND)"),
    ("attend2", "ATTEND INTERVIEW (2ND)"),
    ("final", "SELECTED / REJECTED"),
    ("joining", "JOINING DATE"),
]
KEYS = [k for k, _ in FIELDS]
HEADERS = [h for _, h in FIELDS]

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = (MAX_FILE_MB + 2) * 1024 * 1024


# ----------------------------------------------------------------------------
# Optional login (set hr_user / hr_pass in config.json)
# ----------------------------------------------------------------------------
@app.before_request
def _auth():
    user, pw = cfg("hr_user"), cfg("hr_pass")
    if not user:
        return None
    a = request.authorization
    if not a or a.username != user or a.password != pw:
        return Response("Login required", 401, {"WWW-Authenticate": 'Basic realm="HR Platform"'})
    return None


# ----------------------------------------------------------------------------
# Resume parsing
# ----------------------------------------------------------------------------
def extract_text(filename: str, data: bytes) -> str:
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    try:
        if ext == "pdf":
            from pypdf import PdfReader

            reader = PdfReader(io.BytesIO(data))
            return "\n".join((p.extract_text() or "") for p in reader.pages)
        if ext == "docx":
            import docx

            d = docx.Document(io.BytesIO(data))
            parts = [p.text for p in d.paragraphs]
            for t in d.tables:
                for row in t.rows:
                    for c in row.cells:
                        parts.append(c.text)
            return "\n".join(parts)
        if ext == "txt":
            return data.decode("utf-8", "ignore")
    except Exception as e:  # corrupted / encrypted file
        print("extract error:", e)
    return ""


CITIES = [
    "Kolkata", "Mumbai", "New Delhi", "Delhi", "Bengaluru", "Bangalore", "Hyderabad", "Chennai",
    "Pune", "Ahmedabad", "Noida", "Gurgaon", "Gurugram", "Jaipur", "Lucknow", "Kochi", "Siliguri",
    "Howrah", "Durgapur", "Bhubaneswar", "Patna", "Guwahati", "Indore", "Chandigarh", "Nagpur",
    "Coimbatore", "Surat", "Ranchi", "Bhopal", "Thane", "Navi Mumbai", "Asansol", "Kharagpur",
]
TITLE_WORDS = (
    "developer|engineer|manager|executive|analyst|designer|accountant|recruiter|intern|consultant|"
    "officer|administrator|specialist|associate|architect|tester|lead|assistant|coordinator|"
    "supervisor|technician|director|representative|telecaller|operator|writer|editor|marketer"
)


def guess_name(text: str, filename: str) -> str:
    m = re.search(r"(?im)^\s*(?:full\s*)?name\s*[:\-]\s*([A-Za-z][A-Za-z .'\-]{2,40})\s*$", text)
    if m:
        return m.group(1).strip().title()
    for line in [l.strip() for l in text.splitlines() if l.strip()][:14]:
        if re.search(r"@|\d|resume|curriculum|vitae|\bcv\b|profile|summary|objective|address|contact", line, re.I):
            continue
        words = line.split()
        if 2 <= len(words) <= 4 and all(re.fullmatch(r"[A-Za-z.'\-]+", w) for w in words):
            return line.title() if line.isupper() else line
    stem = Path(filename).stem
    stem = re.sub(r"(?i)resume|curriculum|vitae|\bcv\b|\(\d+\)", " ", stem)
    stem = re.sub(r"[_\-\.\d]+", " ", stem).strip()
    return stem.title()


def guess_phone(text: str) -> str:
    m = re.search(r"(?<!\d)(?:\+?91[\s\-]?|0)?([6-9]\d{4}[\s\-]?\d{5})(?!\d)", text)
    if m:
        return re.sub(r"\D", "", m.group(1))
    m = re.search(r"\+?\d[\d\s\-()]{8,16}\d", text)
    return re.sub(r"[^\d+]", "", m.group(0)) if m else ""


def guess_experience(text: str) -> str:
    best = None
    for line in text.splitlines():
        if not re.search(r"experience|\bexp\b", line, re.I):
            continue
        for m in re.finditer(
            r"(\d+(?:\.\d+)?)\s*\+?\s*(?:years?|yrs?)(?:\s*(?:and|&)?\s*(\d+)\s*(?:months?|mos?))?", line, re.I
        ):
            v = float(m.group(1)) + (int(m.group(2)) / 12 if m.group(2) else 0)
            if v <= 50 and (best is None or v > best):
                best = v
    if best:
        return f"{round(best, 1):g} Years"
    return "Fresher" if re.search(r"\bfresher\b", text, re.I) else ""


def _money(label_re: str, text: str) -> str:
    m = re.search(
        label_re + r"[^\d\n]{0,30}(\d[\d,]*(?:\.\d+)?)\s*(lpa|lacs?|lakhs?|l\b|k\b|per\s*month|pm)?",
        text,
        re.I,
    )
    if not m:
        return ""
    num = m.group(1).rstrip(",.")
    unit = (m.group(2) or "").lower()
    if unit in ("lpa", "lac", "lacs", "lakh", "lakhs", "l"):
        unit = "LPA"
    elif unit == "k":
        unit = "K"
    elif unit:
        unit = "per month"
    return f"{num} {unit}".strip()


def guess_location(text: str) -> str:
    m = re.search(
        r"(?im)^\s*(?:current\s+|preferred\s+|applied\s+)?(?:location|city)\s*[:\-]\s*(.{2,40})$", text
    )
    if m:
        return m.group(1).strip(" ,.")
    head = text[:2500]
    hits = [(head.lower().find(c.lower()), c) for c in CITIES if c.lower() in head.lower()]
    return min(hits)[1] if hits else ""


def guess_apply_for(text: str) -> str:
    m = re.search(
        r"(?im)^\s*(?:applying\s+for|apply\s+for|applied\s+for|position|post|desired\s+role|role|designation)"
        r"\s*[:\-]\s*(.{2,60})$",
        text,
    )
    if m:
        return m.group(1).strip(" ,.")
    for line in [l.strip() for l in text.splitlines() if l.strip()][:15]:
        if len(line.split()) <= 6 and re.search(rf"\b({TITLE_WORDS})\b", line, re.I) and not re.search(r"@|\d", line):
            return line.title() if line.isupper() else line
    return ""


def parse_resume(filename: str, data: bytes) -> dict:
    text = extract_text(filename, data)
    return {
        "text_found": bool(text.strip()),
        "name": guess_name(text, filename),
        "contact": guess_phone(text),
        "apply_for": guess_apply_for(text),
        "experience": guess_experience(text),
        "current_ctc": _money(r"(?:current\s*(?:ctc|salary|package|annual\s*salary)|\bcctc\b|\bc-ctc\b)", text),
        "expected_ctc": _money(r"(?:expected\s*(?:ctc|salary|package)|\bectc\b|\be-ctc\b)", text),
        "location": guess_location(text),
    }


# ----------------------------------------------------------------------------
# Storage : Google (Apps Script)  or  local Excel fallback
# ----------------------------------------------------------------------------
def use_google() -> bool:
    return bool(APPS_SCRIPT_URL)


def remote(action: str, payload: dict | None = None) -> dict:
    body = {"token": APPS_SCRIPT_TOKEN, "action": action, **(payload or {})}
    r = requests.post(
        APPS_SCRIPT_URL, data=json.dumps(body), headers={"Content-Type": "text/plain"}, timeout=120
    )
    try:
        j = r.json()
    except Exception:
        raise RuntimeError("Apps Script did not return JSON. Check the web-app URL / deployment access (Anyone).")
    if not j.get("ok"):
        raise RuntimeError(j.get("error", "Apps Script error"))
    return j


LOCAL_XLSX = BASE / "candidates.xlsx"
RESUME_DIR = BASE / "resumes"
_lock = threading.Lock()


def _open_local():
    if not LOCAL_XLSX.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Candidates"
        ws.append(HEADERS)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="3F3D9E")
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.freeze_panes = "C2"
        for i, h in enumerate(HEADERS, 1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = max(14, min(32, len(h) + 4))
        wb.save(LOCAL_XLSX)
    wb = load_workbook(LOCAL_XLSX)
    return wb, wb.active


def _cell(v):
    if v is None:
        return ""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, dtime):
        return v.strftime("%H:%M")
    return str(v)


def local_list():
    with _lock:
        _, ws = _open_local()
        rows = []
        for r in ws.iter_rows(min_row=2, values_only=True):
            if not any(r):
                continue
            rows.append({k: _cell(v) for k, v in zip(KEYS, r)})
        return rows


def local_add(data: dict, fname: str, fbytes: bytes | None):
    with _lock:
        wb, ws = _open_local()
        sls = [int(c.value) for c in ws["A"][1:] if str(c.value or "").isdigit()]
        sl = (max(sls) if sls else 0) + 1
        link = ""
        if fbytes:
            RESUME_DIR.mkdir(exist_ok=True)
            safe = re.sub(r"[^A-Za-z0-9._-]+", "_", fname)
            saved = f"{sl}_{safe}"
            (RESUME_DIR / saved).write_bytes(fbytes)
            link = request.host_url.rstrip("/") + "/resumes/" + saved
        row = [sl if k == "sl" else link if k == "resume" else data.get(k, "") for k in KEYS]
        ws.append(row)
        ws.cell(ws.max_row, KEYS.index("contact") + 1).number_format = "@"
        wb.save(LOCAL_XLSX)
        return {"sl": sl, "resume": link}


def local_update(sl: str, changes: dict):
    with _lock:
        wb, ws = _open_local()
        for r in range(2, ws.max_row + 1):
            if str(ws.cell(r, 1).value) == str(sl):
                for k, v in changes.items():
                    if k in KEYS and k not in ("sl", "resume"):
                        ws.cell(r, KEYS.index(k) + 1, v)
                wb.save(LOCAL_XLSX)
                return True
    return False


# ----------------------------------------------------------------------------
# API
# ----------------------------------------------------------------------------
@app.get("/")
def index():
    return Response(INDEX_HTML, mimetype="text/html")


@app.get("/api/status")
def status():
    return jsonify(
        mode="google" if use_google() else "local",
        sheet_url=SHEET_URL,
        fields=[{"k": k, "h": h} for k, h in FIELDS],
    )


@app.post("/api/parse")
def api_parse():
    f = request.files.get("resume")
    if not f:
        return jsonify(error="No file"), 400
    return jsonify(parse_resume(f.filename, f.read()))


@app.get("/api/candidates")
def api_list():
    try:
        rows = remote("list")["rows"] if use_google() else local_list()
        return jsonify(rows=rows)
    except Exception as e:
        return jsonify(error=str(e)), 500


@app.post("/api/candidates")
def api_add():
    f = request.files.get("resume")
    data = {k: (request.form.get(k) or "").strip() for k in KEYS if k not in ("sl", "resume")}
    if not data["name"]:
        return jsonify(error="Name is required"), 400
    fbytes = f.read() if f else None
    if fbytes and len(fbytes) > MAX_FILE_MB * 1024 * 1024:
        return jsonify(error=f"Resume larger than {MAX_FILE_MB} MB"), 400
    try:
        if use_google():
            import base64

            res = remote(
                "add",
                {
                    "data": data,
                    "file_name": f.filename if f else "",
                    "file_mime": (f.mimetype if f else "") or "application/octet-stream",
                    "file_b64": base64.b64encode(fbytes).decode() if fbytes else "",
                },
            )
            return jsonify(ok=True, sl=res.get("sl"), resume=res.get("resume"))
        res = local_add(data, f.filename if f else "", fbytes)
        return jsonify(ok=True, **res)
    except Exception as e:
        return jsonify(error=str(e)), 500


@app.patch("/api/candidates/<sl>")
def api_update(sl):
    changes = {k: str(v) for k, v in (request.get_json(silent=True) or {}).items() if k in KEYS}
    try:
        if use_google():
            remote("update", {"sl": sl, "changes": changes})
        elif not local_update(sl, changes):
            return jsonify(error="Row not found"), 404
        return jsonify(ok=True)
    except Exception as e:
        return jsonify(error=str(e)), 500


@app.get("/api/export")
def api_export():
    _open_local()
    return send_file(LOCAL_XLSX, as_attachment=True, download_name="candidates.xlsx")


@app.get("/favicon.ico")
def favicon():
    return Response(status=204)


@app.get("/resumes/<path:name>")
def resume_file(name):
    return send_from_directory(RESUME_DIR, name)


# ----------------------------------------------------------------------------
# Front-end (HTML + CSS + JS)
# ----------------------------------------------------------------------------
INDEX_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>HR Resume Platform</title>
<style>
:root{--bg:#f4f5fb;--card:#fff;--ink:#1f2340;--mute:#6b7085;--line:#e3e5f0;--pri:#4339c9;--pri2:#5b52e8;--ok:#14935b;--bad:#d1334a;--warn:#c98400}
*{box-sizing:border-box}
body{margin:0;font:14px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;background:var(--bg);color:var(--ink)}
header{background:linear-gradient(120deg,#2d2780,#4339c9);color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:650}
.badge{font-size:11px;padding:3px 9px;border-radius:99px;background:rgba(255,255,255,.18)}
.spacer{flex:1}
nav{display:flex;gap:6px;padding:14px 24px 0}
nav button{border:0;background:transparent;padding:9px 16px;border-radius:9px 9px 0 0;font-size:14px;cursor:pointer;color:var(--mute);font-weight:600}
nav button.on{background:var(--card);color:var(--pri)}
main{padding:0 24px 40px}
.panel{background:var(--card);border-radius:0 12px 12px 12px;padding:22px;box-shadow:0 1px 3px rgba(20,20,60,.08)}
.hidden{display:none!important}
.drop{border:2px dashed #b9b6f0;border-radius:14px;padding:34px 20px;text-align:center;cursor:pointer;background:#f8f8ff;transition:.15s}
.drop.over,.drop:hover{background:#eeedff;border-color:var(--pri2)}
.drop b{color:var(--pri)}
.drop small{display:block;color:var(--mute);margin-top:6px}
.fname{margin-top:10px;font-weight:600}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:14px;margin-top:20px}
label{display:block;font-size:12px;font-weight:650;color:var(--mute);margin-bottom:4px;text-transform:uppercase;letter-spacing:.03em}
input,select{width:100%;padding:9px 10px;border:1px solid var(--line);border-radius:8px;font:inherit;background:#fff;color:var(--ink)}
input:focus,select:focus{outline:2px solid #c9c6ff;border-color:var(--pri2)}
input.auto{background:#f1fff8;border-color:#a9e3c8}
.btn{background:var(--pri);color:#fff;border:0;padding:10px 20px;border-radius:9px;font:inherit;font-weight:650;cursor:pointer}
.btn:hover{background:var(--pri2)}.btn:disabled{opacity:.5;cursor:wait}
.btn.ghost{background:#eceaff;color:var(--pri)}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-top:20px}
.note{color:var(--mute);font-size:12px}
.warn{background:#fff7e0;color:#7a5600;padding:9px 12px;border-radius:8px;margin-top:14px;font-size:13px}
.toolbar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:14px}
.toolbar input,.toolbar select{width:auto;min-width:200px}
.tw{overflow:auto;max-height:calc(100vh - 250px);border:1px solid var(--line);border-radius:10px}
table{border-collapse:separate;border-spacing:0;min-width:2400px;width:100%}
th,td{padding:5px 6px;border-bottom:1px solid var(--line);border-right:1px solid #f0f1f7;white-space:nowrap;background:#fff}
thead th{position:sticky;top:0;z-index:3;font-size:11px;text-transform:uppercase;letter-spacing:.03em;text-align:left;padding:9px 8px;color:#fff}
thead tr.grp th{top:0;text-align:center;font-size:12px}
thead tr.hd th{top:33px}
.g1{background:#3f3d9e}.g2{background:#0f7c8f}.g3{background:#8a5a00}.g4{background:#14795a}
td input,td select{border:1px solid transparent;background:transparent;padding:6px 6px;min-width:90px;border-radius:6px}
td input:hover,td select:hover{border-color:var(--line);background:#fff}
td input[type=text]{min-width:130px}
td.sl{text-align:center;font-weight:700;color:var(--mute)}
tbody tr:hover td{background:#fafaff}
.pill{padding:2px 9px;border-radius:99px;font-weight:650;font-size:12px}
a.res{color:var(--pri);font-weight:650;text-decoration:none}
a.res:hover{text-decoration:underline}
td.saving{background:#fff9e0!important}td.saved{background:#e8fff3!important}td.err{background:#ffe9ec!important}
.cnt{color:var(--mute);margin-left:auto}
#toast{position:fixed;right:20px;bottom:20px;display:flex;flex-direction:column;gap:8px;z-index:99}
.t{background:#1f2340;color:#fff;padding:10px 16px;border-radius:9px;box-shadow:0 6px 20px rgba(0,0,0,.25);animation:in .2s}
.t.ok{background:var(--ok)}.t.er{background:var(--bad)}
@keyframes in{from{opacity:0;transform:translateY(8px)}to{opacity:1;transform:none}}
</style>
</head>
<body>
<header>
  <h1>📄 HR Resume Platform</h1>
  <span class="badge" id="mode">…</span>
  <span class="spacer"></span>
  <a id="sheetLink" class="btn ghost hidden" target="_blank" style="text-decoration:none">Open Google Sheet ↗</a>
  <a id="xlsLink" class="btn ghost hidden" href="/api/export" style="text-decoration:none">Download Excel ⬇</a>
</header>
<nav>
  <button id="tabU" class="on">⬆ Upload Resume</button>
  <button id="tabC">👥 Candidates</button>
</nav>
<main>
<section class="panel" id="pU">
  <div class="drop" id="drop">
    <div style="font-size:30px">📎</div>
    <div><b>Click to choose</b> or drag &amp; drop a resume here</div>
    <small>PDF, DOCX or TXT &middot; max 8 MB &middot; data is extracted automatically</small>
    <div class="fname" id="fname"></div>
    <input type="file" id="file" accept=".pdf,.docx,.txt,.doc" class="hidden">
  </div>
  <div class="warn hidden" id="scanWarn">Couldn't read any text from this file (scanned image or unsupported format). Please fill the details manually.</div>
  <div class="grid" id="form">
    <div><label>Name *</label><input id="f_name"></div>
    <div><label>Contact No</label><input id="f_contact"></div>
    <div><label>Apply For</label><input id="f_apply_for" list="roles"></div>
    <div><label>Work Experience</label><input id="f_experience" placeholder="e.g. 3.5 Years"></div>
    <div><label>Current Salary (CTC)</label><input id="f_current_ctc" placeholder="e.g. 4.2 LPA"></div>
    <div><label>Expected Salary (CTC)</label><input id="f_expected_ctc" placeholder="e.g. 6 LPA"></div>
    <div><label>Applied Location</label><input id="f_location"></div>
  </div>
  <datalist id="roles"></datalist>
  <div class="row">
    <button class="btn" id="save">Save to Sheet &amp; Drive</button>
    <button class="btn ghost" id="clear">Clear</button>
    <span class="note">Green fields were auto-detected &mdash; please verify before saving.</span>
  </div>
</section>

<section class="panel hidden" id="pC">
  <div class="toolbar">
    <input id="q" placeholder="🔍 Search name, phone, role, location…">
    <select id="stage">
      <option value="">All stages</option><option value="new">New (not shortlisted)</option>
      <option value="r1">Round 1 selected</option><option value="r2">Round 2 selected</option>
      <option value="Selected">Final: Selected</option><option value="Rejected">Final: Rejected</option>
    </select>
    <button class="btn ghost" id="reload">↻ Refresh</button>
    <span class="cnt" id="cnt"></span>
  </div>
  <div class="tw"><table id="tbl"><thead></thead><tbody></tbody></table></div>
  <p class="note">Changes save automatically and appear in the spreadsheet. Edits made directly in the sheet show here after Refresh (auto-refresh every 30 s).</p>
</section>
</main>
<div id="toast"></div>

<script>
const $ = s => document.querySelector(s);
const YN = ['', 'Yes', 'No', 'Hold'];
const COLS = [
  {k:'sl',h:'SL NO',t:'ro',g:1},{k:'name',h:'Name',g:1},{k:'contact',h:'Contact No',g:1},{k:'apply_for',h:'Apply For',g:1},
  {k:'resume',h:'Resume',t:'link',g:1},{k:'experience',h:'Work Experience',g:1},{k:'current_ctc',h:'Current CTC',g:1},
  {k:'expected_ctc',h:'Expected CTC',g:1},{k:'location',h:'Applied Location',g:1},
  {k:'sel_int',h:'Selected for Interview',t:'sel',o:YN,g:2},{k:'int_date',h:'Interview Date',t:'date',g:2},
  {k:'int_time',h:'Interview Time',t:'time',g:2},{k:'attend',h:'Attended?',t:'sel',o:['','Yes','No','Rescheduled'],g:2},
  {k:'remark1',h:'Remark - 1',g:2},
  {k:'sel_2nd',h:'Selected for 2nd Round',t:'sel',o:YN,g:3},{k:'int_date2',h:'Interview Date',t:'date',g:3},
  {k:'int_time2',h:'Interview Time',t:'time',g:3},{k:'attend2',h:'Attended?',t:'sel',o:['','Yes','No','Rescheduled'],g:3},
  {k:'final',h:'Selected / Rejected',t:'sel',o:['','Selected','Rejected','On Hold'],g:4},{k:'joining',h:'Joining Date',t:'date',g:4}
];
const GROUPS = {1:['Candidate Details (auto from resume)',9],2:['Round 1',5],3:['Round 2',4],4:['Final',2]};
let rows = [], busy = 0;

const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
function toast(msg, cls=''){const d=document.createElement('div');d.className='t '+cls;d.textContent=msg;$('#toast').appendChild(d);setTimeout(()=>d.remove(),3500)}
async function api(url, opt){
  const r = await fetch(url, opt); let j = {};
  try{ j = await r.json() }catch(e){}
  if(!r.ok) throw new Error(j.error || ('HTTP '+r.status));
  return j;
}

/* ---------- tabs ---------- */
function tab(c){ $('#pU').classList.toggle('hidden',c); $('#pC').classList.toggle('hidden',!c);
  $('#tabU').classList.toggle('on',!c); $('#tabC').classList.toggle('on',c); if(c) load(); }
$('#tabU').onclick = () => tab(false); $('#tabC').onclick = () => tab(true);

/* ---------- upload / parse ---------- */
const FORM = ['name','contact','apply_for','experience','current_ctc','expected_ctc','location'];
let chosen = null;
const drop = $('#drop');
drop.onclick = () => $('#file').click();
drop.ondragover = e => { e.preventDefault(); drop.classList.add('over') };
drop.ondragleave = () => drop.classList.remove('over');
drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); if(e.dataTransfer.files[0]) pick(e.dataTransfer.files[0]) };
$('#file').onchange = e => e.target.files[0] && pick(e.target.files[0]);

async function pick(f){
  if(f.size > 8*1024*1024) return toast('File is larger than 8 MB','er');
  chosen = f; $('#fname').textContent = '📄 ' + f.name + ' — reading…';
  const fd = new FormData(); fd.append('resume', f);
  try{
    const d = await api('/api/parse', {method:'POST', body:fd});
    $('#scanWarn').classList.toggle('hidden', d.text_found);
    FORM.forEach(k => { const el=$('#f_'+k); el.value = d[k] || ''; el.classList.toggle('auto', !!d[k]); });
    $('#fname').textContent = '📄 ' + f.name + ' — data extracted ✔';
  }catch(e){ toast(e.message,'er'); $('#fname').textContent = '📄 ' + f.name; }
}
FORM.forEach(k => $('#f_'+k).addEventListener('input', e => e.target.classList.remove('auto')));

function clearForm(){ chosen=null; $('#file').value=''; $('#fname').textContent=''; $('#scanWarn').classList.add('hidden');
  FORM.forEach(k => { const el=$('#f_'+k); el.value=''; el.classList.remove('auto'); }); }
$('#clear').onclick = clearForm;

$('#save').onclick = async () => {
  if(!chosen) return toast('Please choose a resume file first','er');
  if(!$('#f_name').value.trim()) return toast('Name is required','er');
  const fd = new FormData(); fd.append('resume', chosen);
  FORM.forEach(k => fd.append(k, $('#f_'+k).value));
  const b = $('#save'); b.disabled = true; b.textContent = 'Uploading… please wait';
  try{
    const r = await api('/api/candidates', {method:'POST', body:fd});
    toast('Saved ✔  SL NO ' + r.sl, 'ok'); clearForm(); tab(true);
  }catch(e){ toast(e.message,'er') }
  b.disabled = false; b.textContent = 'Save to Sheet & Drive';
};

/* ---------- candidates table ---------- */
function buildHead(){
  let g = '<tr class="grp">', h = '<tr class="hd">';
  for(const id in GROUPS) g += `<th colspan="${GROUPS[id][1]}" class="g${id}">${GROUPS[id][0]}</th>`;
  COLS.forEach(c => h += `<th class="g${c.g}">${c.h}</th>`);
  $('#tbl thead').innerHTML = g + '</tr>' + h + '</tr>';
}
function cellHtml(c, r){
  const v = r[c.k] ?? '';
  if(c.t === 'ro') return `<td class="sl">${esc(v)}</td>`;
  if(c.t === 'link') return `<td>${v ? `<a class="res" target="_blank" rel="noopener" href="${esc(v)}">View ↗</a>` : '—'}</td>`;
  const at = `data-sl="${esc(r.sl)}" data-k="${c.k}"`;
  if(c.t === 'sel'){
    const o = c.o.map(x => `<option ${x===v?'selected':''}>${esc(x)}</option>`).join('');
    const extra = v && !c.o.includes(v) ? `<option selected>${esc(v)}</option>` : '';
    return `<td><select ${at}>${o}${extra}</select></td>`;
  }
  return `<td><input type="${c.t||'text'}" ${at} value="${esc(v)}"></td>`;
}
function stageOf(r){
  if(r.final==='Selected') return 'Selected'; if(r.final==='Rejected') return 'Rejected';
  if(r.sel_2nd==='Yes') return 'r2'; if(r.sel_int==='Yes') return 'r1'; return 'new';
}
function render(){
  const q = $('#q').value.toLowerCase(), st = $('#stage').value;
  const list = rows.filter(r => (!q || [r.name,r.contact,r.apply_for,r.location,r.experience].join(' ').toLowerCase().includes(q))
                              && (!st || stageOf(r) === st));
  $('#tbl tbody').innerHTML = list.map(r => '<tr>' + COLS.map(c => cellHtml(c, r)).join('') + '</tr>').join('')
    || `<tr><td colspan="${COLS.length}" style="padding:30px;text-align:center;color:#6b7085">No candidates yet</td></tr>`;
  $('#cnt').textContent = list.length + ' of ' + rows.length + ' candidates';
}
async function load(){
  try{ rows = (await api('/api/candidates')).rows; render(); }
  catch(e){ toast(e.message,'er') }
}
$('#reload').onclick = load; $('#q').oninput = render; $('#stage').onchange = render;

$('#tbl tbody').addEventListener('change', async e => {
  const el = e.target, sl = el.dataset.sl, k = el.dataset.k; if(!k) return;
  const td = el.closest('td'); td.className = 'saving'; busy++;
  try{
    await api('/api/candidates/' + encodeURIComponent(sl), {method:'PATCH',
      headers:{'Content-Type':'application/json'}, body: JSON.stringify({[k]: el.value})});
    const r = rows.find(x => String(x.sl) === String(sl)); if(r) r[k] = el.value;
    td.className = 'saved'; setTimeout(() => td.className = '', 900);
  }catch(err){ td.className = 'err'; toast('Not saved: ' + err.message, 'er') }
  busy--;
});

setInterval(() => { if(!$('#pC').classList.contains('hidden') && !busy
  && !document.activeElement.closest('#tbl')) load(); }, 30000);

/* ---------- init ---------- */
(async () => {
  buildHead();
  try{
    const s = await api('/api/status');
    $('#mode').textContent = s.mode === 'google' ? '● Connected: Google Sheet + Drive' : '● Local test mode (candidates.xlsx)';
    if(s.mode === 'google' && s.sheet_url){ $('#sheetLink').href = s.sheet_url; $('#sheetLink').classList.remove('hidden'); }
    if(s.mode === 'local') $('#xlsLink').classList.remove('hidden');
  }catch(e){}
  $('#roles').innerHTML = ['Software Developer','Accountant','HR Executive','Sales Executive','Telecaller','Business Analyst','Designer','Operations Manager']
    .map(x => `<option value="${x}">`).join('');
})();
</script>
</body>
</html>
"""

if __name__ == "__main__":
    print(f"\n  HR Resume Platform -> http://localhost:{PORT}")
    print("  Mode:", "Google Sheet + Drive" if use_google() else "LOCAL test mode (candidates.xlsx)\n")
    app.run(host="0.0.0.0", port=PORT, debug=False)
