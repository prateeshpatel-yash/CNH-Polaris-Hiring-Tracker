"""
CNH Polaris Hiring Tracker - Backend Server
Run with: python server.py
API runs on: http://localhost:5000

Single Excel output: data/rmg_tracker.xlsx
  Sheet 1 — Positions     : one row per position
  Sheet 2 — Step Tracker  : one row per step per candidate
  Sheet 3 — Candidates    : per-candidate summary rows
  Sheet 4 — Summary       : overall stats
"""

import os
import json
import re
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from datetime import datetime
from flask import Flask, jsonify, request, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── App setup ────────────────────────────────────────────────────────────────
app = Flask(__name__)
PORT = 5000

DATA_DIR      = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
TRACKER_FILE  = os.path.join(DATA_DIR, "rmg_tracker.xlsx")
CANDIDATE_FILE= os.path.join(DATA_DIR, "candidates.json")  # sidecar for candidateStatuses
EMAIL_CFG_FILE= os.path.join(DATA_DIR, "email_config.json")  # SMTP settings
PEOPLE_FILE   = os.path.join(DATA_DIR, "people.json")          # TAC POC & Panel lists

POSITION_COLS = [
    "id", "role", "positions", "account", "location", "receivedDate",
    "rrfId", "techStack", "jobDescription", "tacPoc", "panel",
    "priority", "notes", "color", "createdAt"
]

STEP_TEMPLATE = [
    {"id": 1,  "day": 1,  "title": "Requirement Initiation",                       "owner": "Praveen Kumar",  "type": "action"},
    {"id": 2,  "day": 2,  "title": "Email RMG Team for Internal Candidate",        "owner": "Prateesh Patel", "type": "action"},
    {"id": 3,  "day": 2,  "title": "Create RRFid for Tracking",                    "owner": "Ranjeet",        "type": "action"},
    {"id": 4,  "day": 2,  "title": "RRFid Approval by Account Manager",            "owner": "Shreyas",        "type": "action"},
    {"id": 5,  "day": 3,  "title": "Is Internal Candidate Available?",             "owner": "",               "type": "decision"},
    {"id": 6,  "day": 3,  "title": "RRFid Approval by BUH Head",                   "owner": "Shailendra Ji",  "type": "action"},
    {"id": 7,  "day": 4,  "title": "Block Candidate in the System",                "owner": "Ranjeet",        "type": "action"},
    {"id": 8,  "day": 4,  "title": "Interview by Project Team",                    "owner": "Prateesh Patel", "type": "action"},
    {"id": 9,  "day": 4,  "title": "RRFid Approval by Vertical Head",              "owner": "",               "type": "action"},
    {"id": 10, "day": 5,  "title": "Candidate Fit for Requirement?",               "owner": "",               "type": "decision"},
    {"id": 11, "day": 5,  "title": "Schedule Client Interview",                    "owner": "Praveen Kumar",  "type": "action"},
    {"id": 12, "day": 6,  "title": "Client Approved Internal Candidate?",          "owner": "",               "type": "decision"},
    {"id": 13, "day": 6,  "title": "Initiate External Hiring",                     "owner": "Prateesh Patel", "type": "action"},
    {"id": 14, "day": 7,  "title": "Send Position Details to TAC Team",            "owner": "Prateesh Patel", "type": "action"},
    {"id": 15, "day": 7,  "title": "TAC Team Sends Profiles for Screening",        "owner": "TAC Team POC",   "type": "action"},
    {"id": 16, "day": 8,  "title": "Reply to TAC for L1 Interview Scheduling",     "owner": "Prateesh Patel", "type": "action"},
    {"id": 17, "day": 8,  "title": "Provide Interview Slots for L1",               "owner": "Ranjeet",        "type": "action"},
    {"id": 18, "day": 8,  "title": "Candidate Fit for L1?",                        "owner": "",               "type": "decision"},
    {"id": 19, "day": 9,  "title": "Review L1 Interview Recording",                "owner": "Prateesh Patel", "type": "action"},
    {"id": 20, "day": 9,  "title": "Candidate Fit for L2 Round?",                  "owner": "Prateesh Patel", "type": "decision"},
    {"id": 21, "day": 9,  "title": "Schedule L2 Interview (Prateesh & Praveen)",   "owner": "Prateesh Patel", "type": "action"},
    {"id": 22, "day": 10, "title": "Candidate Fit for Customer Round?",             "owner": "Prateesh Patel", "type": "decision"},
    {"id": 23, "day": 10, "title": "Schedule Interview with Client",                "owner": "Praveen Kumar",  "type": "action"},
    {"id": 24, "day": 10, "title": "Client Feedback Positive?",                     "owner": "Praveen Kumar",  "type": "decision"},
    {"id": 25, "day": 11, "title": "Inform TAC Team on Selection / Rejection",      "owner": "Prateesh Patel", "type": "action"},
    {"id": 26, "day": 11, "title": "Allocate in System",                            "owner": "Ranjeet",        "type": "action"},
    {"id": 27, "day": 11, "title": "Close RRFid",                                   "owner": "Ranjeet",        "type": "action"},
]

# ── Excel styles ─────────────────────────────────────────────────────────────
H_FILL    = PatternFill("solid", fgColor="1E3A5F")
H_FONT    = Font(bold=True, color="FFFFFF", name="Arial", size=11)
SH_FILL   = PatternFill("solid", fgColor="2D5986")
SH_FONT   = Font(bold=True, color="FFFFFF", name="Arial", size=10)
ALT_FILL  = PatternFill("solid", fgColor="F0F4F8")
DONE_FILL = PatternFill("solid", fgColor="DCFCE7")
IP_FILL   = PatternFill("solid", fgColor="FEF9C3")
YES_FILL  = PatternFill("solid", fgColor="D1FAE5")
NO_FILL   = PatternFill("solid", fgColor="FEE2E2")
CENTER    = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT      = Alignment(horizontal="left",   vertical="center", wrap_text=True)
BORDER    = Border(
    left=Side(style="thin", color="D1D5DB"), right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),  bottom=Side(style="thin", color="D1D5DB"),
)

def _hrow(ws, row, cols, fill, font, height=22):
    for c, label in enumerate(cols, 1):
        cell = ws.cell(row=row, column=c, value=label)
        cell.fill, cell.font, cell.alignment, cell.border = fill, font, CENTER, BORDER
    ws.row_dimensions[row].height = height

def _title_row(ws, text, ncols, height=28):
    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
    c = ws["A1"]
    c.value      = text
    c.fill       = H_FILL
    c.font       = Font(bold=True, color="FFFFFF", name="Arial", size=13)
    c.alignment  = CENTER
    ws.row_dimensions[1].height = height

def _dcell(cell, alt=False, status=None):
    if   status in ("done", "yes"): cell.fill = DONE_FILL
    elif status == "no":            cell.fill = NO_FILL
    elif status == "in-progress":   cell.fill = IP_FILL
    elif alt:                       cell.fill = ALT_FILL
    cell.font, cell.alignment, cell.border = Font(name="Arial", size=10), LEFT, BORDER

def _colwidths(ws, mn=10, mx=55):
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=0)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(w + 3, mn), mx)

# ── Write single consolidated workbook ───────────────────────────────────────
def _write_workbook(positions, all_statuses, filepath=None):
    wb  = Workbook()
    now = datetime.now().strftime("%d %b %Y %H:%M")

    # ── Sheet 1: Positions ───────────────────────────────────────────────────
    ws_pos = wb.active
    ws_pos.title = "Positions"
    ws_pos.freeze_panes = "A3"

    POS_HEADERS = ["ID", "Role Title", "No. of Positions", "Account", "Location",
                   "Received Date", "RRFId", "Tech Stack", "Job Description",
                   "TAC POC", "Panel", "Priority", "Notes", "Color", "Created At"]
    _title_row(ws_pos, "CNH Polaris Hiring Tracker — Positions", len(POS_HEADERS))
    _hrow(ws_pos, 2, POS_HEADERS, SH_FILL, SH_FONT)

    for i, pos in enumerate(positions):
        r   = i + 3
        alt = (i % 2 == 1)
        vals = [str(pos.get("id", "")), pos.get("role", ""), pos.get("positions", ""),
                pos.get("account", ""), pos.get("location", ""), pos.get("receivedDate", ""),
                pos.get("rrfId", ""), pos.get("techStack", ""), pos.get("jobDescription", ""),
                pos.get("tacPoc", ""), pos.get("panel", ""), pos.get("priority", ""),
                pos.get("notes", ""), pos.get("color", ""), pos.get("createdAt", "")]
        for c, v in enumerate(vals, 1):
            _dcell(ws_pos.cell(r, c, v), alt=alt)
        ws_pos.row_dimensions[r].height = 18

    _colwidths(ws_pos)
    ws_pos.column_dimensions["I"].width = 45  # Job Description wider

    # ── Sheet 2: Step Tracker ────────────────────────────────────────────────
    ws_steps = wb.create_sheet("Step Tracker")
    ws_steps.freeze_panes = "A3"

    STEP_HEADERS = ["Position ID", "Role Title", "Account", "RRFId",
                    "Candidate", "Step #", "Day", "Step Title",
                    "Owner", "Type", "Status", "Started At", "Completed At", "Duration", "Last Updated"]
    _title_row(ws_steps, "CNH Polaris Hiring Tracker — Step Progress", len(STEP_HEADERS))
    _hrow(ws_steps, 2, STEP_HEADERS, SH_FILL, SH_FONT)

    pos_map  = {str(p["id"]): p for p in positions}
    tmpl_map = {str(s["id"]): s for s in STEP_TEMPLATE}
    row_idx  = 3
    alt_toggle = {}

    for pos_id, candidates in all_statuses.items():
        pos = pos_map.get(str(pos_id), {})
        if str(pos_id) not in alt_toggle:
            alt_toggle[str(pos_id)] = len(alt_toggle) % 2 == 1
        alt = alt_toggle[str(pos_id)]

        for cand in candidates:
            cand_label    = cand.get("label", "Candidate 1")
            step_statuses = cand.get("statuses", {})
            timestamps    = cand.get("timestamps", {})
            for sid, status in step_statuses.items():
                t   = tmpl_map.get(str(sid), {})
                ts  = timestamps.get(str(sid), {})
                started_at   = ts.get("startedAt",   "") or ""
                completed_at = ts.get("completedAt", "") or ""
                # Compute duration string
                duration = ""
                if started_at and completed_at:
                    try:
                        from datetime import datetime as dt
                        fmt = "%Y-%m-%dT%H:%M:%S.%f" if "." in started_at else "%Y-%m-%dT%H:%M:%S"
                        s = dt.fromisoformat(started_at.replace("Z",""))
                        e = dt.fromisoformat(completed_at.replace("Z",""))
                        diff_sec = int((e - s).total_seconds())
                        if diff_sec >= 0:
                            d = diff_sec // 86400
                            h = (diff_sec % 86400) // 3600
                            m = (diff_sec % 3600) // 60
                            parts = []
                            if d: parts.append(f"{d}d")
                            if h: parts.append(f"{h}h")
                            if m or not parts: parts.append(f"{m}m")
                            duration = " ".join(parts)
                    except Exception:
                        duration = ""
                vals = [str(pos_id), pos.get("role", ""), pos.get("account", ""), pos.get("rrfId", ""),
                        cand_label, str(sid), str(t.get("day", "")), t.get("title", ""),
                        t.get("owner", ""), t.get("type", ""), status,
                        started_at, completed_at, duration, now]
                for c, v in enumerate(vals, 1):
                    _dcell(ws_steps.cell(row_idx, c, v), alt=alt, status=status)
                row_idx += 1

    _colwidths(ws_steps)

    # ── Sheet 3: Candidates ──────────────────────────────────────────────────
    ws_cands = wb.create_sheet("Candidates")
    ws_cands.freeze_panes = "A3"

    CAND_HEADERS = ["Position ID", "Role Title", "Account", "RRFId",
                    "Candidate", "Steps Done", "Total Steps", "Progress %", "Status"]
    _title_row(ws_cands, "CNH Polaris Hiring Tracker — Candidate Progress", len(CAND_HEADERS))
    _hrow(ws_cands, 2, CAND_HEADERS, SH_FILL, SH_FONT)

    row_idx = 3
    for i, (pos_id, candidates) in enumerate(all_statuses.items()):
        pos   = pos_map.get(str(pos_id), {})
        alt   = (i % 2 == 1)
        total = len(STEP_TEMPLATE)
        for cand in candidates:
            cand_label    = cand.get("label", "Candidate 1")
            step_statuses = cand.get("statuses", {})
            done_n = sum(1 for v in step_statuses.values() if v in ("done", "yes", "no"))
            pct    = round(done_n / total * 100) if total else 0
            closed = "Closed" if pct == 100 else ("In Progress" if done_n > 0 else "Pending")
            vals = [str(pos_id), pos.get("role", ""), pos.get("account", ""), pos.get("rrfId", ""),
                    cand_label, done_n, total, f"{pct}%", closed]
            for c, v in enumerate(vals, 1):
                cell = ws_cands.cell(row_idx, c, v)
                if closed == "Closed":       cell.fill = DONE_FILL
                elif closed == "In Progress": cell.fill = IP_FILL
                elif alt:                    cell.fill = ALT_FILL
                cell.font, cell.alignment, cell.border = Font(name="Arial", size=10), LEFT, BORDER
            row_idx += 1

    _colwidths(ws_cands)

    # ── Sheet 4: Summary ─────────────────────────────────────────────────────
    ws_sum = wb.create_sheet("Summary")
    _title_row(ws_sum, "CNH Polaris Hiring Tracker — Summary", 3)
    _hrow(ws_sum, 2, ["Metric", "Value", ""], SH_FILL, SH_FONT)

    total_pos    = len(positions)
    open_pos     = 0
    closed_pos   = 0
    high_pri     = 0
    medium_pri   = 0
    low_pri      = 0

    for pos_id, candidates in all_statuses.items():
        pos = pos_map.get(str(pos_id), {})
        all_done = all(
            all(v in ("done", "yes", "no") for v in c.get("statuses", {}).values())
            for c in candidates
        )
        if all_done and candidates:
            closed_pos += 1
        else:
            open_pos += 1
        p = pos.get("priority", "")
        if p == "High":   high_pri += 1
        elif p == "Medium": medium_pri += 1
        elif p == "Low":  low_pri += 1

    metrics = [
        ("Total Positions",  total_pos),
        ("Open Positions",   open_pos),
        ("Closed Positions", closed_pos),
        ("High Priority",    high_pri),
        ("Medium Priority",  medium_pri),
        ("Low Priority",     low_pri),
        ("Last Updated",     now),
    ]
    for i, (label, val) in enumerate(metrics):
        r   = i + 3
        alt = (i % 2 == 1)
        lc  = ws_sum.cell(r, 1, label)
        vc  = ws_sum.cell(r, 2, val)
        for cell in (lc, vc):
            if alt: cell.fill = ALT_FILL
            cell.font, cell.alignment, cell.border = Font(name="Arial", size=10), LEFT, BORDER
        lc.font = Font(name="Arial", size=10, bold=True)
        ws_sum.row_dimensions[r].height = 18

    _colwidths(ws_sum)

    os.makedirs(DATA_DIR, exist_ok=True)
    wb.save(filepath or TRACKER_FILE)


# ── Read from consolidated workbook ──────────────────────────────────────────
def _read_positions():
    if not os.path.exists(TRACKER_FILE):
        return []
    wb = load_workbook(TRACKER_FILE, data_only=True)
    if "Positions" not in wb.sheetnames:
        return []
    ws     = wb["Positions"]
    result = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0]:
            continue
        result.append(dict(zip(POSITION_COLS, [str(v) if v is not None else "" for v in row])))
    return result

def _read_steps():
    """Read flat statuses from Step Tracker sheet (candidate 0 / legacy)."""
    if not os.path.exists(TRACKER_FILE):
        return {}
    wb = load_workbook(TRACKER_FILE, data_only=True)
    if "Step Tracker" not in wb.sheetnames:
        return {}
    ws  = wb["Step Tracker"]
    out = {}
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0]: continue
        pid    = str(row[0])
        sid    = str(row[5])   # Step # is now col 6 (index 5)
        status = str(row[10])  # Status is now col 11 (index 10)
        # Only capture candidate 0 rows for the flat statuses dict
        cand_label = str(row[4]) if row[4] else ""
        if cand_label in ("", "Candidate 1", "Position 1"):
            out.setdefault(pid, {})[sid] = status
    return out

def _read_candidates():
    """Return dict: pos_id -> list of {label, statuses}"""
    if not os.path.exists(CANDIDATE_FILE):
        return {}
    try:
        with open(CANDIDATE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def _write_candidates(positions):
    """Persist candidateStatuses to sidecar JSON."""
    data = {}
    for p in positions:
        cs = p.get("candidateStatuses")
        if cs:
            data[str(p["id"])] = cs
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(CANDIDATE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)

def _build_all_statuses(positions, all_candidates):
    """Build the dict passed to _write_workbook: pos_id -> [candidate dicts]."""
    result = {}
    for p in positions:
        pid  = str(p["id"])
        cs   = all_candidates.get(pid)
        if cs:
            result[pid] = cs
        else:
            result[pid] = [{"label": "Position 1", "statuses": p.get("statuses", {})}]
    return result

# ── Data helpers ─────────────────────────────────────────────────────────────
def load_all():
    positions      = _read_positions()
    all_statuses   = _read_steps()
    all_candidates = _read_candidates()
    for pos in positions:
        pid = str(pos["id"])
        pos["statuses"] = all_statuses.get(pid, {str(s["id"]): "pending" for s in STEP_TEMPLATE})
        if pid in all_candidates:
            pos["candidateStatuses"] = all_candidates[pid]
    return positions

def save_all(positions):
    all_candidates = _read_candidates()
    # Merge any in-memory candidateStatuses into all_candidates
    for p in positions:
        pid = str(p["id"])
        if p.get("candidateStatuses"):
            all_candidates[pid] = p["candidateStatuses"]
    all_statuses = _build_all_statuses(positions, all_candidates)
    _write_workbook(positions, all_statuses)
    _write_candidates(positions)

# ── Email helpers ────────────────────────────────────────────────────────────
def load_email_config():
    if not os.path.exists(EMAIL_CFG_FILE):
        return None
    try:
        with open(EMAIL_CFG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

def save_email_config(cfg):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(EMAIL_CFG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f)

def send_email(to_addresses, subject, html_body):
    cfg = load_email_config()
    if not cfg:
        return False, "Email not configured. Please set up SMTP settings first."
    try:
        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"]    = cfg["from_email"]
        msg["To"]      = ", ".join(to_addresses)
        msg.attach(MIMEText(html_body, "html"))
        port   = int(cfg.get("port", 587))
        server = cfg["smtp_server"]
        if port == 465:
            smtp = smtplib.SMTP_SSL(server, port, timeout=10)
        else:
            smtp = smtplib.SMTP(server, port, timeout=10)
            smtp.ehlo(); smtp.starttls(); smtp.ehlo()
        smtp.login(cfg["username"], cfg["password"])
        smtp.sendmail(cfg["from_email"], to_addresses, msg.as_string())
        smtp.quit()
        return True, None
    except Exception as e:
        return False, str(e)

def _step_row(s, st):
    color = "#16a34a" if st in ("done","yes") else "#dc2626" if st == "no" else "#d97706" if st == "in-progress" else "#6b7280"
    label = "Done" if st in ("done","yes") else "No" if st == "no" else "In Progress" if st == "in-progress" else "Pending"
    return (
        '<tr><td style="padding:5px 10px;font-size:12px;color:#374151">Day ' + str(s["day"]) + '</td>'
        '<td style="padding:5px 10px;font-size:12px;color:#1f2937">' + s["title"] + '</td>'
        '<td style="padding:5px 10px;font-size:12px;color:' + color + ';font-weight:600">' + label + '</td>'
        '<td style="padding:5px 10px;font-size:12px;color:#6b7280">' + (s.get("owner") or "") + '</td></tr>'
    )

def build_position_html(pos, candidates):
    now      = datetime.now().strftime("%d %b %Y %H:%M")
    role     = pos.get("role", "—")
    account  = pos.get("account", "—")
    priority = pos.get("priority", "—")
    rrfid    = pos.get("rrfId", "")
    location = pos.get("location", "")
    techstack= pos.get("techStack", "")
    total    = len(STEP_TEMPLATE)
    subtitle_parts = [account] + ([location] if location else []) + ([rrfid] if rrfid else []) + ([techstack] if techstack else [])

    cand_blocks = ""
    for c in candidates:
        clabel   = c.get("label", "Candidate 1")
        statuses = c.get("statuses", {})
        done_n   = sum(1 for v in statuses.values() if v in ("done","yes","no"))
        pct      = round(done_n / total * 100) if total else 0
        rows     = "".join(_step_row(s, statuses.get(str(s["id"]), "pending")) for s in STEP_TEMPLATE)
        bar_w    = str(pct) + "%"
        cand_blocks += (
            '<div style="margin-bottom:20px">'
            '<div style="font-size:13px;font-weight:600;color:#1e3a5f;margin-bottom:6px">' + clabel + ' — ' + str(pct) + '% complete (' + str(done_n) + '/' + str(total) + ' steps)</div>'
            '<div style="background:#e5e7eb;border-radius:6px;height:8px;margin-bottom:10px;overflow:hidden">'
            '<div style="height:8px;width:' + bar_w + ';background:#059669;border-radius:6px"></div></div>'
            '<table style="width:100%;border-collapse:collapse;border:1px solid #e5e7eb">'
            '<thead><tr style="background:#f3f4f6">'
            '<th style="padding:6px 10px;font-size:11px;text-align:left;color:#6b7280">Day</th>'
            '<th style="padding:6px 10px;font-size:11px;text-align:left;color:#6b7280">Step</th>'
            '<th style="padding:6px 10px;font-size:11px;text-align:left;color:#6b7280">Status</th>'
            '<th style="padding:6px 10px;font-size:11px;text-align:left;color:#6b7280">Owner</th>'
            '</tr></thead><tbody>' + rows + '</tbody></table></div>'
        )

    header_sub = " · ".join(subtitle_parts)
    return (
        '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;background:#f9fafb;padding:24px">'
        '<div style="max-width:720px;margin:0 auto;background:white;border-radius:12px;border:1px solid #e5e7eb;overflow:hidden">'
        '<div style="background:#1e3a5f;padding:20px 28px">'
        '<div style="font-size:11px;color:rgba(255,255,255,.5);text-transform:uppercase;letter-spacing:.1em;margin-bottom:4px">CNH Polaris Hiring Tracker — Position Snapshot</div>'
        '<div style="font-size:22px;font-weight:700;color:white;margin-bottom:4px">' + role + '</div>'
        '<div style="font-size:13px;color:rgba(255,255,255,.65)">' + header_sub + '</div></div>'
        '<div style="padding:14px 28px;border-bottom:1px solid #f0f0f0;display:flex;gap:24px">'
        '<div><div style="font-size:11px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px">Priority</div>'
        '<div style="font-size:14px;font-weight:600;color:#1f2937">' + priority + '</div></div>'
        '<div><div style="font-size:11px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px">Candidates</div>'
        '<div style="font-size:14px;font-weight:600;color:#1f2937">' + str(len(candidates)) + '</div></div>'
        '<div><div style="font-size:11px;color:#9ca3af;text-transform:uppercase;margin-bottom:2px">Sent</div>'
        '<div style="font-size:14px;font-weight:600;color:#1f2937">' + now + '</div></div></div>'
        '<div style="padding:20px 28px">' + cand_blocks + '</div>'
        '<div style="padding:12px 28px;background:#f9fafb;border-top:1px solid #f0f0f0;font-size:11px;color:#9ca3af">Generated by CNH Polaris Hiring Tracker · ' + now + '</div>'
        '</div></body></html>'
    )

def build_summary_html(positions, all_candidates):
    now       = datetime.now().strftime("%d %b %Y %H:%M")
    total_pos = len(positions)
    STEP_MAP  = {str(s["id"]): s for s in STEP_TEMPLATE}
    rows = ""
    for pos in positions:
        pid    = str(pos.get("id", ""))
        cands  = all_candidates.get(pid, [{"label": "Position 1", "statuses": pos.get("statuses", {})}])
        total  = len(STEP_TEMPLATE)
        done_n = sum(sum(1 for v in c.get("statuses", {}).values() if v in ("done","yes","no")) for c in cands)
        pct    = round(done_n / (total * len(cands)) * 100) if total and cands else 0
        closed = pct == 100
        s_color = "#059669" if closed else "#d97706" if done_n > 0 else "#6b7280"
        s_label = "Closed" if closed else "In Progress" if done_n > 0 else "Not Started"
        sts0    = cands[0].get("statuses", {}) if cands else {}
        cur_ip  = next((STEP_MAP[sid]["title"] for sid, sv in sts0.items() if sv == "in-progress" and sid in STEP_MAP), None)
        cur_nx  = next((STEP_MAP[sid]["title"] for sid, sv in sts0.items() if sv == "pending"     and sid in STEP_MAP), None)
        cur     = cur_ip or cur_nx or ("Complete" if closed else "—")
        bar_clr = "#059669" if closed else "#1e3a5f"
        rows += (
            '<tr style="border-bottom:1px solid #f3f4f6">'
            '<td style="padding:10px 14px;font-size:13px;font-weight:600;color:#1f2937">' + pos.get("role","") + '</td>'
            '<td style="padding:10px 14px;font-size:12px;color:#6b7280">' + pos.get("account","") + '</td>'
            '<td style="padding:10px 14px;font-size:12px;color:#6b7280;font-family:monospace">' + pos.get("rrfId","") + '</td>'
            '<td style="padding:10px 14px;font-size:12px;color:#6b7280">' + pos.get("priority","") + '</td>'
            '<td style="padding:10px 14px">'
            '<div style="background:#e5e7eb;border-radius:4px;height:6px;width:80px;overflow:hidden">'
            '<div style="height:6px;width:' + str(pct) + '%;background:' + bar_clr + ';border-radius:4px"></div></div>'
            '<div style="font-size:11px;color:#9ca3af;margin-top:2px">' + str(pct) + '%</div></td>'
            '<td style="padding:10px 14px;font-size:12px;color:' + s_color + ';font-weight:600">' + s_label + '</td>'
            '<td style="padding:10px 14px;font-size:12px;color:#374151">' + cur + '</td></tr>'
        )
    return (
        '<!DOCTYPE html><html><body style="font-family:Arial,sans-serif;background:#f9fafb;padding:24px">'
        '<div style="max-width:860px;margin:0 auto;background:white;border-radius:12px;border:1px solid #e5e7eb;overflow:hidden">'
        '<div style="background:#1e3a5f;padding:20px 28px">'
        '<div style="font-size:11px;color:rgba(255,255,255,.5);text-transform:uppercase;letter-spacing:.1em;margin-bottom:4px">CNH Polaris Hiring Tracker — Status Report</div>'
        '<div style="font-size:22px;font-weight:700;color:white;margin-bottom:4px">Hiring Overview</div>'
        '<div style="font-size:13px;color:rgba(255,255,255,.65)">' + str(total_pos) + ' positions · ' + now + '</div></div>'
        '<div style="padding:20px 28px">'
        '<table style="width:100%;border-collapse:collapse">'
        '<thead><tr style="background:#f3f4f6;border-bottom:2px solid #e5e7eb">'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Role</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Account</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">RRFId</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Priority</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Progress</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Status</th>'
        '<th style="padding:8px 14px;font-size:11px;text-align:left;color:#6b7280">Current Step</th>'
        '</tr></thead><tbody>' + rows + '</tbody></table></div>'
        '<div style="padding:12px 28px;background:#f9fafb;border-top:1px solid #f0f0f0;font-size:11px;color:#9ca3af">Generated by CNH Polaris Hiring Tracker · ' + now + '</div>'
        '</div></body></html>'
    )

# ── People helpers (TAC POC & Panel) ─────────────────────────────────────────
def load_people():
    if not os.path.exists(PEOPLE_FILE):
        return {"tacpoc": [], "panel": []}
    try:
        with open(PEOPLE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"tacpoc": [], "panel": []}

def save_people(data):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(PEOPLE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)

# ── CORS ──────────────────────────────────────────────────────────────────────
@app.after_request
def add_cors(response):
    response.headers["Access-Control-Allow-Origin"]  = "*"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type, Accept, Authorization"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, PUT, DELETE, OPTIONS"
    return response

@app.route("/", defaults={"path": ""}, methods=["OPTIONS"])
@app.route("/<path:path>",             methods=["OPTIONS"])
def options_preflight(path):
    return jsonify({}), 200

# ── Routes ────────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    return jsonify({"status": "running", "api": f"http://localhost:{PORT}/api"})

@app.route("/api/health")
def health():
    return jsonify({
        "status": "ok", "port": PORT, "data_dir": DATA_DIR,
        "tracker_file": os.path.exists(TRACKER_FILE),
    })

@app.route("/api/positions", methods=["GET"])
def get_positions():
    return jsonify(load_all())

@app.route("/api/positions", methods=["POST"])
def create_position():
    positions = load_all()
    data = request.get_json(force=True)
    if "statuses" not in data:
        data["statuses"] = {str(s["id"]): "pending" for s in STEP_TEMPLATE}
    positions.append(data)
    save_all(positions)
    return jsonify(data), 201

@app.route("/api/positions/<pos_id>", methods=["PUT"])
def update_position(pos_id):
    positions = load_all()
    data = request.get_json(force=True)
    new_list, found = [], False
    for p in positions:
        if str(p["id"]) == str(pos_id):
            new_list.append(data); found = True
        else:
            new_list.append(p)
    if not found:
        return jsonify({"error": "Not found"}), 404
    save_all(new_list)
    return jsonify(data)

@app.route("/api/positions/<pos_id>", methods=["DELETE"])
def delete_position(pos_id):
    positions = load_all()
    save_all([p for p in positions if str(p["id"]) != str(pos_id)])
    return jsonify({"deleted": pos_id})

@app.route("/api/positions/<pos_id>/steps", methods=["PUT"])
def update_steps(pos_id):
    positions = load_all()
    body      = request.get_json(force=True)

    if isinstance(body, dict) and "candidateStatuses" in body:
        candidate_statuses = body["candidateStatuses"]
        flat_statuses      = body.get("statuses", {})
    else:
        candidate_statuses = [{"label": "Position 1", "statuses": {str(k): v for k, v in body.items()}}]
        flat_statuses      = {str(k): v for k, v in body.items()}

    for p in positions:
        if str(p["id"]) == str(pos_id):
            p["statuses"]          = {str(k): v for k, v in flat_statuses.items()}
            p["candidateStatuses"] = [
                {"label":      c.get("label", f"Candidate {i+1}"),
                 "statuses":   {str(k): v for k, v in c.get("statuses",   {}).items()},
                 "timestamps": {str(k): v for k, v in c.get("timestamps", {}).items()},
                 "stepNotes":  {str(k): v for k, v in c.get("stepNotes",  {}).items()}}
                for i, c in enumerate(candidate_statuses)
            ]
            break
    save_all(positions)
    return jsonify({"ok": True})

@app.route("/api/export")
def export_tracker():
    if not os.path.exists(TRACKER_FILE):
        save_all(load_all())
    return send_file(TRACKER_FILE, as_attachment=True, download_name="rmg_tracker.xlsx")

@app.route("/api/export/position/<pos_id>")
def export_position(pos_id):
    positions      = load_all()
    all_candidates = _read_candidates()
    pos = next((p for p in positions if str(p["id"]) == str(pos_id)), None)
    if not pos:
        return jsonify({"error": "Position not found"}), 404
    pid   = str(pos["id"])
    cands = all_candidates.get(pid, [{"label":"Position 1","statuses":pos.get("statuses",{})}])
    import tempfile, os as _os
    tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False)
    tmp.close()
    _write_workbook([pos], {pid: cands}, filepath=tmp.name)
    role_slug = re.sub(r"[^a-zA-Z0-9]+", "_", pos.get("role","position"))[:30]
    filename  = f"{role_slug}_{pid}.xlsx"
    return send_file(tmp.name, as_attachment=True, download_name=filename)

# Keep old export URLs working (redirect to same file)
@app.route("/api/export/positions")
def export_positions():
    if not os.path.exists(TRACKER_FILE):
        save_all(load_all())
    return send_file(TRACKER_FILE, as_attachment=True, download_name="rmg_tracker.xlsx")

@app.route("/api/export/steps")
def export_steps():
    if not os.path.exists(TRACKER_FILE):
        save_all(load_all())
    return send_file(TRACKER_FILE, as_attachment=True, download_name="rmg_tracker.xlsx")

# ── Email routes ─────────────────────────────────────────────────────────────
@app.route("/api/email/config", methods=["GET"])
def get_email_config():
    cfg = load_email_config()
    if cfg:
        safe = {k: v for k, v in cfg.items() if k != "password"}
        safe["password"] = "••••••••" if cfg.get("password") else ""
        safe["configured"] = True
        return jsonify(safe)
    return jsonify({"configured": False})

@app.route("/api/email/config", methods=["POST"])
def set_email_config():
    data = request.get_json(force=True)
    required = ["smtp_server", "port", "username", "password", "from_email"]
    for field in required:
        if not data.get(field):
            return jsonify({"error": f"Missing field: {field}"}), 400
    save_email_config(data)
    return jsonify({"ok": True})

@app.route("/api/email/test", methods=["POST"])
def test_email():
    data       = request.get_json(force=True)
    to_address = data.get("to_email", "")
    if not to_address:
        return jsonify({"error": "Recipient email required"}), 400
    ok, err = send_email([to_address], "RMG Tracker — Test Email",
        '<div style="font-family:Arial;padding:24px"><h2 style="color:#1e3a5f">Connection successful!</h2>'
        '<p>Your SMTP settings are working correctly.</p></div>')
    return jsonify({"ok": ok, "error": err})

@app.route("/api/email/position/<pos_id>", methods=["POST"])
def email_position(pos_id):
    data = request.get_json(force=True)
    to_addresses = data.get("to", [])
    if not to_addresses:
        return jsonify({"error": "No recipients"}), 400

    positions = load_all()
    pos = next((p for p in positions if str(p["id"]) == str(pos_id)), None)
    if not pos:
        return jsonify({"error": "Position not found"}), 404

    all_candidates = _read_candidates()
    pid    = str(pos["id"])
    cands  = all_candidates.get(pid, [{"label": "Position 1", "statuses": pos.get("statuses", {})}])
    subject = f"RMG Tracker — {pos.get('role','Position')} ({pos.get('account','')})"
    html    = build_position_html(pos, cands)
    ok, err = send_email(to_addresses, subject, html)
    return jsonify({"ok": ok, "error": err})

@app.route("/api/email/summary", methods=["POST"])
def email_summary():
    data = request.get_json(force=True)
    to_addresses = data.get("to", [])
    if not to_addresses:
        return jsonify({"error": "No recipients"}), 400

    positions      = load_all()
    all_candidates = _read_candidates()
    subject        = f"RMG Tracker — Hiring Status Report ({datetime.now().strftime('%d %b %Y')})"
    html           = build_summary_html(positions, all_candidates)
    ok, err        = send_email(to_addresses, subject, html)
    return jsonify({"ok": ok, "error": err})

# ── People routes ────────────────────────────────────────────────────────────
@app.route("/api/people", methods=["GET"])
def get_people():
    return jsonify(load_people())

@app.route("/api/people", methods=["POST"])
def add_person():
    data   = request.get_json(force=True)
    ptype  = data.get("type","").strip()
    name   = data.get("name","").strip()
    role   = data.get("role","").strip()
    email  = data.get("email","").strip()
    if ptype not in ("tacpoc","panel") or not name:
        return jsonify({"error": "Missing type or name"}), 400
    people = load_people()
    people.setdefault(ptype, []).append({"name": name, "role": role, "email": email})
    save_people(people)
    return jsonify(people)

@app.route("/api/people/<ptype>/<int:idx>", methods=["DELETE"])
def delete_person(ptype, idx):
    if ptype not in ("tacpoc","panel"):
        return jsonify({"error": "Invalid type"}), 400
    people = load_people()
    lst    = people.get(ptype, [])
    if 0 <= idx < len(lst):
        lst.pop(idx)
    people[ptype] = lst
    save_people(people)
    return jsonify(people)

# ── Start ─────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    os.makedirs(DATA_DIR, exist_ok=True)
    print("=" * 60)
    print("  CNH Polaris Hiring Tracker — Backend")
    print(f"  Homepage  : http://localhost:{PORT}")
    print(f"  Health    : http://localhost:{PORT}/api/health")
    print(f"  Positions : http://localhost:{PORT}/api/positions")
    print(f"  Export    : http://localhost:{PORT}/api/export")
    print(f"  Data file : {TRACKER_FILE}")
    print("=" * 60)
    app.run(host="0.0.0.0", port=PORT, debug=False, use_reloader=False)
