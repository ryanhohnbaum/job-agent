from __future__ import annotations

import argparse
import base64
import html as html_lib
import json
import os
import re
import shutil
import sys
import time
from datetime import datetime, timedelta
from email.utils import parsedate_to_datetime
from pathlib import Path
from typing import Any

from google.oauth2.credentials import Credentials
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

from common import jobagent_root, load_profile  # noqa: E402
from gmail_rules import (  # noqa: E402
    ATS_DOMAINS, INTERVIEW_KINDS, INTERVIEWING, MOVED, NOT_JOB_MAIL, RELABEL_CONFIDENCE, RETIRED_KINDS, RULES_VERSION,
    Classification, application_score, choose_application, classify, id_fits_date, is_administrative_account_email, is_bulk_mail,
    is_incomplete_application, is_non_substantive_recruiting_email,
    next_status, norm, repaired_status,
)

ROOT = jobagent_root()
CONFIG = ROOT / "Config"
LOG_FILE = ROOT / "Job_Search_Log.xlsx"
TOKEN_FILE = CONFIG / "gmail_token.json"
THREAD_MAP_FILE = CONFIG / "gmail_threads.json"
PROCESSED_FILE = CONFIG / "gmail_processed.json"
PENDING_FILE = CONFIG / "gmail_pending.json"
SCOPES = ["https://www.googleapis.com/auth/gmail.readonly"]

REVIEW_FILE = CONFIG / "gmail_review_state.json"

# Gmail files some real decisions under Promotions, so search that category for job mail only.
JOB_MAIL_FILTER = (
    "(from:(" + " OR ".join(ATS_DOMAINS) + ") OR subject:(application OR applying OR candidacy OR interview"
    " OR recruitment OR recruiting OR \"your interest\" OR \"job update\"))"
)


def safe_filename(text: Any) -> str:
    text = re.sub(r'[<>:"/\\|?*]+', "", str(text or ""))
    text = re.sub(r"\s+", "_", text.strip())
    return text[:90] or "Email"


def decode_b64(data: str | None) -> str:
    if not data:
        return ""
    return base64.urlsafe_b64decode(data.encode("ascii")).decode("utf-8", errors="replace")


def walk_parts(part: dict):
    yield part
    for child in part.get("parts", []) or []:
        yield from walk_parts(child)


def strip_tags(s: str) -> str:
    s = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", s or "")
    s = re.sub(r"(?is)<br\s*/?>", "\n", s)
    s = re.sub(r"(?is)</p\s*>", "\n", s)
    s = re.sub(r"(?s)<[^>]+>", " ", s)
    return re.sub(r"\s+", " ", html_lib.unescape(s)).strip()


def message_content(payload: dict) -> tuple[str, str, str]:
    html_body = ""
    text_body = ""
    for part in walk_parts(payload):
        mime = part.get("mimeType", "")
        data = (part.get("body") or {}).get("data")
        if not data:
            continue
        decoded = decode_b64(data)
        if mime == "text/html" and not html_body:
            html_body = decoded
        elif mime == "text/plain" and not text_body:
            text_body = decoded
    # Some senders put HTML in the plain-text part.
    plain = strip_tags(text_body) if re.search(r"(?i)&nbsp;|</?(?:p|td|span|div|br)\b", text_body) else text_body.strip()
    visible = plain or strip_tags(html_body)
    if not html_body:
        escaped = html_lib.escape(text_body or "")
        html_body = f"<pre style='white-space:pre-wrap;font-family:Segoe UI,Arial,sans-serif'>{escaped}</pre>"
    return html_body, text_body, visible


def get_headers(payload: dict) -> dict[str, str]:
    return {h.get("name", "").lower(): h.get("value", "") for h in payload.get("headers", [])}


def self_addresses() -> set[str]:
    """The user's own addresses, from Config/profile.yaml (candidate.email + gmail.extra_addresses)."""
    profile = load_profile()
    addrs = {str((profile.get("candidate") or {}).get("email") or "").strip().lower()}
    addrs |= {str(a).strip().lower() for a in ((profile.get("gmail") or {}).get("extra_addresses") or [])}
    return {a for a in addrs if a}


def direction_from_headers(headers: dict[str, str]) -> str:
    sender = headers.get("from", "").lower()
    if any(addr in sender for addr in self_addresses()):
        return "Outgoing"
    return "Incoming"


def email_datetime(headers: dict[str, str]) -> datetime:
    raw = headers.get("date")
    try:
        dt = parsedate_to_datetime(raw)
        return dt.astimezone() if dt.tzinfo else dt
    except Exception:
        return datetime.now().astimezone()


def get_service():
    if not TOKEN_FILE.exists():
        raise FileNotFoundError(f"Missing {TOKEN_FILE}. Run Gmail auth first.")
    creds = Credentials.from_authorized_user_file(str(TOKEN_FILE), SCOPES)
    if creds.expired and creds.refresh_token:
        creds.refresh(Request())
        atomic_write_text(TOKEN_FILE, creds.to_json())
    return build("gmail", "v1", credentials=creds)


def is_gmail_retryable_error(exc: Exception) -> bool:
    """Return True for Gmail/API/transient transport errors worth retrying."""
    text = str(exc).lower()
    if isinstance(exc, HttpError):
        status = getattr(exc.resp, "status", None)
        if status in (500, 502, 503, 504):
            return True
        return status in (403, 429) and (
            "ratelimitexceeded" in text
            or "rate limit" in text
            or "quota exceeded" in text
            or "user-rate-limit-exceeded" in text
            or "backend error" in text
            or "internal error" in text
            or "service unavailable" in text
        )
    retryable_markers = (
        "winerror 10054",
        "forcibly closed by the remote host",
        "connection reset",
        "connection aborted",
        "remote end closed connection",
        "temporarily unavailable",
        "timed out",
        "timeout",
        "ssl",
        "tls",
        "broken pipe",
    )
    return isinstance(exc, (OSError, ConnectionError, TimeoutError)) or any(m in text for m in retryable_markers)


def execute_gmail_request(request, *, label: str, max_retries: int = 5, base_sleep: float = 8.0):
    """Execute a Gmail API request with backoff for quota and transient network errors."""
    attempt = 0
    while True:
        try:
            return request.execute()
        except Exception as exc:
            if not is_gmail_retryable_error(exc) or attempt >= max_retries:
                raise
            wait = min(120.0, base_sleep * (2 ** attempt))
            print(f"RETRYABLE GMAIL ERROR {label}: {exc}")
            print(f"Sleeping {wait:.1f}s then retrying ({attempt + 1}/{max_retries})")
            time.sleep(wait)
            attempt += 1


def load_json(path: Path, default):
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return default
    return default


def atomic_write_text(path: Path, text: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + f".{datetime.now():%Y%m%d%H%M%S%f}.tmp")
    tmp.write_text(text, encoding="utf-8")
    tmp.replace(path)


def save_json(path: Path, data):
    atomic_write_text(path, json.dumps(data, indent=2, sort_keys=True))


def ws_headers(ws) -> dict[str, int]:
    return {str(c.value).strip(): i for i, c in enumerate(ws[1], 1) if c.value not in (None, "")}


def find_col(h: dict[str, int], *names: str) -> int | None:
    direct = {norm(k): v for k, v in h.items()}
    for name in names:
        v = direct.get(norm(name))
        if v:
            return v
    return None


def require_col(h: dict[str, int], *names: str) -> int:
    v = find_col(h, *names)
    if not v:
        raise KeyError(f"Missing required column; tried: {', '.join(names)}")
    return v


def ensure_col(ws, h: dict[str, int], name: str) -> int:
    col = find_col(h, name)
    if col:
        return col
    col = ws.max_column + 1
    ws.cell(1, col).value = name
    h[name] = col
    return col


def first_blank_row(ws, key_col: int = 1) -> int:
    r = 2
    while ws.cell(r, key_col).value not in (None, ""):
        r += 1
    return r


def load_applications() -> list[dict]:
    wb = load_workbook(LOG_FILE, read_only=True, data_only=False)
    try:
        ws = wb["Applications"]
        h = ws_headers(ws)
        c_id = require_col(h, "Application ID")
        c_folder = require_col(h, "Application Folder")
        c_company = require_col(h, "Company")
        c_role = require_col(h, "Role")
        c_req = find_col(h, "Requisition ID", "Req ID", "ReqId")
        c_url = find_col(h, "Job URL", "URL")
        c_status = find_col(h, "Status")
        c_date = find_col(h, "Date Applied")
        rows = []
        rownum = 1
        for values in ws.iter_rows(min_row=2, values_only=True):
            rownum += 1
            app_id = values[c_id - 1] if len(values) >= c_id else None
            folder = values[c_folder - 1] if len(values) >= c_folder else None
            company = values[c_company - 1] if len(values) >= c_company else None
            role = values[c_role - 1] if len(values) >= c_role else None
            if not app_id or not folder or not company or not role:
                continue
            rows.append({
                "row": rownum,
                "id": str(app_id).strip(),
                "company": str(company).strip(),
                "role": str(role).strip(),
                "reqid": str(values[c_req - 1] if c_req and len(values) >= c_req and values[c_req - 1] else "").strip(),
                "url": str(values[c_url - 1] if c_url and len(values) >= c_url and values[c_url - 1] else "").strip(),
                "folder": Path(str(folder)),
                "status": str(values[c_status - 1] if c_status and len(values) >= c_status and values[c_status - 1] else "").strip(),
                "date_applied": values[c_date - 1] if c_date and len(values) >= c_date else None,
            })
        return rows
    finally:
        wb.close()


def render_pdf(html_body: str, headers: dict[str, str], output_path: Path, gmail_id: str, classification: Classification):
    header_html = f"""
    <div style="font-family:Segoe UI,Arial,sans-serif;font-size:11px;border-bottom:1px solid #aaa;padding-bottom:10px;margin-bottom:18px">
      <div><b>Date:</b> {html_lib.escape(headers.get('date',''))}</div>
      <div><b>From:</b> {html_lib.escape(headers.get('from',''))}</div>
      <div><b>To:</b> {html_lib.escape(headers.get('to',''))}</div>
      <div><b>Subject:</b> {html_lib.escape(headers.get('subject',''))}</div>
      <div><b>Gmail Message ID:</b> {html_lib.escape(gmail_id)}</div>
      <div><b>Classification:</b> {html_lib.escape(classification.kind)} ({classification.confidence:.2f}) — {html_lib.escape(classification.reason)}</div>
    </div>
    """
    doc_html = f"""<!doctype html><html><head><meta charset="utf-8"><style>
        body {{ font-family: Segoe UI, Arial, sans-serif; font-size: 11pt; color:#111; margin: 28px; }}
        img {{ max-width: 100%; }} table {{ max-width: 100%; }} a {{ color:#0645ad; }}
      </style></head><body>{header_html}{html_body}</body></html>"""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with sync_playwright() as p:
        browser = None
        last_error = None
        for channel in ("msedge", "chrome"):
            try:
                browser = p.chromium.launch(channel=channel, headless=True)
                break
            except Exception as e:
                last_error = e
        if browser is None:
            try:
                browser = p.chromium.launch(headless=True)
            except Exception:
                raise RuntimeError(f"Could not launch browser through Playwright. Last error: {last_error}")
        page = browser.new_page()
        page.set_content(doc_html, wait_until="load")
        page.emulate_media(media="screen")
        page.pdf(path=str(output_path), format="Letter", print_background=True, margin={"top": "0.45in", "right": "0.45in", "bottom": "0.45in", "left": "0.45in"})
        browser.close()


def unique_pdf_path(folder: Path, dt: datetime, kind: str, direction: str) -> Path:
    stem = f"{dt:%Y%m%d_%H%M}_{safe_filename(kind)}_{direction}"
    path = folder / f"{stem}.pdf"
    n = 2
    while path.exists():
        path = folder / f"{stem}_{n}.pdf"
        n += 1
    return path


def backup_workbook(label: str) -> Path:
    backup_dir = ROOT / "Backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    backup = backup_dir / f"Job_Search_Log_before_{label}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    shutil.copy2(LOG_FILE, backup)
    return backup


def find_existing_correspondence(corr_ws, h: dict[str, int], app_id: str, gmail_id: str, dt: datetime, subject: str, direction: str) -> int | None:
    c_app = require_col(h, "Application ID")
    c_gmail = find_col(h, "Gmail Message ID")
    c_date = find_col(h, "Date", "Correspondence Date")
    c_subject = find_col(h, "Subject")
    c_direction = find_col(h, "Direction")
    subj_n = norm(subject)
    same_email = None
    for r in range(2, corr_ws.max_row + 1):
        if str(corr_ws.cell(r, c_app).value or "").strip() != app_id:
            continue
        row_dt = corr_ws.cell(r, c_date).value if c_date else None
        # An ID logged against the wrong row must not redirect this message onto it.
        if c_gmail and gmail_id and str(corr_ws.cell(r, c_gmail).value or "").strip() == gmail_id and id_fits_date(gmail_id, row_dt):
            return r
        if same_email is None and c_subject and c_direction:
            if norm(corr_ws.cell(r, c_subject).value) == subj_n and str(corr_ws.cell(r, c_direction).value or "").strip() == direction:
                if not c_date or (hasattr(row_dt, "date") and row_dt.date() == dt.date()):
                    same_email = r
    return same_email


def update_application_row(apps_ws, app_h, app_row: int, corr_ws, corr_h, app_id: str, dt: datetime,
                           direction: str, kind: str, replaced_kind: str, incomplete: bool) -> None:
    """Bring one Applications row in line with its correspondence after a row was written."""
    def col(*names):
        return find_col(app_h, *names)

    c_app, c_kind = require_col(corr_h, "Application ID"), require_col(corr_h, "Correspondence Type", "Type")
    c_date, c_direction = find_col(corr_h, "Date", "Correspondence Date"), find_col(corr_h, "Direction")
    logged = []
    for r in range(2, corr_ws.max_row + 1):
        row_kind = str(corr_ws.cell(r, c_kind).value or "").strip()
        if str(corr_ws.cell(r, c_app).value or "").strip() == app_id and row_kind not in RETIRED_KINDS:
            row_dt = corr_ws.cell(r, c_date).value if c_date else None
            row_direction = str(corr_ws.cell(r, c_direction).value or "").strip() if c_direction else "Incoming"
            logged.append((row_dt, row_direction, row_kind))

    # Latest correspondence comes from the dates in the log, not the order messages were read.
    dated = [entry for entry in logged if isinstance(entry[0], datetime)]
    latest = max(dated, key=lambda entry: entry[0]) if dated else (None, "", None)
    if col("Latest Correspondence Date"):
        apps_ws.cell(app_row, col("Latest Correspondence Date")).value = latest[0]
    if col("Latest Correspondence Type"):
        apps_ws.cell(app_row, col("Latest Correspondence Type")).value = latest[2]

    if direction != "Incoming" or not col("Status"):
        return
    status = apps_ws.cell(app_row, col("Status"))
    original = str(status.value or "").strip()
    applied = apps_ws.cell(app_row, col("Date Applied")) if col("Date Applied") else None
    interview = apps_ws.cell(app_row, col("Interview Date")) if col("Interview Date") else None
    rejected = apps_ws.cell(app_row, col("Rejection Date")) if col("Rejection Date") else None
    if replaced_kind:
        remaining = [k for _, d, k in logged if d != "Outgoing"]
        status.value = repaired_status(str(status.value or ""), replaced_kind, remaining, bool(applied and applied.value))
        if rejected is not None and replaced_kind == "Rejection" and "Rejection" not in remaining:
            rejected.value = None
        if interview is not None and replaced_kind in INTERVIEW_KINDS and not INTERVIEW_KINDS & set(remaining):
            if hasattr(interview.value, "date") and interview.value.date() == dt.date():
                interview.value = None

    after = next_status(str(status.value or "").strip(), kind, incomplete)
    if after != original:
        status.value = after
        if after == "Applied" and applied is not None and not applied.value:
            receipts = [e[0] for e in dated if e[2] == "Application Confirmation"]
            applied.value = min(receipts) if receipts else None
    if kind == "Application Confirmation" and col("Confirmation Received"):
        apps_ws.cell(app_row, col("Confirmation Received")).value = "Yes"
    if kind == "Interview Invite" and interview is not None and not interview.value and kind in INTERVIEW_KINDS and after in INTERVIEWING:
        interview.value = dt.replace(tzinfo=None)
    if kind == "Rejection" and rejected is not None and not rejected.value and after == "Rejected":
        rejected.value = dt.date()


def write_or_update_excel(app: dict, dt: datetime, direction: str, sender_to: str, subject: str, classification: Classification, pdf_path: Path, gmail_id: str, reprocess: bool, incomplete: bool = False) -> str:
    wb = load_workbook(LOG_FILE)
    try:
        apps_ws = wb["Applications"]
        corr_ws = wb["Correspondence"]
        app_h = ws_headers(apps_ws)
        corr_h = ws_headers(corr_ws)
        c_gmail = ensure_col(corr_ws, corr_h, "Gmail Message ID")
        c_class_reason = ensure_col(corr_ws, corr_h, "Classification Reason")
        c_class_conf = ensure_col(corr_ws, corr_h, "Classification Confidence")

        c_app = require_col(corr_h, "Application ID")
        c_date = find_col(corr_h, "Date", "Correspondence Date")
        c_company = find_col(corr_h, "Company")
        c_role = find_col(corr_h, "Role")
        c_direction = find_col(corr_h, "Direction")
        c_sender = find_col(corr_h, "Sender/To", "Contact", "Sender", "Recipient")
        c_subject = find_col(corr_h, "Subject")
        c_kind = require_col(corr_h, "Correspondence Type", "Type")
        c_pdf = find_col(corr_h, "PDF Filename", "File", "Filename")
        c_folder = find_col(corr_h, "Application Folder", "Folder")
        c_notes = find_col(corr_h, "Notes")

        row = find_existing_correspondence(corr_ws, corr_h, app["id"], gmail_id, dt, subject, direction)
        action = "updated" if row else "inserted"
        if not row:
            row = first_blank_row(corr_ws, c_app)

        existing_kind = str(corr_ws.cell(row, c_kind).value or "").strip()
        # A tentative verdict never replaces a label already in the log.
        if existing_kind and existing_kind != classification.kind and classification.confidence < RELABEL_CONFIDENCE:
            classification = Classification(existing_kind, classification.confidence, f"Kept logged label; {classification.reason}")
        relabelled = bool(existing_kind) and existing_kind != classification.kind
        if relabelled and classification.kind not in RETIRED_KINDS and c_pdf:
            old_pdf_name = str(corr_ws.cell(row, c_pdf).value or "").strip()
            old_pdf = app["folder"] / old_pdf_name if old_pdf_name else None
            if old_pdf and old_pdf.exists():
                new_pdf = app["folder"] / old_pdf.name.replace(safe_filename(existing_kind), safe_filename(classification.kind))
                if new_pdf != old_pdf and not new_pdf.exists():
                    old_pdf.rename(new_pdf)
                    pdf_path = new_pdf

        values = {
            c_app: app["id"],
            c_gmail: gmail_id,
            c_class_reason: classification.reason,
            c_class_conf: classification.confidence,
        }
        if c_date: values[c_date] = dt.replace(tzinfo=None)
        if c_company: values[c_company] = app["company"]
        if c_role: values[c_role] = app["role"]
        if c_direction: values[c_direction] = direction
        if c_sender: values[c_sender] = sender_to
        if c_subject: values[c_subject] = subject
        if c_kind: values[c_kind] = classification.kind
        if c_pdf: values[c_pdf] = pdf_path.name
        if c_folder: values[c_folder] = str(app["folder"])
        if c_notes and relabelled:
            note = str(corr_ws.cell(row, c_notes).value or "").strip()
            suffix = f"Reclassified {datetime.now():%Y-%m-%d %H:%M} by content-aware watcher."
            if suffix not in note:
                values[c_notes] = (note + " | " + suffix).strip(" |")
        for col, value in values.items():
            corr_ws.cell(row, col).value = value

        update_application_row(apps_ws, app_h, app["row"], corr_ws, corr_h, app["id"], dt, direction,
                               classification.kind, existing_kind if relabelled else "", incomplete)

        tmp = LOG_FILE.with_name(f"{LOG_FILE.stem}.gmail_archive.{datetime.now():%Y%m%d%H%M%S%f}.tmp.xlsx")
        wb.save(tmp)
        wb.close()
        check = load_workbook(tmp, read_only=True, data_only=False)
        check.close()
        try:
            tmp.replace(LOG_FILE)
        except OSError:
            tmp.unlink(missing_ok=True)
            raise
        return action
    except Exception:
        try:
            wb.close()
        except Exception:
            pass
        raise


def iter_gmail_messages(service, query: str, *, page_size: int = 25, limit: int = 0, max_retries: int = 5, base_sleep: float = 8.0):
    page_token = None
    seen = 0
    page_size = max(1, min(int(page_size or 25), 100))
    while True:
        req = service.users().messages().list(userId="me", q=query, maxResults=page_size, pageToken=page_token)
        result = execute_gmail_request(req, label="messages.list", max_retries=max_retries, base_sleep=base_sleep)
        for item in result.get("messages", []):
            yield item
            seen += 1
            if limit and seen >= limit:
                return
        page_token = result.get("nextPageToken")
        if not page_token:
            break


class LoggedMail:
    """What the workbook already says about each message; reloaded after a write."""

    def __init__(self):
        self.refresh()

    def refresh(self) -> None:
        wb = load_workbook(LOG_FILE)
        self.corr, self.apps = wb["Correspondence"], wb["Applications"]
        self.corr_h, self.app_h = ws_headers(self.corr), ws_headers(self.apps)

    def _value(self, row: int, *names: str) -> str:
        c = find_col(self.corr_h, *names)
        return str(self.corr.cell(row, c).value or "").strip() if c else ""

    def entry(self, gmail_id: str, dt: datetime) -> tuple[str, str] | None:
        """(application ID, label) this message is logged under, ignoring rows holding a stale ID."""
        c_date = find_col(self.corr_h, "Date", "Correspondence Date")
        for r in range(2, self.corr.max_row + 1):
            if self._value(r, "Gmail Message ID") == gmail_id and self._value(r, "Application ID"):
                logged = self.corr.cell(r, c_date).value if c_date else None
                kind = self._value(r, "Correspondence Type", "Type")
                if id_fits_date(gmail_id, logged) and kind not in RETIRED_KINDS:
                    return self._value(r, "Application ID"), kind
        return None

    def pdf_for(self, app: dict, gmail_id: str, dt: datetime, subject: str, direction: str) -> Path | None:
        row = find_existing_correspondence(self.corr, self.corr_h, app["id"], gmail_id, dt, subject, direction)
        name = self._value(row, "PDF Filename", "File", "Filename") if row else ""
        return app["folder"] / name if name and (app["folder"] / name).exists() else None

    def is_current(self, app: dict, gmail_id: str, dt: datetime, subject: str, direction: str, kind: str, incomplete: bool) -> bool:
        """True when logging this verdict again would change nothing."""
        row = find_existing_correspondence(self.corr, self.corr_h, app["id"], gmail_id, dt, subject, direction)
        if not row or self._value(row, "Gmail Message ID") != gmail_id or self._value(row, "Correspondence Type", "Type") != kind:
            return False
        if direction == "Outgoing":
            return True
        def current(name):
            c = find_col(self.app_h, name)
            return self.apps.cell(app["row"], c).value if c else None
        status = str(current("Status") or "").strip()
        if next_status(status, kind, incomplete) != status:
            return False
        if kind == "Application Confirmation" and current("Confirmation Received") != "Yes":
            return False
        return not (kind == "Rejection" and status == "Rejected" and not current("Rejection Date"))


def catch_up_query(apps: list[dict]) -> str:
    dates = [a["date_applied"] for a in apps if hasattr(a.get("date_applied"), "strftime")]
    start = min((d.strftime("%Y/%m/%d") for d in dates), default=f"{datetime.now() - timedelta(days=365):%Y/%m/%d}")
    return f"in:anywhere after:{start} {JOB_MAIL_FILTER}"


def process_messages(args) -> None:
    apps = load_applications()
    if not apps:
        print("No application rows with folders found. Nothing to archive.")
        return

    try:
        service = get_service()
    except RefreshError as exc:
        raise SystemExit(f"ERROR Gmail sign-in has expired or been revoked. Run: python jobagent.py gmail-auth --force ({exc.args[0] if exc.args else exc})")
    processed = set(load_json(PROCESSED_FILE, []))
    thread_map = load_json(THREAD_MAP_FILE, {})
    pending = load_json(PENDING_FILE, [])
    read_only = args.dry_run or args.defer_writes

    def search(query: str) -> list[str]:
        print(f"Gmail query: {query}")
        return [m["id"] for m in iter_gmail_messages(
            service, query, page_size=args.page_size, limit=args.limit,
            max_retries=args.max_retries, base_sleep=args.backoff_seconds)]

    # Message IDs sort by arrival time. Oldest first keeps the log in the order things happened.
    def oldest_first(ids) -> list[str]:
        return sorted(set(ids), key=lambda i: int(i, 16))

    review = load_json(REVIEW_FILE, {})
    if review.get("rules_version") != RULES_VERSION:
        review = {"rules_version": RULES_VERSION, "complete": False, "reviewed": []}
    reviewed_ids = set(review["reviewed"])
    catch_up: list[str] = []
    if args.message_id:
        current = [args.message_id]
    elif args.query:
        current = oldest_first(search(args.query))
    else:
        window = f"in:anywhere newer_than:{args.days}d"
        current = search(f"{window} -category:promotions") + search(f"{window} category:promotions {JOB_MAIL_FILTER}")
        current = oldest_first(current + [p["gmail_id"] for p in pending if p.get("gmail_id")])
        if not review["complete"] and not args.defer_writes and not args.limit:
            catch_up = [i for i in oldest_first(processed | set(search(catch_up_query(apps)))) if i not in reviewed_ids]
            print(f"Rules changed ({RULES_VERSION}): re-reviewing {len(catch_up)} older job message(s) once.")

    print(f"Candidate messages: {len(current)}")
    if args.reprocess:
        print("Mode: REPROCESS processed messages too; duplicate-safe update/insert enabled.")
    if args.dry_run:
        print("Mode: DRY RUN; no PDFs/workbook/state changes.")
    if args.defer_writes:
        print("Mode: DEFERRED; matches are queued and logged on the next run with the workbook closed.")
    if not read_only:
        print(f"Workbook backup: {backup_workbook('gmail_content_aware')}")

    by_id = {a["id"]: a for a in apps}
    log = LoggedMail()
    counts = dict.fromkeys(("matched", "inserted", "updated", "unchanged", "retired", "skipped_processed", "skipped_other", "unmatched", "errors"), 0)

    def save_state() -> None:
        save_json(THREAD_MAP_FILE, thread_map)
        save_json(PROCESSED_FILE, sorted(processed))

    def mark_processed(msg_id: str) -> None:
        if not read_only:
            processed.add(msg_id)
            save_state()

    def record(app, dt, direction, contact, subject, verdict, pdf_path, msg_id, incomplete=False) -> None:
        action = write_or_update_excel(app, dt, direction, contact, subject, verdict, pdf_path, msg_id, True, incomplete)
        counts["retired" if verdict.kind in RETIRED_KINDS else action] += 1
        log.refresh()

    def handle(msg_id: str, sleep_seconds: float, re_review: bool) -> None:
        request = service.users().messages().get(userId="me", id=msg_id, format="full")
        msg = execute_gmail_request(request, label=f"messages.get {msg_id}", max_retries=args.max_retries, base_sleep=args.backoff_seconds)
        if sleep_seconds:
            time.sleep(sleep_seconds)
        payload = msg.get("payload", {})
        headers = get_headers(payload)
        direction = "Outgoing" if "SENT" in (msg.get("labelIds") or []) else direction_from_headers(headers)
        if args.direction != "all" and direction.lower() != args.direction:
            counts["skipped_other"] += 1
            return
        html_body, _, body = message_content(payload)
        subject, sender, to = headers.get("subject", ""), headers.get("from", ""), headers.get("to", "")
        contact = to if direction == "Outgoing" else sender
        thread_id = msg.get("threadId", "")
        dt = email_datetime(headers)
        logged = log.entry(msg_id, dt)
        logged_app = by_id.get(logged[0]) if logged else None

        def retire(kind: str, reason: str) -> None:
            print(f"RETIRE {logged_app['id']} | {logged_app['company']} | {logged[1]} -> {kind} | {subject} | {reason}")
            if not read_only:
                pdf = log.pdf_for(logged_app, msg_id, dt, subject, direction) or Path("")
                record(logged_app, dt, direction, contact, subject, Classification(kind, 0.95, reason), pdf, msg_id)

        verdict = classify(subject, body, sender)
        # A logged outcome that still reads the same way is real, whatever its headers say.
        confirmed = logged and logged[1] == verdict.kind and verdict.confidence >= RELABEL_CONFIDENCE
        if direction == "Incoming" and not confirmed and is_bulk_mail(sender, subject, body, headers):
            if logged_app:
                retire(NOT_JOB_MAIL, "Newsletter or notification that only mentions the employer.")
                if thread_map.get(thread_id) == logged_app["id"] and not read_only:
                    del thread_map[thread_id]
                    save_state()
            else:
                counts["unmatched"] += 1
            return

        app = choose_application(apps, subject, body, f"{sender} {to}", thread_id, thread_map, dt)
        if logged_app and app is not logged_app:
            strong = app and application_score(app, subject, body, f"{sender} {to}", "", {}, dt) >= 105
            if strong:
                retire(MOVED, f"Names the role or requisition of {app['id']}.")
            else:
                app = logged_app
        if not app:
            counts["unmatched"] += 1
            return

        if direction == "Outgoing" and verdict.kind not in ("Withdrawal", "Follow-up", "Recruiter Outreach", "Scheduling", "Interview Invite"):
            if logged and logged[1] in ("Assessment", "Rejection", "Offer"):
                verdict = Classification("Follow-up", 0.86, "Sent by the candidate.")
            elif verdict.kind != "Other":
                verdict = Classification("Follow-up", 0.78, "Sent by the candidate.")
        incomplete = is_incomplete_application(subject, body)
        if is_administrative_account_email(subject, body) or is_non_substantive_recruiting_email(subject, body):
            print(f"SKIP ADMIN {app['id']} | {app['company']} | {subject}")
            mark_processed(msg_id)
            return
        if verdict.kind == "Other":
            counts["skipped_other"] += 1
            if not re_review:
                print(f"SKIP OTHER {app['id']} | {app['company']} | {direction} | {subject} | {verdict.reason}")
            if args.mark_other_processed:
                mark_processed(msg_id)
            return
        if re_review and log.is_current(app, msg_id, dt, subject, direction, verdict.kind, incomplete):
            counts["unchanged"] += 1
            return
        counts["matched"] += 1
        print(f"MATCH {app['id']} | {app['company']} | {verdict.kind} | {direction} | {subject} | {verdict.reason}")
        if args.dry_run:
            return
        if args.defer_writes:
            if all(p.get("gmail_id") != msg_id for p in pending):
                pending.append({"gmail_id": msg_id, "error": "Deferred: workbook open in Excel.", "ts": datetime.now().isoformat()})
                save_json(PENDING_FILE, pending)
            return
        app["folder"].mkdir(parents=True, exist_ok=True)
        pdf_path = log.pdf_for(app, msg_id, dt, subject, direction)
        if pdf_path is None:
            pdf_path = unique_pdf_path(app["folder"], dt, verdict.kind, direction)
            render_pdf(html_body, headers, pdf_path, msg_id, verdict)
        record(app, dt, direction, contact, subject, verdict, pdf_path, msg_id, incomplete)
        thread_map[thread_id] = app["id"]
        mark_processed(msg_id)

    def attempt(msg_id: str, sleep_seconds: float, re_review: bool) -> bool:
        nonlocal pending
        gone = False
        try:
            handle(msg_id, sleep_seconds, re_review)
        except Exception as exc:
            gone = isinstance(exc, HttpError) and getattr(exc.resp, "status", None) in (404, "404")
            print(f"{'GONE' if gone else 'ERROR'} {msg_id}: {exc}")
            if not gone:
                counts["errors"] += 1
                if not read_only and all(p.get("gmail_id") != msg_id for p in pending):
                    pending.append({"gmail_id": msg_id, "error": str(exc)[:300], "ts": datetime.now().isoformat()})
                    save_json(PENDING_FILE, pending)
                return False
        if not read_only and any(p.get("gmail_id") == msg_id for p in pending):
            pending = [p for p in pending if p.get("gmail_id") != msg_id]
            save_json(PENDING_FILE, pending)
        return True

    seen: set[str] = set()
    if catch_up:
        # Task Scheduler stops the watcher after 30 minutes, so long reviews resume next run.
        deadline = time.monotonic() + args.catch_up_minutes * 60
        failed = 0
        for n, msg_id in enumerate(catch_up, 1):
            if time.monotonic() > deadline and not args.dry_run:
                print(f"Re-review paused after {n - 1} of {len(catch_up)}; it resumes on the next run.")
                break
            if attempt(msg_id, min(args.sleep_seconds, 0.25), True):
                seen.add(msg_id)
                reviewed_ids.add(msg_id)
            else:
                failed += 1
            if n % 25 == 0 and not read_only:
                save_json(REVIEW_FILE, {**review, "reviewed": sorted(reviewed_ids)})
        else:
            review["complete"] = failed == 0
        if not read_only:
            # The ID list only matters while a review is unfinished.
            save_json(REVIEW_FILE, {**review, "reviewed": [] if review["complete"] else sorted(reviewed_ids)})
    elif not review["complete"] and not read_only and not (args.message_id or args.query or args.limit):
        save_json(REVIEW_FILE, {**review, "complete": True, "reviewed": []})

    for msg_id in current:
        if msg_id in seen:
            continue
        if msg_id in processed and not args.reprocess:
            counts["skipped_processed"] += 1
            continue
        attempt(msg_id, args.sleep_seconds, args.reprocess)

    print("Done: " + "; ".join(f"{k.replace('_', ' ')} {v}" for k, v in counts.items()) + ".")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Archive job-related Gmail (read-only) into application folders.")
    parser.add_argument("--days", type=int, default=14, help="Gmail lookback window; default 14 days.")
    parser.add_argument("--query", default="", help="Override Gmail query. Example: 'in:anywhere after:2026/08/01 -category:promotions'")
    parser.add_argument("--message-id", default="", help="Process one Gmail message ID.")
    parser.add_argument("--dry-run", action="store_true", help="Match/classify but do not save PDFs or update Excel/state.")
    parser.add_argument("--defer-writes", action="store_true", help="Queue matches without touching the workbook; for use while it is open in Excel.")
    parser.add_argument("--catch-up-minutes", type=float, default=14.0, help="Longest time one run spends re-reviewing older mail after a rules change. Default 14.")
    parser.add_argument("--reprocess", "--reconcile-processed", action="store_true", help="Process messages even if already listed in gmail_processed.json; duplicate-safe update/insert.")
    parser.add_argument("--mark-other-processed", action="store_true", help="In apply mode, mark matched Other emails processed. Off by default.")
    parser.add_argument("--limit", type=int, default=0, help="Maximum number of candidate messages to fetch/process. Default 0 = no explicit limit.")
    parser.add_argument("--page-size", type=int, default=25, help="Gmail list page size. Smaller values reduce burst quota risk. Default 25; max 100.")
    parser.add_argument("--sleep-seconds", type=float, default=1.0, help="Seconds to sleep after each full-message read. Default 1.0.")
    parser.add_argument("--max-retries", type=int, default=6, help="Retry count for Gmail 403/429 rate-limit errors. Default 6.")
    parser.add_argument("--backoff-seconds", type=float, default=10.0, help="Initial backoff seconds for Gmail rate-limit retries. Default 10.")
    parser.add_argument("--direction", choices=["all", "incoming", "outgoing"], default="all", help="Only process incoming, outgoing, or all messages. Default all.")
    args = parser.parse_args(argv)
    process_messages(args)


if __name__ == "__main__":
    main()
