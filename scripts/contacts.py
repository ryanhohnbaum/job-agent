"""Contacts sheet, email-pattern cache, and network list for JobAgent outreach.

Subcommands
  add      Add one contact row to the Contacts sheet (backup + verification).
  list     Show contacts, optionally for one Application ID.
  update   Change a contact's Status (Sent / Replied / ...) and Date Sent.
  pattern  get / set the cached email pattern for a company domain.
  guess    Build candidate email addresses for a name at a domain.
  network  Show people you already know at a company (Config\\network_contacts.csv).

This script never sends email or messages. Status "Sent" is recorded only
after the user says they sent the message himself.
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from common import (
    headers,
    iter_value_rows,
    jobagent_root,
    normalized,
    require_workbook_writable,
    row_value,
    save_workbook_verified,
    workbook_path,
)

SHEET = "Contacts"
COLUMNS = [
    "Contact ID",
    "Application ID",
    "Company",
    "Role",
    "Contact Name",
    "Title",
    "Relationship",
    "Source URL",
    "Confidence",
    "Email",
    "Email Basis",
    "Draft File",
    "Status",
    "Date Added",
    "Date Sent",
    "Notes",
]
RELATIONSHIPS = ["Hiring Manager", "Team Director", "Stakeholder", "Recruiter", "Network"]
CONFIDENCE = ["Confirmed", "Likely", "Guess"]
EMAIL_BASIS = [
    "Seen in public document",
    "Pattern-derived (unverified)",
    "Provided by contact",
    "Not found",
]
STATUSES = ["Drafted", "Sent", "Replied", "No Response", "Skipped"]
WIDTHS = [11, 18, 22, 40, 24, 36, 16, 50, 11, 34, 26, 40, 12, 12, 12, 50]

PATTERN_FILE = "email_patterns.json"
NETWORK_FILE = "network_contacts.csv"
NETWORK_HEADER = ["Name", "Company", "Domain", "Title", "How I Know Them", "Email", "Notes"]


def config_path(name: str) -> Path:
    return jobagent_root() / "Config" / name


# ----------------------------------------------------------------- names/email
def ascii_fold(text: str) -> str:
    return (
        unicodedata.normalize("NFKD", text)
        .encode("ascii", "ignore")
        .decode("ascii")
    )


SUFFIXES = {"jr", "sr", "ii", "iii", "iv", "phd", "md", "mba", "dr"}


def split_name(full: str) -> tuple[str, str]:
    parts = [p for p in re.split(r"\s+", ascii_fold(full).strip()) if p]
    parts = [p.strip(".,") for p in parts]
    parts = [p for p in parts if p.casefold() not in SUFFIXES]
    if len(parts) < 2:
        raise ValueError(f"Need first and last name, got {full!r}.")
    return parts[0], parts[-1]


def slug(part: str) -> str:
    return re.sub(r"[^a-z0-9]", "", part.casefold())


PATTERNS = {
    "first.last": lambda f, l: f"{f}.{l}",
    "firstlast": lambda f, l: f"{f}{l}",
    "flast": lambda f, l: f"{f[0]}{l}",
    "f.last": lambda f, l: f"{f[0]}.{l}",
    "firstl": lambda f, l: f"{f}{l[0]}",
    "first_last": lambda f, l: f"{f}_{l}",
    "first": lambda f, l: f,
    "last": lambda f, l: l,
    "last.first": lambda f, l: f"{l}.{f}",
    "lastf": lambda f, l: f"{l}{f[0]}",
}
COMMON_ORDER = ["first.last", "flast", "firstlast", "first", "f.last", "firstl"]


def build_email(pattern: str, full_name: str, domain: str) -> str:
    if pattern not in PATTERNS:
        raise ValueError(f"Unknown pattern {pattern!r}. Use one of: {', '.join(PATTERNS)}")
    first, last = split_name(full_name)
    return f"{PATTERNS[pattern](slug(first), slug(last))}@{domain.casefold()}"


def load_patterns() -> dict:
    path = config_path(PATTERN_FILE)
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def save_patterns(data: dict) -> None:
    path = config_path(PATTERN_FILE)
    temp = path.with_suffix(".json.tmp")
    temp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    temp.replace(path)


# ------------------------------------------------------------------- workbook
def ensure_sheet(wb):
    if SHEET in wb.sheetnames:
        ws = wb[SHEET]
        headers(ws, COLUMNS)
        return ws
    ws = wb.create_sheet(SHEET)
    for index, name in enumerate(COLUMNS, start=1):
        cell = ws.cell(1, index, name)
        cell.font = Font(bold=True)
        ws.column_dimensions[get_column_letter(index)].width = WIDTHS[index - 1]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}1"
    return ws


def application_lookup(wb, application_id: str) -> tuple[str, str]:
    ws = wb["Applications"]
    h = headers(ws, ["Application ID", "Company", "Role"])
    matches = [
        (row_value(v, h["Company"]), row_value(v, h["Role"]))
        for _, v in iter_value_rows(ws)
        if str(row_value(v, h["Application ID"]) or "").strip() == application_id
    ]
    if len(matches) != 1:
        raise RuntimeError(f"Expected one Applications row for {application_id}; found {len(matches)}.")
    return str(matches[0][0] or ""), str(matches[0][1] or "")


def next_contact_id(ws, h) -> str:
    numbers = []
    for _, v in iter_value_rows(ws):
        value = row_value(v, h["Contact ID"])
        if isinstance(value, str) and re.fullmatch(r"C-\d{4}", value):
            numbers.append(int(value[2:]))
    return f"C-{(max(numbers) + 1 if numbers else 1):04d}"


def first_blank(ws, column: int) -> int:
    row = 2
    while ws.cell(row, column).value not in (None, ""):
        row += 1
    return row


def verify_contact(path: Path, contact_id: str, expected: dict) -> None:
    check = load_workbook(path, read_only=True)
    try:
        ws = check[SHEET]
        h = headers(ws, COLUMNS)
        rows = [v for _, v in iter_value_rows(ws) if row_value(v, h["Contact ID"]) == contact_id]
        if len(rows) != 1:
            raise RuntimeError(f"Verification expected one row for {contact_id}; found {len(rows)}.")
        for name, value in expected.items():
            actual = row_value(rows[0], h[name])
            if str(actual or "") != str(value or ""):
                raise RuntimeError(f"Verification failed for {contact_id} {name}: {value!r} vs {actual!r}.")
    finally:
        check.close()


def cmd_add(args) -> None:
    if args.relationship not in RELATIONSHIPS:
        raise ValueError(f"--relationship must be one of {RELATIONSHIPS}")
    if args.confidence not in CONFIDENCE:
        raise ValueError(f"--confidence must be one of {CONFIDENCE}")
    if args.email_basis not in EMAIL_BASIS:
        raise ValueError(f"--email-basis must be one of {EMAIL_BASIS}")
    if args.email and "@" not in args.email:
        raise ValueError("--email is not an email address.")
    if args.confidence == "Confirmed" and not args.source_url:
        raise ValueError("A Confirmed contact needs --source-url.")
    book = require_workbook_writable()
    wb = load_workbook(book)
    try:
        company, role = application_lookup(wb, args.application_id)
        ws = ensure_sheet(wb)
        h = headers(ws, COLUMNS)
        for _, v in iter_value_rows(ws):
            if (
                str(row_value(v, h["Application ID"]) or "") == args.application_id
                and normalized(row_value(v, h["Contact Name"])) == normalized(args.name)
            ):
                raise RuntimeError(
                    f"Duplicate contact: {args.name} already recorded for {args.application_id}."
                )
        contact_id = next_contact_id(ws, h)
        row = first_blank(ws, h["Contact ID"])
        values = {
            "Contact ID": contact_id,
            "Application ID": args.application_id,
            "Company": company,
            "Role": role,
            "Contact Name": args.name,
            "Title": args.title,
            "Relationship": args.relationship,
            "Source URL": args.source_url,
            "Confidence": args.confidence,
            "Email": args.email,
            "Email Basis": args.email_basis,
            "Draft File": args.draft_file,
            "Status": "Drafted" if args.draft_file else "",
            "Date Added": datetime.now().strftime("%Y-%m-%d"),
            "Date Sent": "",
            "Notes": args.notes,
        }
        for name, value in values.items():
            ws.cell(row, h[name]).value = value
        expected = {k: values[k] for k in ("Application ID", "Contact Name", "Relationship", "Email")}
        _, backup = save_workbook_verified(
            wb, "contacts_add", lambda p: verify_contact(p, contact_id, expected)
        )
    except Exception:
        try:
            wb.close()
        except Exception:
            pass
        raise
    print(f"ADDED | {contact_id} | {args.application_id} | {args.name} | {args.relationship}")
    print(f"Backup: {backup}")


def read_contacts(application_id: str | None):
    wb = load_workbook(workbook_path(), read_only=True)
    try:
        if SHEET not in wb.sheetnames:
            return []
        ws = wb[SHEET]
        h = headers(ws, COLUMNS)
        out = []
        for _, v in iter_value_rows(ws):
            if not row_value(v, h["Contact ID"]):
                continue
            rec = {name: ("" if row_value(v, h[name]) is None else str(row_value(v, h[name]))) for name in COLUMNS}
            if application_id and rec["Application ID"] != application_id:
                continue
            out.append(rec)
        return out
    finally:
        wb.close()


def cmd_list(args) -> None:
    rows = read_contacts(args.application_id)
    if args.json:
        print(json.dumps(rows, indent=2, ensure_ascii=False))
        return
    if not rows:
        print("No contacts recorded.")
        return
    for r in rows:
        print(
            f"{r['Contact ID']} | {r['Application ID']} | {r['Company']} | {r['Contact Name']} "
            f"({r['Title']}) | {r['Relationship']} | {r['Confidence']} | {r['Email'] or 'no email'} "
            f"[{r['Email Basis']}] | {r['Status'] or '-'}"
        )


def cmd_update(args) -> None:
    if not args.status and not args.email:
        raise ValueError("Give --status and/or --email.")
    if args.status and args.status not in STATUSES:
        raise ValueError(f"--status must be one of {STATUSES}")
    if args.email:
        if "@" not in args.email:
            raise ValueError("--email is not an email address.")
        if args.email_basis not in EMAIL_BASIS:
            raise ValueError(f"--email-basis must be one of {EMAIL_BASIS}")
    book = require_workbook_writable()
    wb = load_workbook(book)
    try:
        ws = wb[SHEET]
        h = headers(ws, COLUMNS)
        target = [
            r for r, v in iter_value_rows(ws) if row_value(v, h["Contact ID"]) == args.contact_id
        ]
        if len(target) != 1:
            raise RuntimeError(f"Expected one row for {args.contact_id}; found {len(target)}.")
        row = target[0]
        expected = {}
        if args.status:
            ws.cell(row, h["Status"]).value = args.status
            expected["Status"] = args.status
            if args.status == "Sent":
                ws.cell(row, h["Date Sent"]).value = args.date or datetime.now().strftime("%Y-%m-%d")
        if args.email:
            ws.cell(row, h["Email"]).value = args.email
            ws.cell(row, h["Email Basis"]).value = args.email_basis
            expected["Email"] = args.email
            expected["Email Basis"] = args.email_basis
        _, backup = save_workbook_verified(
            wb, "contacts_update", lambda p: verify_contact(p, args.contact_id, expected)
        )
    except Exception:
        try:
            wb.close()
        except Exception:
            pass
        raise
    print(f"UPDATED | {args.contact_id} | {', '.join(f'{k}={v}' for k, v in expected.items())}")
    print(f"Backup: {backup}")


# -------------------------------------------------------------------- patterns
def cmd_pattern(args) -> None:
    data = load_patterns()
    domain = args.domain.casefold()
    if args.action == "get":
        entry = data.get(domain)
        print(json.dumps(entry, indent=2) if entry else f"No pattern cached for {domain}.")
        return
    if not args.pattern or args.pattern not in PATTERNS:
        raise ValueError(f"--pattern must be one of: {', '.join(PATTERNS)}")
    if not args.source:
        raise ValueError("--source is required: where was a real address at this domain seen?")
    data[domain] = {
        "pattern": args.pattern,
        "source": args.source,
        "example": args.example or "",
        "recorded": datetime.now().strftime("%Y-%m-%d"),
    }
    save_patterns(data)
    print(f"PATTERN | {domain} | {args.pattern}")


def cmd_guess(args) -> None:
    data = load_patterns()
    entry = data.get(args.domain.casefold())
    if entry:
        print(f"{build_email(entry['pattern'], args.name, args.domain)}  "
              f"(cached pattern {entry['pattern']}; source: {entry['source']})")
        return
    print(f"No cached pattern for {args.domain}. Unverified candidates, most common first:")
    for p in COMMON_ORDER:
        print(f"  {build_email(p, args.name, args.domain)}   [{p}]")


# --------------------------------------------------------------------- network
def cmd_network(args) -> None:
    path = config_path(NETWORK_FILE)
    if not path.exists():
        path.write_text(",".join(NETWORK_HEADER) + "\n", encoding="utf-8")
        print(f"Created empty {path}. Add people you know, one per line.")
        return
    needle_c = normalized(args.company or "")
    needle_d = (args.domain or "").casefold()
    hits = []
    with path.open(newline="", encoding="utf-8-sig") as handle:
        for rec in csv.DictReader(handle):
            if needle_c and needle_c in normalized(rec.get("Company")):
                hits.append(rec)
            elif needle_d and needle_d == (rec.get("Domain") or "").casefold():
                hits.append(rec)
    if args.json:
        print(json.dumps(hits, indent=2, ensure_ascii=False))
        return
    if not hits:
        print("No network contacts on file for that company.")
    for r in hits:
        print(f"{r['Name']} | {r.get('Title','')} | {r.get('How I Know Them','')} | {r.get('Email','') or 'no email'}")


def cmd_link(args) -> None:
    """Print LinkedIn search links for the user to open. Nothing is fetched."""
    from urllib.parse import quote

    def people(keywords: str) -> str:
        return (
            "https://www.linkedin.com/search/results/people/?keywords="
            f"{quote(keywords)}&network=%5B%22F%22%5D&origin=FACETED_SEARCH"
        )

    print(f"1st-degree connections who mention {args.company}:")
    print(f"  {people(args.company)}")
    if args.keywords:
        print(f"1st-degree connections at {args.company} for \"{args.keywords}\":")
        print(f"  {people(args.company + ' ' + args.keywords)}")
    print("Open it in your own LinkedIn, then paste the names, titles, and companies back.")
    print("Keywords search also lists former employees: check each person's current company.")


def cmd_network_add(args) -> None:
    path = config_path(NETWORK_FILE)
    if not path.exists():
        path.write_text(",".join(NETWORK_HEADER) + "\n", encoding="utf-8")
    with path.open(newline="", encoding="utf-8-sig") as handle:
        for rec in csv.DictReader(handle):
            if normalized(rec.get("Name")) == normalized(args.name) and normalized(
                rec.get("Company")
            ) == normalized(args.company):
                raise RuntimeError(f"{args.name} at {args.company} is already in {path.name}.")
    row = {
        "Name": args.name,
        "Company": args.company,
        "Domain": args.domain,
        "Title": args.title,
        "How I Know Them": args.how,
        "Email": args.email,
        "Notes": args.notes or f"Added {datetime.now().strftime('%Y-%m-%d')} from your LinkedIn 1st connections",
    }
    with path.open("a", newline="", encoding="utf-8") as handle:
        csv.DictWriter(handle, fieldnames=NETWORK_HEADER).writerow(row)
    print(f"NETWORK | {args.name} | {args.company}")


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = parser.add_subparsers(dest="command", required=True)

    a = sub.add_parser("add")
    a.add_argument("--application-id", required=True)
    a.add_argument("--name", required=True)
    a.add_argument("--title", default="")
    a.add_argument("--relationship", required=True)
    a.add_argument("--source-url", default="")
    a.add_argument("--confidence", required=True)
    a.add_argument("--email", default="")
    a.add_argument("--email-basis", default="Not found")
    a.add_argument("--draft-file", default="")
    a.add_argument("--notes", default="")
    a.set_defaults(func=cmd_add)

    l = sub.add_parser("list")
    l.add_argument("--application-id")
    l.add_argument("--json", action="store_true")
    l.set_defaults(func=cmd_list)

    u = sub.add_parser("update")
    u.add_argument("--contact-id", required=True)
    u.add_argument("--status")
    u.add_argument("--email")
    u.add_argument("--email-basis", default="Provided by contact")
    u.add_argument("--date")
    u.set_defaults(func=cmd_update)

    p = sub.add_parser("pattern")
    p.add_argument("action", choices=["get", "set"])
    p.add_argument("--domain", required=True)
    p.add_argument("--pattern")
    p.add_argument("--source")
    p.add_argument("--example")
    p.set_defaults(func=cmd_pattern)

    g = sub.add_parser("guess")
    g.add_argument("--domain", required=True)
    g.add_argument("--name", required=True)
    g.set_defaults(func=cmd_guess)

    n = sub.add_parser("network")
    n.add_argument("--company")
    n.add_argument("--domain")
    n.add_argument("--json", action="store_true")
    n.set_defaults(func=cmd_network)

    k = sub.add_parser("link")
    k.add_argument("--company", required=True)
    k.add_argument("--keywords", default="")
    k.set_defaults(func=cmd_link)

    na = sub.add_parser("network-add")
    na.add_argument("--name", required=True)
    na.add_argument("--company", required=True)
    na.add_argument("--domain", default="")
    na.add_argument("--title", default="")
    na.add_argument("--how", default="LinkedIn 1st connection")
    na.add_argument("--email", default="")
    na.add_argument("--notes", default="")
    na.set_defaults(func=cmd_network_add)

    args = parser.parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
