"""Experience bank: index your own documents and keep a verified, searchable list of what you have done.

  scan                      Read everything under Evidence/, classify it, cache its text (incremental).
  sources                   List indexed documents with type, evidence tier, and warnings.
  set-type --file F --type T    Correct a misclassified document.
  validate                  Check bank entries: provenance, quotes found in the source, numbers, conflicts.
  stats                     Counts by status, tier, and employer.
  show <id>                 Print one entry.
  set-status --ids a,b --status confirmed|proposed|rejected     The user's confirmation step.

Layout inside the workspace (all private; the repo's .gitignore blocks it):
  Evidence/                          Drop resumes, annual reviews, quarterly summaries, brag docs, here (any folders).
  Config/experience_bank/_sources.json   Manifest: one record per document.
  Config/experience_bank/_text/          Extracted text cache (one file per document version).
  Config/experience_bank/entries/*.yaml  The bank: accomplishments with provenance. Proposed by Claude, confirmed by you.

Rules the code enforces:
  * An entry needs at least one source, and each source quote must appear verbatim in that document's text.
  * Every number in an entry's claim must appear in one of its quotes. No invented metrics.
  * Only entries with status "confirmed" may be used to tailor a resume.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime
from pathlib import Path

import yaml

from common import config_dir, jobagent_root

DOC_TYPES = ("resume", "quarterly_summary", "annual_review", "other")
# How much weight a document type deserves as evidence of what the user actually did.
TIER_BY_TYPE = {
    "resume": "vouched",              # the user wrote it and sent it to employers
    "quarterly_summary": "self_reported",
    "annual_review": "third_party",   # often a manager's words, plus ratings and pay: extract with care
    "other": "unclassified",
}
STATUSES = ("proposed", "confirmed", "rejected")
SUPPORTED = {".docx", ".pdf", ".md", ".txt", ".csv", ".xlsx", ".pptx"}
UNSUPPORTED_HINT = {".doc": "convert to .docx", ".rtf": "convert to .docx", ".pages": "export to .docx or PDF",
                    ".odt": "export to .docx", ".gdoc": "download as .docx"}

# Content that must never be copied into the bank: ratings, pay, and other people's feedback.
SENSITIVE_PATTERNS = {
    "rating": re.compile(r"\b(overall rating|performance rating|exceeds expectations|meets expectations|needs improvement|calibrat\w+)\b", re.I),
    "compensation": re.compile(r"\b(salary|bonus|merit increase|equity grant|stock grant|base pay|compensation)\b", re.I),
    "peer_feedback": re.compile(r"\b(peer feedback|360|manager comments?|reviewer comments?)\b", re.I),
}
TYPE_HINTS = (
    ("annual_review", re.compile(r"(annual|year[- ]end|mid[- ]year|performance|appraisal|self[- ]?(assessment|review|evaluation)|review)", re.I)),
    ("quarterly_summary", re.compile(r"(quarter|\bq[1-4]\b|qbr|\bokr\b|monthly|weekly|status update|highlights?|brag)", re.I)),
    ("resume", re.compile(r"(resume|r[eé]sum[eé]|\bcv\b)", re.I)),
)


def bank_dir() -> Path:
    return config_dir() / "experience_bank"


def evidence_dir() -> Path:
    return jobagent_root() / "Evidence"


def manifest_path() -> Path:
    return bank_dir() / "_sources.json"


def load_manifest() -> dict:
    path = manifest_path()
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {"sources": {}}


def norm(text: str) -> str:
    """Whitespace- and punctuation-quote-insensitive form, for verbatim-quote checks."""
    text = text.replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"')
    text = text.replace("–", "-").replace("—", "-").replace("•", " ")
    return re.sub(r"\s+", " ", text).strip().casefold()


# ---------------------------------------------------------------- extraction

def extract_text(path: Path) -> tuple[str, list[str]]:
    """(text, warnings). Never raises on a bad document: it reports instead."""
    ext, warnings = path.suffix.lower(), []
    try:
        if ext == ".docx":
            from docx import Document
            doc = Document(path)
            parts = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells))
            text = "\n".join(parts)
        elif ext == ".pdf":
            from pypdf import PdfReader
            reader = PdfReader(str(path))
            text = "\n".join((page.extract_text() or "") for page in reader.pages)
            if len(reader.pages) and len(text.strip()) < 80 * len(reader.pages) * 0.25:
                warnings.append("little extractable text: likely a scanned PDF (needs OCR or a text export)")
        elif ext in (".md", ".txt", ".csv"):
            text = path.read_text(encoding="utf-8", errors="replace")
        elif ext == ".xlsx":
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True, data_only=True)
            lines = []
            for ws in wb.worksheets:
                lines.append(f"## sheet: {ws.title}")
                for row in ws.iter_rows(values_only=True):
                    cells = [str(c) for c in row if c not in (None, "")]
                    if cells:
                        lines.append(" | ".join(cells))
            wb.close()
            text = "\n".join(lines)
        elif ext == ".pptx":
            try:
                from pptx import Presentation
            except ImportError:
                return "", ["python-pptx is not installed; export the deck to PDF or install python-pptx"]
            lines = []
            for i, slide in enumerate(Presentation(path).slides, 1):
                lines.append(f"## slide {i}")
                lines += [sh.text_frame.text for sh in slide.shapes if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip()]
            text = "\n".join(lines)
        else:
            return "", [f"unsupported type {ext}"]
    except Exception as exc:  # noqa: BLE001  (a corrupt or locked file must not stop the scan)
        return "", [f"could not read: {type(exc).__name__}: {exc}"]
    return text, warnings


def classify(path: Path, text: str) -> tuple[str, str]:
    """(doc_type, reason). Filename and folder first, then the opening of the text."""
    name = "/".join(path.parts[-3:])
    for doc_type, pattern in TYPE_HINTS:
        if pattern.search(name):
            return doc_type, f"name/folder matches {doc_type}"
    head = text[:1500]
    for doc_type, pattern in TYPE_HINTS:
        if pattern.search(head):
            return doc_type, f"opening text matches {doc_type}"
    return "other", "no signal; classify manually in _sources.json if needed"


def guess_period(path: Path, text: str) -> str:
    years = re.findall(r"\b(20[0-3]\d)\b", path.name) or re.findall(r"\b(20[0-3]\d)\b", text[:2000])
    return years[0] if years else ""


def sha(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ---------------------------------------------------------------- scan

def cmd_scan(args) -> None:
    ev = evidence_dir()
    if not ev.is_dir():
        raise FileNotFoundError(f"{ev} does not exist. Run `init` (it creates Evidence/), then drop your documents there.")
    (bank_dir() / "_text").mkdir(parents=True, exist_ok=True)
    (bank_dir() / "entries").mkdir(parents=True, exist_ok=True)
    manifest = load_manifest()
    known = manifest["sources"]
    seen, new, changed, unchanged, skipped = set(), 0, 0, 0, []

    for path in sorted(p for p in ev.rglob("*") if p.is_file()):
        rel = path.relative_to(ev).as_posix()
        if path.name.startswith(("~$", ".")) or any(part.startswith(".") for part in path.relative_to(ev).parts):
            continue
        if rel == "README.md":  # the guide that init writes, not one of the user's documents
            continue
        if path.suffix.lower() not in SUPPORTED:
            hint = UNSUPPORTED_HINT.get(path.suffix.lower(), "not a supported type")
            skipped.append((rel, hint))
            continue
        seen.add(rel)
        digest = sha(path)
        prior = known.get(rel)
        if prior and prior.get("sha256") == digest and not args.rebuild:
            prior["missing"] = False
            unchanged += 1
            continue
        text, warnings = extract_text(path)
        doc_type, reason = (prior or {}).get("doc_type_override") or None, ""
        if doc_type:
            reason = "set by user"
        else:
            doc_type, reason = classify(path, text)
        text_file = f"{digest[:16]}.txt"
        (bank_dir() / "_text" / text_file).write_text(text, encoding="utf-8")
        record = {
            "sha256": digest, "text_file": text_file, "chars": len(text), "doc_type": doc_type,
            "doc_type_reason": reason, "tier": TIER_BY_TYPE[doc_type], "period": guess_period(path, text),
            "sensitive_markers": sorted(k for k, pat in SENSITIVE_PATTERNS.items() if pat.search(text)),
            "warnings": warnings, "scanned_at": datetime.now().isoformat(timespec="seconds"), "missing": False,
        }
        if prior and prior.get("doc_type_override"):
            record["doc_type_override"] = prior["doc_type_override"]
        known[rel] = record
        changed += 1 if prior else 0
        new += 0 if prior else 1

    gone = [rel for rel in known if rel not in seen]
    for rel in gone:
        known[rel]["missing"] = True
    manifest["updated"] = datetime.now().isoformat(timespec="seconds")
    manifest_path().write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"SCAN | {new} new | {changed} changed | {unchanged} unchanged | {len(gone)} no longer present | {len(skipped)} skipped")
    for rel, hint in skipped:
        print(f"  SKIPPED {rel}: {hint}")
    cmd_sources(argparse.Namespace(only_warnings=True))


def cmd_set_type(args) -> None:
    if args.type not in DOC_TYPES:
        raise SystemExit(f"type must be one of {DOC_TYPES}")
    manifest = load_manifest()
    rec = manifest["sources"].get(args.file)
    if not rec:
        raise SystemExit(f"{args.file!r} is not in the manifest. Use the path shown by `sources`.")
    rec.update(doc_type=args.type, doc_type_override=args.type, tier=TIER_BY_TYPE[args.type], doc_type_reason="set by user")
    manifest_path().write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"SET {args.file} -> {args.type} ({TIER_BY_TYPE[args.type]})")


def cmd_sources(args) -> None:
    sources = load_manifest()["sources"]
    if not sources:
        print("No documents indexed yet. Put files in Evidence/ and run `scan`.")
        return
    by_type: dict[str, int] = {}
    for rel, rec in sorted(sources.items()):
        by_type[rec["doc_type"]] = by_type.get(rec["doc_type"], 0) + 1
        notes = list(rec["warnings"]) + ([f"contains {', '.join(rec['sensitive_markers'])} (never copy these)"] if rec["sensitive_markers"] else [])
        if rec.get("missing"):
            notes.append("file no longer in Evidence/")
        if getattr(args, "only_warnings", False):
            if notes:
                print(f"  NOTE {rel}: {'; '.join(notes)}")
            continue
        print(f"{rec['doc_type']:<18} {rec['tier']:<14} {rec['period'] or '----':<5} {rec['chars']:>7} chars  {rel}")
        for note in notes:
            print(f"    - {note}")
    print("TOTAL " + ", ".join(f"{n} {t}" for t, n in sorted(by_type.items())))


# ---------------------------------------------------------------- entries

def load_entries() -> list[tuple[Path, dict]]:
    out = []
    for path in sorted((bank_dir() / "entries").glob("*.yaml")):
        data = yaml.safe_load(path.read_text(encoding="utf-8")) or []
        items = data.get("entries", []) if isinstance(data, dict) else data
        out.extend((path, item) for item in items)
    return out


NUMBER = re.compile(r"(?<![\w.])[$]?\d[\d,]*(?:\.\d+)?\s?(?:%|x|k|m|b|\+)?", re.I)


def numbers_in(text: str) -> set[str]:
    found = set()
    for m in NUMBER.findall(text):
        token = re.sub(r"[\s,$]", "", m).casefold()
        if token and not re.fullmatch(r"(19|20)\d\d", token):  # bare years are not metrics
            found.add(token)
    return found


def validate_entries() -> tuple[list[str], list[str]]:
    errors, warnings = [], []
    sources = load_manifest()["sources"]
    texts: dict[str, str] = {}
    ids: dict[str, Path] = {}

    def source_text(rel: str) -> str | None:
        if rel not in sources:
            return None
        if rel not in texts:
            texts[rel] = norm((bank_dir() / "_text" / sources[rel]["text_file"]).read_text(encoding="utf-8"))
        return texts[rel]

    entries = load_entries()
    for path, e in entries:
        eid = str(e.get("id") or "").strip()
        where = f"{path.name}:{eid or '(no id)'}"
        if not eid:
            errors.append(f"{where}: missing id")
            continue
        if eid in ids:
            errors.append(f"{where}: duplicate id (also in {ids[eid].name})")
        ids[eid] = path
        for field in ("employer", "claim", "status"):
            if not str(e.get(field) or "").strip():
                errors.append(f"{where}: missing {field}")
        if e.get("status") not in STATUSES:
            errors.append(f"{where}: status must be one of {STATUSES}")
        quotes = []
        srcs = e.get("sources") or []
        if not srcs:
            errors.append(f"{where}: no sources. Every entry must cite a document.")
        for s in srcs:
            rel, quote = str(s.get("file") or ""), str(s.get("quote") or "")
            text = source_text(rel)
            if text is None:
                errors.append(f"{where}: source {rel!r} is not in the manifest (run scan, or fix the path)")
                continue
            if not quote.strip():
                errors.append(f"{where}: a source for {rel!r} has no quote")
            elif norm(quote) not in text:
                errors.append(f"{where}: quote not found verbatim in {rel!r}: {quote[:70]!r}")
            else:
                quotes.append(quote)
        claim_nums = numbers_in(str(e.get("claim") or ""))
        quote_nums = numbers_in(" ".join(quotes))
        missing = sorted(claim_nums - quote_nums)
        if missing and quotes:
            errors.append(f"{where}: numbers in the claim that no quote supports: {missing}")
        for pat_name, pat in SENSITIVE_PATTERNS.items():
            if pat.search(str(e.get("claim") or "")):
                errors.append(f"{where}: claim contains {pat_name} language. Ratings, pay, and peer feedback never go in the bank.")
        for field in ("skills", "industries", "functions"):
            if not e.get(field):
                warnings.append(f"{where}: no {field} tags (hurts matching)")
        source_tiers = {sources[str(s.get("file") or "")]["tier"] for s in srcs if str(s.get("file") or "") in sources}
        if source_tiers and e.get("tier") not in source_tiers:
            errors.append(f"{where}: tier {e.get('tier')!r} does not match its sources' tier(s) {sorted(source_tiers)}")
        if e.get("status") == "confirmed" and e.get("conflicts_with"):
            warnings.append(f"{where}: confirmed but has unresolved conflicts_with {e['conflicts_with']}")
    all_ids = set(ids)
    for path, e in entries:
        for other in e.get("conflicts_with") or []:
            if other not in all_ids:
                errors.append(f"{path.name}:{e.get('id')}: conflicts_with unknown id {other!r}")
    return errors, warnings


def cmd_validate(args) -> None:
    errors, warnings = validate_entries()
    n = len(load_entries())
    for w in warnings:
        print(f"WARN  {w}")
    for e in errors:
        print(f"ERROR {e}")
    print(f"VALIDATED {n} entries: {len(errors)} errors, {len(warnings)} warnings")
    sys.exit(1 if errors else 0)


def cmd_stats(args) -> None:
    entries = [e for _, e in load_entries()]
    if not entries:
        print("The bank has no entries yet.")
        return
    for field in ("status", "tier", "employer"):
        counts: dict[str, int] = {}
        for e in entries:
            counts[str(e.get(field) or "-")] = counts.get(str(e.get(field) or "-"), 0) + 1
        print(f"{field}: " + ", ".join(f"{k}={v}" for k, v in sorted(counts.items(), key=lambda kv: -kv[1])))
    print(f"conflicts open: {sum(1 for e in entries if e.get('conflicts_with') and e.get('status') != 'rejected')}")


def cmd_show(args) -> None:
    for _, e in load_entries():
        if e.get("id") == args.id:
            print(yaml.safe_dump(e, sort_keys=False, allow_unicode=True, width=100))
            return
    raise SystemExit(f"No entry {args.id!r}.")


def cmd_set_status(args) -> None:
    if args.status not in STATUSES:
        raise SystemExit(f"status must be one of {STATUSES}")
    wanted = {i.strip() for i in args.ids.split(",") if i.strip()}
    if args.status == "confirmed":
        # Only entries that pass validation can be confirmed: a confirmed entry is trusted by tailoring.
        errors, _ = validate_entries()
        blocked = sorted(i for i in wanted if any(f":{i}:" in err for err in errors))
        if blocked:
            for err in errors:
                if any(f":{i}:" in err for i in blocked):
                    print(f"ERROR {err}")
            raise SystemExit(f"Refusing to confirm entries that fail validation: {blocked}. Fix them first.")
    changed = set()
    for path in sorted((bank_dir() / "entries").glob("*.yaml")):
        data = yaml.safe_load(path.read_text(encoding="utf-8")) or []
        items = data.get("entries", []) if isinstance(data, dict) else data
        hit = False
        for e in items:
            if e.get("id") in wanted:
                e["status"] = args.status
                if args.status == "confirmed":
                    e["confirmed_on"] = datetime.now().strftime("%Y-%m-%d")
                changed.add(e["id"])
                hit = True
        if hit:
            payload = {"entries": items} if isinstance(data, dict) else items
            path.write_text(yaml.safe_dump(payload, sort_keys=False, allow_unicode=True, width=100), encoding="utf-8")
    missing = wanted - changed
    print(f"SET {len(changed)} entr{'y' if len(changed) == 1 else 'ies'} to {args.status}" + (f" | not found: {sorted(missing)}" if missing else ""))
    sys.exit(1 if missing else 0)


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description="JobAgent experience bank.")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("scan", help="Index Evidence/ (incremental).")
    p.add_argument("--rebuild", action="store_true", help="Re-extract every document even if unchanged.")
    p.set_defaults(func=cmd_scan)
    p = sub.add_parser("sources", help="List indexed documents.")
    p.set_defaults(func=cmd_sources, only_warnings=False)
    p = sub.add_parser("set-type", help="Correct a document's type (resume, quarterly_summary, annual_review, other).")
    p.add_argument("--file", required=True, help="Path as shown by `sources`, relative to Evidence/.")
    p.add_argument("--type", required=True)
    p.set_defaults(func=cmd_set_type)
    p = sub.add_parser("validate", help="Check every entry against its sources.")
    p.set_defaults(func=cmd_validate)
    p = sub.add_parser("stats")
    p.set_defaults(func=cmd_stats)
    p = sub.add_parser("show")
    p.add_argument("id")
    p.set_defaults(func=cmd_show)
    p = sub.add_parser("set-status", help="Mark entries confirmed, proposed, or rejected (the user's decision).")
    p.add_argument("--ids", required=True, help="Comma-separated entry ids.")
    p.add_argument("--status", required=True)
    p.set_defaults(func=cmd_set_status)
    args = parser.parse_args(argv)
    args.func(args)


if __name__ == "__main__":
    main()
