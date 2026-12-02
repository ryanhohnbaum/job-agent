"""Cover letters: build a one-page Cover_Letter.docx and verify it, in code.

  build  spec.json [--out-dir <application folder> | --out file.docx]   Build, then verify.
  check  file.docx                                                      Verify an existing letter.

The formatting rules live here, not in skill prose:
  * Calibri 11 pt; margins 0.85" top/bottom, 1.0" left/right.
  * Every paragraph: space before 0, space after 8 pt, single line spacing.
  * No blank paragraphs. Vertical space comes from paragraph spacing; blank spacer paragraphs
    are what push a letter onto a nearly empty second page.
  * Exactly one page when rendered. A longer letter fails loudly instead of shipping.

Spec (JSON):
{
  "sender":   {"name": "...", "location": "...", "phone": "...", "email": "...", "linkedin": "..."},
  "date":     "December 1, 2026"            (optional; defaults to today),
  "addressee": ["Hiring Team", "Company"]   (lines of the address block),
  "title":    "Exact Job Title",
  "req_id":   "R123"                        (optional),
  "salutation": "Dear Hiring Team,"         (optional),
  "evidence": ["paragraph tied to the posting", "optional second paragraph"],
  "gaps":     "Short, honest paragraph naming real gaps.",
  "no_material_gaps": false                 (true only if there are genuinely none; replaces "gaps"),
  "closing":  "Closing paragraph.",
  "signoff":  "Sincerely,"                  (optional)
}
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.shared import Inches, Pt

from resume import FONT, _set_font, fonts_used, render_pdf

FILENAME = "Cover_Letter.docx"
FONT_SIZE = 11
MARGINS = {"top": 0.85, "bottom": 0.85, "left": 1.0, "right": 1.0}
SPACE_AFTER = 8


class CoverLetterError(RuntimeError):
    """The letter is malformed or fails verification."""


def _text(value, label: str) -> str:
    text = " ".join(str(value or "").split())
    if not text:
        raise CoverLetterError(f"{label} is empty. Every part of a letter must have text (no spacer paragraphs).")
    return text


def validate_spec(spec: dict) -> dict:
    sender = spec.get("sender") or {}
    name = _text(sender.get("name"), "sender.name")
    contact = [_text(sender[k], f"sender.{k}") for k in ("location", "phone", "email", "linkedin") if sender.get(k)]
    addressee = [_text(line, "addressee line") for line in (spec.get("addressee") or [])]
    if not addressee:
        raise CoverLetterError("addressee needs at least one line (for example the company name).")
    title = _text(spec.get("title"), "title")
    evidence = [_text(p, "evidence paragraph") for p in (spec.get("evidence") or [])]
    if not 1 <= len(evidence) <= 2:
        raise CoverLetterError(f"evidence needs 1 or 2 paragraphs tied to the posting; got {len(evidence)}.")
    if spec.get("no_material_gaps"):
        gaps = None
    else:
        gaps = _text(spec.get("gaps"), "gaps (write the honest gap paragraph, or set no_material_gaps: true)")
    return {
        "name": name,
        "contact": " | ".join(contact),
        "date": _text(spec.get("date") or datetime.now().strftime("%B %d, %Y").replace(" 0", " "), "date"),
        "addressee": addressee,
        "re": f"Re: {title}" + (f" ({_text(spec['req_id'], 'req_id')})" if spec.get("req_id") else ""),
        "salutation": _text(spec.get("salutation") or "Dear Hiring Team,", "salutation"),
        "evidence": evidence,
        "gaps": gaps,
        "closing": _text(spec.get("closing"), "closing"),
        "signoff": _text(spec.get("signoff") or "Sincerely,", "signoff"),
    }


def _add(doc, lines, bold=False) -> None:
    """One paragraph. Several lines become soft line breaks inside it, never extra paragraphs."""
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before, pf.space_after, pf.line_spacing = Pt(0), Pt(SPACE_AFTER), 1.0
    lines = [lines] if isinstance(lines, str) else list(lines)
    for i, line in enumerate(lines):
        run = p.add_run(line)
        _set_font(run, FONT_SIZE, bold)
        if i < len(lines) - 1:
            run.add_break()


def build_cover_letter(spec: dict, out: Path, verify: bool = True, outdir: Path | None = None) -> Path:
    """Build the letter at `out`. With verify=True, fail unless it renders to exactly one page."""
    v = validate_spec(spec)
    doc = Document()
    section = doc.sections[0]
    section.top_margin, section.bottom_margin = Inches(MARGINS["top"]), Inches(MARGINS["bottom"])
    section.left_margin, section.right_margin = Inches(MARGINS["left"]), Inches(MARGINS["right"])
    normal = doc.styles["Normal"]
    normal.font.name, normal.font.size = FONT, Pt(FONT_SIZE)

    _add(doc, [v["name"]] + ([v["contact"]] if v["contact"] else []), bold=False)
    doc.paragraphs[0].runs[0].font.bold = True
    _add(doc, v["date"])
    _add(doc, v["addressee"])
    _add(doc, v["re"], bold=True)
    _add(doc, v["salutation"])
    for paragraph in v["evidence"]:
        _add(doc, paragraph)
    if v["gaps"]:
        _add(doc, v["gaps"])
    _add(doc, v["closing"])
    _add(doc, [v["signoff"], v["name"]])

    out.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out)
    if verify:
        verify_cover_letter(out, outdir)
    return out


def verify_cover_letter(docx: Path, outdir: Path | None = None) -> int:
    """Check structure and render. Raises CoverLetterError on any failure; returns the page count."""
    import tempfile

    from pypdf import PdfReader

    doc = Document(docx)
    problems = []
    for i, p in enumerate(doc.paragraphs, 1):
        if not p.text.strip():
            problems.append(f"paragraph {i} is blank (spacer paragraphs are not allowed)")
        pf = p.paragraph_format
        if pf.space_before != Pt(0) or pf.space_after != Pt(SPACE_AFTER) or pf.line_spacing != 1.0:
            problems.append(f"paragraph {i} spacing is not 0 / {SPACE_AFTER} pt / 1.0")
    sec = doc.sections[0]
    for side, want in MARGINS.items():
        if abs(getattr(sec, f"{side}_margin").inches - want) > 0.01:
            problems.append(f"{side} margin is not {want} in")
    odd_fonts = fonts_used(docx) - {FONT}
    if odd_fonts:
        problems.append(f"non-{FONT} fonts: {sorted(odd_fonts)}")
    outdir = outdir or Path(tempfile.mkdtemp(prefix="jobagent_letter_"))
    pages = len(PdfReader(str(render_pdf(docx, outdir))).pages)
    if pages != 1:
        problems.append(f"letter renders to {pages} pages; it must be exactly 1. Shorten the text.")
    if problems:
        raise CoverLetterError(f"{docx.name} failed verification: " + "; ".join(problems))
    return pages


def cmd_build(args) -> None:
    spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
    if args.out:
        out = Path(args.out)
    elif args.out_dir:
        out = Path(args.out_dir) / FILENAME
    else:
        raise SystemExit("Give --out-dir <application folder> or --out <file.docx>.")
    build_cover_letter(spec, out)
    print(f"WROTE {out}\nVERIFIED: 1 page, Calibri {FONT_SIZE} pt, no blank paragraphs")


def cmd_check(args) -> None:
    pages = verify_cover_letter(Path(args.docx))
    print(f"VERIFIED: {pages} page, formatting rules satisfied")


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description="JobAgent cover letter tools.")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("build", help="Build and verify a one-page Cover_Letter.docx from a JSON spec.")
    p.add_argument("spec")
    p.add_argument("--out-dir", help="Application folder; writes Cover_Letter.docx there.")
    p.add_argument("--out", help="Explicit output file.")
    p.set_defaults(func=cmd_build)
    p = sub.add_parser("check", help="Verify an existing letter (one page, spacing, no blank paragraphs).")
    p.add_argument("docx")
    p.set_defaults(func=cmd_check)
    args = parser.parse_args(argv)
    try:
        args.func(args)
    except CoverLetterError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
