"""Create a JobAgent workspace: folders, tracker workbook, and starter config."""
from __future__ import annotations

import argparse
import shutil
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from schema import APPLICATION_HEADERS, CORRESPONDENCE_HEADERS, SEARCH_ACTIVITY_HEADERS, STATUSES

PLUGIN_ROOT = Path(__file__).resolve().parent.parent


def style_sheet(ws, header_row: list[str]) -> None:
    ws.append(header_row)
    fill = PatternFill("solid", fgColor="1F3864")
    for idx, cell in enumerate(ws[1], start=1):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        ws.column_dimensions[get_column_letter(idx)].width = max(14, min(40, len(header_row[idx - 1]) + 4))
    ws.freeze_panes = "A2"


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description="Create a JobAgent workspace.")
    parser.add_argument("--root", required=True, help="Folder to create/use as the workspace.")
    args = parser.parse_args(argv)

    root = Path(args.root).expanduser().resolve()
    for sub in ("Applications", "Templates", "Config", "Backups", "Logs", "Evidence",
                "Config/experience_bank/entries", "Config/experience_bank/_text"):
        (root / sub).mkdir(parents=True, exist_ok=True)

    book = root / "Job_Search_Log.xlsx"
    if book.exists():
        print(f"KEPT existing tracker: {book}")
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Applications"
        style_sheet(ws, APPLICATION_HEADERS)
        style_sheet(wb.create_sheet("Correspondence"), CORRESPONDENCE_HEADERS)
        style_sheet(wb.create_sheet("Search Activity"), SEARCH_ACTIVITY_HEADERS)
        guide = wb.create_sheet("Status Guide")
        guide.append(["Status"])
        for status in STATUSES:
            guide.append([status])
        wb.save(book)
        print(f"CREATED tracker: {book}")

    for name in ("profile.yaml", "search_rules.yaml", "sweep_sources.yaml", "sweep_settings.yaml"):
        dest = root / "Config" / name
        if dest.exists():
            print(f"KEPT existing config: {dest}")
        else:
            shutil.copy2(PLUGIN_ROOT / "templates" / f"{name}.template", dest)
            print(f"CREATED config: {dest}")

    evidence_readme = root / "Evidence" / "README.md"
    if not evidence_readme.exists():
        evidence_readme.write_text(
            "# Evidence\n\nDrop your own documents here, in any folders: old resumes, annual reviews, quarterly\n"
            "summaries, brag docs, performance self-assessments, project write-ups. Types: .docx .pdf .md .txt .csv\n"
            ".xlsx .pptx. Convert .doc/.rtf/.pages first, and use text-based PDFs (scans are flagged).\n\n"
            "Then ask Claude to build your experience bank (the jobagent-bank skill). Nothing here is uploaded or\n"
            "committed. Reviews often contain ratings, pay, and other people's feedback: those are never copied into the bank.\n",
            encoding="utf-8")
        print(f"CREATED evidence folder guide: {evidence_readme}")

    extra = root / "Config" / "extra_facts.md"
    if extra.exists():
        print(f"KEPT existing config: {extra}")
    else:
        shutil.copy2(PLUGIN_ROOT / "templates" / "extra_facts.md.template", extra)
        print(f"CREATED config: {extra}")

    ignore = root / ".gitignore"
    if not ignore.exists():
        ignore.write_text("# Personal job-search data. Never commit this workspace.\n*\n", encoding="utf-8")

    print(f"WORKSPACE READY: {root}")


if __name__ == "__main__":
    main()
