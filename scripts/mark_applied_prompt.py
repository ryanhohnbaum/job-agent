"""Interactive "Mark Applied" confirmation, started by the per-application launcher file.

This prompt IS the confirmation gate for marking an application Applied. It never runs without a
live terminal and never accepts a pre-answered confirmation: the user must press Enter.
"""
from __future__ import annotations

import argparse
import os
import sys
from datetime import datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from launchers import APP_ID  # noqa: E402


def describe(application_id: str) -> str:
    """Company and role for the prompt, read (read-only) from the tracker."""
    from openpyxl import load_workbook

    from common import headers, iter_value_rows, row_value, workbook_path

    wb = load_workbook(workbook_path(), read_only=True)
    try:
        ws = wb["Applications"]
        h = headers(ws, ["Application ID", "Company", "Role"])
        for _, values in iter_value_rows(ws):
            if str(row_value(values, h["Application ID"]) or "").strip() == application_id:
                return f"{row_value(values, h['Company'])} - {row_value(values, h['Role'])}"
    finally:
        wb.close()
    raise SystemExit(f"{application_id} was not found in the tracker.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Confirm and mark one application Applied.")
    parser.add_argument("--application-id", required=True)
    args = parser.parse_args()

    if not APP_ID.match(args.application_id):
        raise SystemExit("Malformed Application ID.")
    if not (sys.stdin.isatty() and sys.stdout.isatty()):
        raise SystemExit("This confirmation must be run interactively, in a terminal. It cannot be scripted.")

    label = describe(args.application_id)
    print(f"Mark {label} ({args.application_id}) as Applied?")
    print("Only continue if you already submitted it on the employer's site.")
    try:
        input("Press Enter to confirm, or Ctrl+C to cancel: ")
        raw = input("Submission date as YYYY-MM-DD (blank = today): ").strip()
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled. Nothing was changed.")
        raise SystemExit(1)
    argv = ["mark-applied", "--application-id", args.application_id, "--confirmed-submitted"]
    if raw:
        try:
            datetime.strptime(raw, "%Y-%m-%d")
        except ValueError:
            raise SystemExit("Date must look like 2026-12-01. Nothing was changed.")
        argv += ["--date", raw]

    os.chdir(os.environ.get("JOB_AGENT_ROOT") or Path.home())
    import tracker

    tracker.main(argv)


if __name__ == "__main__":
    main()
