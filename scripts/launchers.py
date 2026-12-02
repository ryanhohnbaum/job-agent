"""Per-application "Mark Applied" launcher files (double-clickable from the file manager).

The launcher only starts scripts/mark_applied_prompt.py. That script is the confirmation gate:
it refuses to run without a live terminal, waits for the user to press Enter, and only then runs
`tracker mark-applied --confirmed-submitted`. Launchers hold no company or role text (only the
validated Application ID), so nothing from a job posting can end up in a shell script.
"""
from __future__ import annotations

import os
import re
import stat
import sys
from pathlib import Path

APP_ID = re.compile(r"^APP-\d{8}-\d{3}$")
SCRIPTS = Path(__file__).resolve().parent
PROMPT = SCRIPTS / "mark_applied_prompt.py"

NAMES = {"win32": "Mark_Applied.cmd", "darwin": "Mark Applied.command"}
LINUX_NAME = "Mark_Applied.sh"
ALL_NAMES = ("Mark_Applied.cmd", "Mark Applied.command", LINUX_NAME)


def launcher_name(platform: str | None = None) -> str:
    return NAMES.get(platform or sys.platform, LINUX_NAME)


def _sh_quote(value: str) -> str:
    return "'" + value.replace("'", "'\\''") + "'"


def _cmd_quote(value: str) -> str:
    return '"' + value.replace("%", "%%") + '"'


def launcher_text(app_id: str, root: Path, platform: str | None = None) -> str:
    if not APP_ID.match(app_id):
        raise ValueError(f"Refusing to write a launcher for malformed Application ID {app_id!r}.")
    python = sys.executable or "python3"
    platform = platform or sys.platform
    if platform == "win32":
        return (
            "@echo off\r\n"
            f"set \"JOB_AGENT_ROOT={str(root).replace('%', '%%')}\"\r\n"
            # Leave the application folder first: Windows cannot move a folder that is some
            # process's current directory, and the folder moves after a successful mark.
            "cd /d \"%JOB_AGENT_ROOT%\"\r\n"
            f"{_cmd_quote(python)} {_cmd_quote(str(PROMPT))} --application-id {app_id}\r\n"
            "pause\r\n"
        )
    return (
        "#!/bin/bash\n"
        f"export JOB_AGENT_ROOT={_sh_quote(str(root))}\n"
        "cd \"$JOB_AGENT_ROOT\" || exit 1\n"
        f"{_sh_quote(python)} {_sh_quote(str(PROMPT))} --application-id {app_id}\n"
        "echo\n"
        "read -r -p \"Press Enter to close.\" _\n"
    )


def write_launcher(folder: Path, app_id: str, root: Path, platform: str | None = None) -> Path:
    """Write the launcher for this OS into `folder` and make it executable. Returns its path."""
    path = folder / launcher_name(platform)
    text = launcher_text(app_id, root, platform)
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(text)
    if (platform or sys.platform) != "win32":
        path.chmod(path.stat().st_mode | stat.S_IXUSR | stat.S_IXGRP | stat.S_IXOTH)
    return path


def existing_launcher(folder: Path) -> Path | None:
    for name in ALL_NAMES:
        if (folder / name).exists():
            return folder / name
    return None
