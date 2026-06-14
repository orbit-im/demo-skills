#!/usr/bin/env python3
"""Notify on macOS when Codex finishes a turn and waits for the user."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

DEFAULT_SOUND_FILE = "/System/Library/Sounds/Glass.aiff"
DEFAULT_TITLE = "Codex"
DEFAULT_SUBTITLE = "응답 대기 상태"
MAX_MESSAGE_LEN = 140


def load_payload() -> dict:
    raw = sys.stdin.read().strip()
    if not raw:
        return {}
    try:
        payload = json.loads(raw)
    except json.JSONDecodeError:
        return {}
    return payload if isinstance(payload, dict) else {}


def trim_message(message: str) -> str:
    compact = " ".join(message.split())
    if len(compact) <= MAX_MESSAGE_LEN:
        return compact
    return compact[: MAX_MESSAGE_LEN - 1] + "…"


def run_command(command: list[str]) -> None:
    subprocess.run(
        command,
        check=False,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )


def main() -> int:
    payload = load_payload()
    if payload.get("hook_event_name") != "Stop":
        return 0

    if payload.get("stop_hook_active"):
        return 0

    message = trim_message(payload.get("last_assistant_message") or "Codex가 입력을 기다리고 있습니다.")
    title = os.environ.get("CODEX_STOP_NOTIFY_TITLE", DEFAULT_TITLE)
    subtitle = os.environ.get("CODEX_STOP_NOTIFY_SUBTITLE", DEFAULT_SUBTITLE)
    sound_file = Path(os.environ.get("CODEX_STOP_SOUND_FILE", DEFAULT_SOUND_FILE))
    dry_run = os.environ.get("CODEX_NOTIFY_DRY_RUN") == "1"

    notification_script = (
        f'display notification "{message}" '
        f'with title "{title}" '
        f'subtitle "{subtitle}"'
    )

    if dry_run:
        print(
            json.dumps(
                {
                    "title": title,
                    "subtitle": subtitle,
                    "message": message,
                    "sound_file": str(sound_file),
                }
            )
        )
        return 0

    run_command(["osascript", "-e", notification_script])

    if sound_file.exists():
        run_command(["afplay", str(sound_file)])
    else:
        run_command(["osascript", "-e", "beep"])

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
