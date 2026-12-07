#!/usr/bin/env python3
"""check_env.py — Quick cross-platform environment check for tab2word."""

from __future__ import annotations

import importlib.util
import json
import platform
import shutil
import sys
from pathlib import Path

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))
from tab2word import BUILTIN_JOURNAL_PRESETS, find_journal_presets_repo  # noqa: E402


def main() -> int:
    os_name = platform.system()
    if os_name == "Windows":
        has_clip = shutil.which("powershell") is not None
    elif os_name == "Darwin":
        has_clip = shutil.which("pbcopy") is not None
    else:
        has_clip = any(shutil.which(t) is not None for t in ("wl-copy", "xclip", "xsel"))

    jp_repo = find_journal_presets_repo()
    report = {
        "os": os_name,
        "python": platform.python_version(),
        "docx_engine": "stdlib-ooxml (zero external dependencies)",
        "supported_formats": ["docx", "html", "latex"],
        "clipboard_available": has_clip,
        "journal_presets_repo": str(jp_repo)
        if jp_repo
        else f"built-in fallback ({len(BUILTIN_JOURNAL_PRESETS)} core presets)",
        "pdf_crop_pymupdf": importlib.util.find_spec("fitz") is not None,
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
