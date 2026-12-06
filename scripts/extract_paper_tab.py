#!/usr/bin/env python3
"""
extract_paper_tab.py — Extract target tables by number from .tex, .md, or .pdf papers.

Usage:
  python3 scripts/extract_paper_tab.py paper.tex --tab "1, 3-4"
  python3 scripts/extract_paper_tab.py paper.pdf --tab "2"
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import tempfile
from pathlib import Path
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass


def parse_number_spec(spec: str) -> list[int]:
    nums: list[int] = []
    for part in re.split(r"[,，\s]+", spec.strip()):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            nums.extend(range(int(a), int(b) + 1))
        else:
            nums.append(int(part))
    return sorted(set(nums))


def roman_to_int(s: str) -> int | None:
    vals = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100}
    total = 0
    prev = 0
    for ch in reversed(s.upper()):
        if ch not in vals:
            return None
        v = vals[ch]
        total += -v if v < prev else v
        prev = v
    return total if total > 0 else None


def extract_from_tex(path: Path, targets: list[int]) -> dict[str, Any]:
    src = path.read_text(encoding="utf-8", errors="replace")
    blocks = re.findall(r"\\begin\{table\*?\}[\s\S]*?\\end\{table\*?\}", src)
    results = []
    for idx, blk in enumerate(blocks, 1):
        if targets and idx not in targets:
            continue
        cap_m = re.search(r"\\caption\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}", blk)
        results.append(
            {
                "table_number": idx,
                "caption": cap_m.group(1).strip() if cap_m else "",
                "latex": blk.strip(),
            }
        )
    return {
        "source": str(path),
        "mode": "tex-structured",
        "total_tables_found": len(blocks),
        "matched": results,
    }


def extract_from_md(path: Path, targets: list[int]) -> dict[str, Any]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    tables: list[str] = []
    buf: list[str] = []
    for ln in lines:
        if "|" in ln:
            buf.append(ln)
        else:
            if len(buf) >= 2 and any(re.search(r"-{2,}", b) for b in buf):
                tables.append("\n".join(buf))
            buf = []
    if len(buf) >= 2 and any(re.search(r"-{2,}", b) for b in buf):
        tables.append("\n".join(buf))

    results = []
    for idx, tbl in enumerate(tables, 1):
        if targets and idx not in targets:
            continue
        results.append({"table_number": idx, "markdown": tbl})
    return {
        "source": str(path),
        "mode": "md-structured",
        "total_tables_found": len(tables),
        "matched": results,
    }


def extract_from_pdf(path: Path, targets: list[int], out_dir: Path | None = None) -> dict[str, Any]:
    try:
        import fitz  # type: ignore
    except Exception:
        return {
            "source": str(path),
            "mode": "agent-direct-read",
            "requested": targets,
            "hint": "PyMuPDF (fitz) is not installed. Read the PDF directly with multimodal vision to locate and transcribe the requested tables.",
        }

    doc = fitz.open(str(path))
    target_dir = out_dir or Path(tempfile.mkdtemp(prefix="tab2word_pdf_"))
    target_dir.mkdir(parents=True, exist_ok=True)

    pattern = re.compile(r"(?:TABLE|Table|表)\s*([IVXLC]+|\d+(?:\.\d+)?)\b")
    matched = []
    for page_idx, page in enumerate(doc):
        text = page.get_text("text")
        for m in pattern.finditer(text):
            raw_num = m.group(1)
            num_int = int(raw_num.split(".")[-1]) if raw_num[0].isdigit() else roman_to_int(raw_num)
            if targets and (num_int not in targets):
                continue
            img_path = target_dir / f"page_{page_idx + 1}_tab_{raw_num}.png"
            if not img_path.exists():
                pix = page.get_pixmap(dpi=220)
                pix.save(str(img_path))
            matched.append(
                {
                    "table_label": m.group(0),
                    "table_number": num_int,
                    "page": page_idx + 1,
                    "image_path": str(img_path),
                }
            )
            break

    return {
        "source": str(path),
        "mode": "pymupdf",
        "matched": matched,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract specified tables from .tex, .md, or .pdf papers.")
    parser.add_argument("paper", help="Path to .tex, .md, or .pdf file")
    parser.add_argument("--tab", default="", help="Table numbers to extract, e.g. '1, 3-4' (empty = all)")
    parser.add_argument("--out-dir", help="Optional output directory for rendered PDF page crops")
    args = parser.parse_args(argv)

    path = Path(args.paper)
    if not path.is_file():
        print(f"[ERROR] File not found: {path}", file=sys.stderr)
        return 1

    targets = parse_number_spec(args.tab) if args.tab.strip() else []
    ext = path.suffix.lower()
    if ext == ".tex":
        res = extract_from_tex(path, targets)
    elif ext == ".md":
        res = extract_from_md(path, targets)
    elif ext == ".pdf":
        res = extract_from_pdf(path, targets, Path(args.out_dir) if args.out_dir else None)
    else:
        print(f"[ERROR] Unsupported file extension: {ext}", file=sys.stderr)
        return 1

    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
