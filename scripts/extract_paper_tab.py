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
from collections.abc import Sequence
from pathlib import Path
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass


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


def parse_number_spec(spec: str) -> list[int]:
    """Parse table number specifications like '1, 3-4', 'Table 2', '表 1-3', '1–3', '1, 3 - 4'."""
    raw = spec.strip()
    if not raw:
        return []

    s = re.sub(r"[\u2013\u2014\u2212~～]", "-", raw)
    s = re.sub(r"(?i)\b(?:tables?|tabs?)\s*\.?\s*", "", s)
    s = re.sub(r"表\s*", "", s)
    s = re.sub(r"\s*-\s*", "-", s)

    nums: list[int] = []
    for part in re.split(r"[,，、;；\s]+", s.strip()):
        if not part:
            continue
        if "-" in part:
            pieces = part.split("-")
            if len(pieces) != 2 or not pieces[0].isdigit() or not pieces[1].isdigit():
                raise ValueError(f"Invalid table number range: '{part}'")
            a, b = int(pieces[0]), int(pieces[1])
            if a <= 0 or b <= 0 or a > b:
                raise ValueError(f"Invalid table number range: '{part}'")
            nums.extend(range(a, b + 1))
        elif part.isdigit():
            val = int(part)
            if val <= 0:
                raise ValueError(f"Table number must be positive: '{part}'")
            nums.append(val)
        elif re.fullmatch(r"[IVXLC]+", part, re.IGNORECASE):
            val = roman_to_int(part)
            if val is None:
                raise ValueError(f"Invalid table number specification: '{part}'")
            nums.append(val)
        else:
            raise ValueError(f"Invalid table number specification: '{part}'")

    if not nums:
        raise ValueError(f"No valid table numbers found in: '{spec}'")
    return sorted(set(nums))


def parse_tab_targets(spec: str) -> list[int | str]:
    """Parse CLI --tab specs, preserving chapter-numbered labels like '1.2' / '2.1' when present."""
    raw = spec.strip()
    if not raw:
        return []
    if "." not in raw:
        return list(parse_number_spec(raw))

    s = re.sub(r"[\u2013\u2014\u2212~～]", "-", raw)
    s = re.sub(r"(?i)\b(?:tables?|tabs?)\s*\.?\s*", "", s)
    s = re.sub(r"表\s*", "", s)
    s = re.sub(r"\s*-\s*", "-", s)

    targets: list[int | str] = []
    for part in re.split(r"[,，、;；\s]+", s.strip()):
        if not part:
            continue
        if re.fullmatch(r"\d+(?:\.\d+)+", part):
            if part not in targets:
                targets.append(part)
        else:
            for n in parse_number_spec(part):
                if n not in targets:
                    targets.append(n)
    if not targets:
        raise ValueError(f"No valid table targets found in: '{spec}'")
    return targets


# ---------------------------------------------------------------------------
# LaTeX (.tex) extraction
# ---------------------------------------------------------------------------


def _strip_tex_comment(line: str) -> str:
    """Strip unescaped LaTeX % comments while preserving escaped \\% and \\\\%."""
    i = 0
    n = len(line)
    while i < n:
        if line[i] == "\\":
            i += 2
            continue
        if line[i] == "%":
            return line[:i]
        i += 1
    return line


def _read_balanced_group(
    src: str, pos: int, open_ch: str = "{", close_ch: str = "}"
) -> tuple[str, int] | None:
    n = len(src)
    while pos < n and src[pos].isspace():
        pos += 1
    if pos >= n or src[pos] != open_ch:
        return None
    depth = 0
    start = pos + 1
    i = pos
    while i < n:
        ch = src[i]
        if ch == "\\" and i + 1 < n:
            i += 2
            continue
        if ch == open_ch:
            depth += 1
        elif ch == close_ch:
            depth -= 1
            if depth == 0:
                return src[start:i], i + 1
        i += 1
    return None


def _extract_tex_caption(blk: str) -> str:
    m = re.search(r"\\caption\b", blk)
    if not m:
        return ""
    pos = m.end()
    opt = _read_balanced_group(blk, pos, "[", "]")
    if opt is not None:
        pos = opt[1]
    grp = _read_balanced_group(blk, pos, "{", "}")
    return grp[0].strip() if grp is not None else ""


_TEX_INCLUDE_RE = re.compile(r"\\(?:input|include)\s*\{([^{}]+)\}")
_TEX_TABLE_ENV_RE = re.compile(
    r"\\begin\{(table\*?|sidewaystable\*?|longtable)\}[\s\S]*?\\end\{\1\}"
)


def _resolve_tex_include_path(raw_target: str, current_dir: Path, root_dir: Path) -> Path | None:
    cleaned = raw_target.strip()
    if not cleaned:
        return None
    for base in (root_dir, current_dir):
        cand = base / cleaned
        if cand.is_file():
            return cand
        if not cand.suffix:
            tex_cand = Path(f"{cand}.tex")
            if tex_cand.is_file():
                return tex_cand
    return None


def _load_tex_with_includes(
    path: Path,
    *,
    root_dir: Path | None = None,
    active_stack: frozenset[Path] = frozenset(),
    budget: list[int] | None = None,
) -> str:
    resolved = path.resolve()
    if resolved in active_stack:
        return ""
    if budget is None:
        budget = [100]
    if budget[0] <= 0:
        return ""
    budget[0] -= 1

    base_root = root_dir or resolved.parent
    raw = resolved.read_text(encoding="utf-8", errors="replace")
    uncommented = "\n".join(_strip_tex_comment(ln) for ln in raw.splitlines())
    next_stack = active_stack | {resolved}

    def _replace_include(m: re.Match[str]) -> str:
        inc_path = _resolve_tex_include_path(m.group(1), resolved.parent, base_root)
        if inc_path is None:
            return m.group(0)
        return _load_tex_with_includes(
            inc_path, root_dir=base_root, active_stack=next_stack, budget=budget
        )

    return _TEX_INCLUDE_RE.sub(_replace_include, uncommented)


def extract_from_tex(path: Path, targets: Sequence[int | str]) -> dict[str, Any]:
    src = _load_tex_with_includes(path)
    blocks = [m.group(0) for m in _TEX_TABLE_ENV_RE.finditer(src)]
    target_ints = {t for t in targets if isinstance(t, int)}
    results = []
    for idx, blk in enumerate(blocks, 1):
        if targets and (idx not in target_ints and str(idx) not in targets):
            continue
        results.append(
            {
                "table_number": idx,
                "caption": _extract_tex_caption(blk),
                "latex": blk.strip(),
            }
        )
    return {
        "source": str(path),
        "mode": "tex-structured",
        "total_tables_found": len(blocks),
        "matched": results,
    }


# ---------------------------------------------------------------------------
# Markdown (.md) extraction
# ---------------------------------------------------------------------------


def _has_unescaped_pipe(s: str) -> bool:
    i = 0
    n = len(s)
    while i < n:
        if s[i] == "\\" and i + 1 < n and s[i + 1] == "|":
            i += 2
            continue
        if s[i] == "|":
            return True
        i += 1
    return False


def _is_trailing_unescaped_pipe(s: str) -> bool:
    if not s.endswith("|"):
        return False
    bs = 0
    i = len(s) - 2
    while i >= 0 and s[i] == "\\":
        bs += 1
        i -= 1
    return (bs % 2) == 0


def _split_md_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if _is_trailing_unescaped_pipe(s):
        s = s[:-1]
    cells: list[str] = []
    buf: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        if s[i] == "\\" and i + 1 < n and s[i + 1] == "|":
            buf.append("|")
            i += 2
            continue
        if s[i] == "|":
            cells.append("".join(buf).strip())
            buf = []
        else:
            buf.append(s[i])
        i += 1
    cells.append("".join(buf).strip())
    return cells


def _is_md_separator_line(line: str) -> bool:
    s = line.strip()
    if not s or not _has_unescaped_pipe(s):
        return False
    cells = _split_md_row(s)
    if not cells:
        return False
    return all(bool(re.match(r"^:?-{1,}:?$", c.replace(" ", ""))) for c in cells)


_FENCE_OPEN_RE = re.compile(r"^\s*(`{3,}|~{3,})")
_MD_PROSE_PREFIX_RE = re.compile(
    r"^(?:note|notes|source|注|说明|表\s*\d|table\s*\d)\s*[:：.]",
    re.IGNORECASE,
)


def extract_from_md(path: Path, targets: Sequence[int | str]) -> dict[str, Any]:
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    # Mark lines inside fenced code blocks (``` / ~~~)
    in_fence = [False] * len(lines)
    fence_char = ""
    fence_len = 0
    for idx, ln in enumerate(lines):
        if not fence_char:
            m = _FENCE_OPEN_RE.match(ln)
            if m:
                fence_char = m.group(1)[0]
                fence_len = len(m.group(1))
                in_fence[idx] = True
        else:
            in_fence[idx] = True
            if re.match(rf"^\s*{re.escape(fence_char)}{{{fence_len},}}\s*$", ln):
                fence_char = ""
                fence_len = 0

    tables: list[str] = []
    i = 0
    n = len(lines)
    last_table_end = 0
    while i < n:
        if in_fence[i] or not _is_md_separator_line(lines[i]):
            i += 1
            continue
        if i == 0 or in_fence[i - 1] or i - 1 < last_table_end:
            i += 1
            continue

        sep_line = lines[i].strip()
        sep_cols = len(_split_md_row(sep_line))
        sep_starts_pipe = sep_line.startswith("|")
        sep_ends_pipe = _is_trailing_unescaped_pipe(sep_line)

        def is_row(line: str, *, strict_cols: bool = False) -> bool:
            s = line.strip()
            if not s or not _has_unescaped_pipe(s):
                return False
            if s.startswith("#") or _MD_PROSE_PREFIX_RE.match(s):
                return False
            if sep_starts_pipe and not s.startswith("|"):
                return False
            if sep_ends_pipe and not s.endswith("|"):
                return False
            if strict_cols or not sep_starts_pipe:
                return len(_split_md_row(s)) == sep_cols
            return True

        prev = lines[i - 1].strip()
        if not (
            is_row(prev)
            or (
                prev
                and _has_unescaped_pipe(prev)
                and not prev.startswith("#")
                and not _MD_PROSE_PREFIX_RE.match(prev)
                and len(_split_md_row(prev)) == sep_cols
            )
        ):
            i += 1
            continue

        hdr_start = i - 1
        while hdr_start - 1 >= last_table_end and not in_fence[hdr_start - 1] and is_row(lines[hdr_start - 1], strict_cols=True):
            hdr_start -= 1

        j = i + 1
        while j < n and not in_fence[j] and is_row(lines[j]):
            j += 1

        tables.append("\n".join(lines[hdr_start:j]))
        last_table_end = j
        i = j

    target_ints = {t for t in targets if isinstance(t, int)}
    results = []
    for idx, tbl in enumerate(tables, 1):
        if targets and (idx not in target_ints and str(idx) not in targets):
            continue
        results.append({"table_number": idx, "markdown": tbl})
    return {
        "source": str(path),
        "mode": "md-structured",
        "total_tables_found": len(tables),
        "matched": results,
    }


# ---------------------------------------------------------------------------
# PDF (.pdf) extraction
# ---------------------------------------------------------------------------

PDF_TABLE_RE = re.compile(
    r"(?<![A-Za-z])(?:TABLE|Table)(?:\s+(?P<roman>[IVXLC]+)(?![A-Za-z0-9])|\s*(?P<en_num>\d+(?:[.\-]\d+)*)(?![0-9]))"
    r"|表\s*(?P<zh_num>\d+(?:[.\-]\d+)*(?![0-9]))"
)

_EN_PROSE_AFTER_TABLE_RE = re.compile(
    r"^\s+(?:shows?|presents?|lists?|summarizes?|reports?|gives?|illustrates?|demonstrates?|is|are|was|were|can|also)\b",
    re.IGNORECASE,
)


def _normalize_pdf_table_num(raw_num: str, is_roman: bool) -> tuple[str, int | str] | None:
    if is_roman:
        num = roman_to_int(raw_num)
        if num is None:
            return None
        return str(num), num
    if "." in raw_num or "-" in raw_num:
        return raw_num, raw_num
    num = int(raw_num)
    return str(num), num


def scan_pdf_pages_for_tables(
    page_texts: Sequence[str], targets: Sequence[int | str] = ()
) -> list[dict[str, Any]]:
    """Locate tables across PDF page texts, prioritizing line-start captions and preserving chapter IDs."""
    # Deduplicate per (canonical_id, page) keeping the highest priority match on that page.
    best_per_id_page: dict[tuple[str, int], dict[str, Any]] = {}
    order_keys: list[tuple[str, int]] = []

    target_ints = {t for t in targets if isinstance(t, int)}
    target_strs = {t.strip() for t in targets if isinstance(t, str)}

    for page_idx, text in enumerate(page_texts):
        page_no = page_idx + 1
        for line in text.splitlines():
            stripped = line.lstrip()
            if not stripped:
                continue
            for m in PDF_TABLE_RE.finditer(stripped):
                is_roman = m.group("roman") is not None
                raw_num = m.group("roman") or m.group("en_num") or m.group("zh_num")
                if not raw_num:
                    continue
                norm = _normalize_pdf_table_num(raw_num, is_roman)
                if norm is None:
                    continue
                canonical_id, table_number = norm

                if targets:
                    if isinstance(table_number, int):
                        if table_number not in target_ints and canonical_id not in target_strs:
                            continue
                    else:
                        if canonical_id not in target_strs:
                            continue

                if m.start() == 0:
                    trailing = stripped[m.end() :]
                    priority = 1 if _EN_PROSE_AFTER_TABLE_RE.match(trailing) else 2
                else:
                    priority = 0

                key = (canonical_id, page_no)
                entry = {
                    "canonical_id": canonical_id,
                    "raw_num": raw_num,
                    "table_label": m.group(0),
                    "table_number": table_number,
                    "page": page_no,
                    "priority": priority,
                }
                if key not in best_per_id_page:
                    best_per_id_page[key] = entry
                    order_keys.append(key)
                elif priority > best_per_id_page[key]["priority"]:
                    best_per_id_page[key] = entry

    # Across the document, for each canonical_id, drop lower-priority mid-sentence mentions
    # whenever a higher-priority caption line exists for that same table ID.
    max_prio_by_id: dict[str, int] = {}
    for key in order_keys:
        entry = best_per_id_page[key]
        cid = entry["canonical_id"]
        if cid not in max_prio_by_id or entry["priority"] > max_prio_by_id[cid]:
            max_prio_by_id[cid] = entry["priority"]

    selected: list[dict[str, Any]] = []
    for key in order_keys:
        entry = best_per_id_page[key]
        if entry["priority"] == max_prio_by_id[entry["canonical_id"]]:
            selected.append(entry)
    return selected


def extract_from_pdf(
    path: Path, targets: Sequence[int | str], out_dir: Path | None = None
) -> dict[str, Any]:
    try:
        import fitz  # type: ignore
    except Exception:
        return {
            "source": str(path),
            "mode": "agent-direct-read",
            "requested": list(targets),
            "hint": "PyMuPDF (fitz) is not installed. Read the PDF directly with multimodal vision to locate and transcribe the requested tables.",
        }

    with fitz.open(str(path)) as doc:
        page_texts = [page.get_text("text") for page in doc]
        candidates = scan_pdf_pages_for_tables(page_texts, targets)
        if not candidates:
            return {
                "source": str(path),
                "mode": "pymupdf",
                "matched": [],
            }

        target_dir = out_dir or Path(tempfile.mkdtemp(prefix="tab2word_pdf_"))
        target_dir.mkdir(parents=True, exist_ok=True)
        matched = []
        for item in candidates:
            page_no = item["page"]
            safe_num = re.sub(r"[^A-Za-z0-9._-]", "_", str(item["raw_num"]))
            img_path = target_dir / f"page_{page_no}_tab_{safe_num}.png"
            if not img_path.exists():
                pix = doc[page_no - 1].get_pixmap(dpi=220)
                pix.save(str(img_path))
            matched.append(
                {
                    "table_label": item["table_label"],
                    "table_number": item["table_number"],
                    "page": page_no,
                    "image_path": str(img_path),
                }
            )

    return {
        "source": str(path),
        "mode": "pymupdf",
        "matched": matched,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Extract specified tables from .tex, .md, or .pdf papers.")
    parser.add_argument("paper", help="Path to .tex, .md, or .pdf file")
    parser.add_argument("--tab", default="", help="Table numbers to extract, e.g. '1, 3-4' or 'Table 2' (empty = all)")
    parser.add_argument("--out-dir", help="Optional output directory for rendered PDF page crops")
    args = parser.parse_args(argv)

    path = Path(args.paper)
    if not path.is_file():
        print(f"[ERROR] File not found: {path}", file=sys.stderr)
        return 1

    try:
        targets = parse_tab_targets(args.tab) if args.tab.strip() else []
    except ValueError as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1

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
