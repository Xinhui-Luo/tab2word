#!/usr/bin/env python3
"""
tab2word.py — Zero-dependency academic three-line table converter for Word (.docx),
HTML clipboard, and LaTeX booktabs.

Features:
- Inputs: structured JSON, Markdown pipe table, CSV/TSV, LaTeX tabular/booktabs.
- Outputs: native OOXML .docx (pure stdlib zipfile + ElementTree, zero pip deps),
  HTML (with optional --clipboard for direct paste into Word/WPS), LaTeX booktabs.
- Academic three-line defaults: top/bottom 1.5pt, header mid-rule 0.5pt, no vertical
  borders, Times New Roman + SimSun (宋体), 10.5pt (五号), repeating header rows
  (w:tblHeader), cantSplit rows, rich inline formatting (**bold**, __underline__,
  ^sup^, ~sub~), merged cells (colspan/rowspan), and optional auto-highlight
  (best=bold, second-best=underline).
- Native --journal <id> integration with sibling/env journal-presets repository.
- Safe --append <existing.docx> with automatic .bak backup and minimal XML injection.
- Built-in OOXML verification gate ([PASS] / [FAIL] + leaked LaTeX detection).
"""

from __future__ import annotations

import argparse
import csv
import html
import importlib.util
import io
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8")
        except Exception:
            pass

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parent

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
ET.register_namespace("w", W_NS)

CN_FONT_SIZES: dict[str, float] = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
}

# Built-in fallback journal presets when journal-presets repo is not present locally.
BUILTIN_JOURNAL_PRESETS: dict[str, dict[str, Any]] = {
    "cn-thesis-default": {
        "id": "cn-thesis-default",
        "short_name": "中文硕博学位论文",
        "aliases": ["thesis", "cn-thesis", "硕士论文", "博士论文", "学位论文", "毕业论文"],
        "layout": {
            "paper_size": "A4",
            "single_column_width_mm": 150.0,
            "double_column_width_mm": 150.0,
        },
        "table": {
            "style": "three-line",
            "top_bottom_rule_pt": 1.5,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 10.5,
            "caption_position": "top",
            "header_bold": True,
        },
    },
    "ieee-tro": {
        "id": "ieee-tro",
        "short_name": "IEEE T-RO",
        "aliases": ["T-RO", "TRO", "IEEE TRO"],
        "layout": {
            "paper_size": "Letter",
            "single_column_width_mm": 88.9,
            "double_column_width_mm": 181.8,
        },
        "table": {
            "style": "ieee-three-line",
            "top_bottom_rule_pt": 1.0,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 8.0,
            "caption_position": "top",
            "header_bold": True,
        },
    },
    "ieee-tac": {
        "id": "ieee-tac",
        "short_name": "IEEE TAC",
        "aliases": ["TAC", "IEEE-TAC"],
        "layout": {
            "paper_size": "Letter",
            "single_column_width_mm": 88.9,
            "double_column_width_mm": 181.8,
        },
        "table": {
            "style": "ieee-three-line",
            "top_bottom_rule_pt": 1.0,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 8.0,
            "caption_position": "top",
            "header_bold": True,
        },
    },
    "aiaa-jgcd": {
        "id": "aiaa-jgcd",
        "short_name": "AIAA JGCD",
        "aliases": ["JGCD", "AIAA-JGCD"],
        "layout": {
            "paper_size": "Letter",
            "single_column_width_mm": 84.0,
            "double_column_width_mm": 175.0,
        },
        "table": {
            "style": "three-line",
            "top_bottom_rule_pt": 1.0,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 9.0,
            "caption_position": "top",
            "header_bold": True,
        },
    },
    "hkxb-cn": {
        "id": "hkxb-cn",
        "short_name": "航空学报",
        "aliases": ["HKXB", "航空学报", "AAAS"],
        "layout": {
            "paper_size": "A4",
            "single_column_width_mm": 80.0,
            "double_column_width_mm": 170.0,
        },
        "table": {
            "style": "three-line",
            "top_bottom_rule_pt": 1.5,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 9.0,
            "caption_position": "top",
            "header_bold": True,
        },
    },
    "aas-cn": {
        "id": "aas-cn",
        "short_name": "自动化学报",
        "aliases": ["AAS", "自动化学报"],
        "layout": {
            "paper_size": "A4",
            "single_column_width_mm": 80.0,
            "double_column_width_mm": 170.0,
        },
        "table": {
            "style": "three-line",
            "top_bottom_rule_pt": 1.5,
            "mid_rule_pt": 0.5,
            "font_en": "Times New Roman",
            "font_zh": "宋体",
            "font_size_pt": 9.0,
            "caption_position": "top",
            "header_bold": True,
        },
    },
}


@dataclass
class TableStyleConfig:
    font_en: str = "Times New Roman"
    font_zh: str = "宋体"
    font_size_pt: float = 10.5  # 五号
    caption_size_pt: float = 10.5
    note_size_pt: float = 9.0  # 小五
    top_bottom_rule_pt: float = 1.5
    mid_rule_pt: float = 0.5
    header_bold: bool = True
    caption_position: str = "top"
    width_mm: float = 150.0
    paper_size: str = "A4"
    journal_id: str = ""


@dataclass
class CellSpec:
    text: str = ""
    colspan: int = 1
    rowspan: int = 1
    align: str = ""  # left | center | right | ""
    bold: bool = False
    underline: bool = False
    bottom_rule: bool = False


@dataclass
class TableModel:
    headers: list[list[CellSpec]]
    rows: list[list[CellSpec]]
    alignments: list[str] = field(default_factory=list)
    caption: str = ""
    caption_en: str = ""
    notes: list[str] = field(default_factory=list)
    num_cols: int = 0


def parse_font_size(raw: str | float | int) -> float:
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip()
    if s in CN_FONT_SIZES:
        return CN_FONT_SIZES[s]
    m = re.match(r"^([0-9]+(?:\.[0-9]+)?)\s*(?:pt)?$", s, re.IGNORECASE)
    if m:
        return float(m.group(1))
    raise ValueError(f"Unsupported font size: {raw}")


def find_journal_presets_repo() -> Path | None:
    env_dir = os.environ.get("JOURNAL_PRESETS_DIR")
    home = Path.home()
    candidates: list[Path] = []
    if env_dir:
        candidates.append(Path(env_dir).expanduser())
    candidates.extend(
        [
            Path(__file__).parent.parent.parent / "journal-presets",
            REPO_ROOT.parent / "journal-presets",
            REPO_ROOT / "journal-presets",
            home / ".agents" / "skills" / "journal-presets",
            home / ".mirasim" / "skills" / "journal-presets",
            home / ".claude" / "skills" / "journal-presets",
            home / ".gemini" / "config" / "skills" / "journal-presets",
            home / ".codex" / "skills" / "journal-presets",
            home / "journal-presets",
        ]
    )
    for c in candidates:
        if (c / "scripts" / "resolve_preset.py").is_file():
            return c
    return None


def load_journal_preset(query: str) -> dict[str, Any]:
    jp_repo = find_journal_presets_repo()
    if jp_repo is not None:
        resolver_path = jp_repo / "scripts" / "resolve_preset.py"
        spec = importlib.util.spec_from_file_location("_tab2word_journal_resolve_preset", resolver_path)
        if spec is None or spec.loader is None:
            raise RuntimeError(f"Unable to load journal-presets resolver from {resolver_path}")
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        return mod.find_preset(query)

    q = query.strip().lower()
    if q in BUILTIN_JOURNAL_PRESETS:
        return BUILTIN_JOURNAL_PRESETS[q]
    for p in BUILTIN_JOURNAL_PRESETS.values():
        searchable = [p.get("short_name", ""), *p.get("aliases", [])]
        if any(str(s).strip().lower() == q for s in searchable if s):
            return p
    raise KeyError(
        f"Journal preset '{query}' not found in built-in presets, and local journal-presets repo was not detected."
    )


def _sync_derived_font_sizes(cfg: TableStyleConfig) -> None:
    """Keep footnote and caption sizes proportional when a smaller table font is selected."""
    cfg.note_size_pt = min(cfg.note_size_pt, cfg.font_size_pt)
    cfg.caption_size_pt = min(cfg.caption_size_pt, max(cfg.font_size_pt, 9.0))


def apply_journal_preset(cfg: TableStyleConfig, preset: dict[str, Any], span: str = "double") -> TableStyleConfig:
    tab = preset.get("table", {})
    lay = preset.get("layout", {})
    cfg.journal_id = preset.get("id", "")
    if tab.get("font_en"):
        cfg.font_en = tab["font_en"]
    if tab.get("font_zh"):
        cfg.font_zh = tab["font_zh"]
    if tab.get("font_size_pt"):
        cfg.font_size_pt = float(tab["font_size_pt"])
    if tab.get("top_bottom_rule_pt"):
        cfg.top_bottom_rule_pt = float(tab["top_bottom_rule_pt"])
    if tab.get("mid_rule_pt"):
        cfg.mid_rule_pt = float(tab["mid_rule_pt"])
    if "header_bold" in tab:
        cfg.header_bold = bool(tab["header_bold"])
    if tab.get("caption_position"):
        cfg.caption_position = tab["caption_position"]
    if lay.get("paper_size"):
        cfg.paper_size = str(lay["paper_size"])
    if span == "single" and lay.get("single_column_width_mm"):
        cfg.width_mm = float(lay["single_column_width_mm"])
    elif lay.get("double_column_width_mm"):
        cfg.width_mm = float(lay["double_column_width_mm"])
    _sync_derived_font_sizes(cfg)
    return cfg


# ---------------------------------------------------------------------------
# Text normalization & LaTeX inline cleanup
# ---------------------------------------------------------------------------

LATEX_SYMBOL_MAP = [
    (r"\\degree\b|\^\{\s*\\circ\s*\}|\^\s*\\circ\b", "°"),
    (r"\\pm\b", "±"),
    (r"\\mp\b", "∓"),
    (r"\\times\b", "×"),
    (r"\\cdot\b", "·"),
    (r"\\ast\b", "*"),
    (r"\\dagger\b", "†"),
    (r"\\ddagger\b", "‡"),
    (r"\\uparrow\b", "↑"),
    (r"\\downarrow\b", "↓"),
    (r"\\leq\b|\\le\b", "≤"),
    (r"\\geq\b|\\ge\b", "≥"),
    (r"\\neq\b|\\ne\b", "≠"),
    (r"\\approx\b", "≈"),
    (r"\\infty\b", "∞"),
    (r"\\alpha\b", "α"),
    (r"\\beta\b", "β"),
    (r"\\gamma\b", "γ"),
    (r"\\delta\b", "δ"),
    (r"\\Delta\b", "Δ"),
    (r"\\epsilon\b|\\varepsilon\b", "ε"),
    (r"\\theta\b", "θ"),
    (r"\\lambda\b", "λ"),
    (r"\\mu\b", "μ"),
    (r"\\pi\b", "π"),
    (r"\\rho\b", "ρ"),
    (r"\\sigma\b", "σ"),
    (r"\\tau\b", "τ"),
    (r"\\phi\b|\\varphi\b", "φ"),
    (r"\\omega\b", "ω"),
    (r"\\Omega\b", "Ω"),
]

LATEX_ESCAPED_PUNCT_MAP = [
    (r"\\%", "%"),
    (r"\\_", "_"),
    (r"\\&", "&"),
]


def _unwrap_math_segment(m: re.Match[str]) -> str:
    inner = m.group(1)
    # Handle degree and single-token footnote superscripts inside math mode (e.g. $90^\circ$, $0.45^*$)
    inner = re.sub(r"\^\{\s*\\circ\s*\}|\^\s*\\circ\b", "°", inner)
    inner = re.sub(r"\^\\ast\b", "^*^", inner)
    inner = re.sub(r"\^\\dagger\b", "^†^", inner)
    inner = re.sub(r"\^\\ddagger\b", "^‡^", inner)
    inner = re.sub(r"(?<!\^)\^([*†‡])(?!\^)", r"^\1^", inner)
    return inner


def clean_latex_inline(text: str) -> str:
    """Convert common LaTeX cell formatting/symbols into clean markdown-like rich text."""
    s = text.strip()
    # Unwrap $...$ while preserving math-mode superscripts & degrees
    s = re.sub(r"\$([^$]+)\$", _unwrap_math_segment, s)
    # Apply symbol replacements BEFORE ^{...} -> ^...^ so ^{\circ} becomes ° cleanly
    for pat, repl in LATEX_SYMBOL_MAP:
        s = re.sub(pat, repl, s)
    # Superscripts & subscripts: ^{...} -> ^...^, _{...} -> ~...~ (ignoring escaped \_)
    s = re.sub(r"\^\{([^{}]+)\}", r"^\1^", s)
    s = re.sub(r"(?<!\\)_\{([^{}]+)\}", r"~\1~", s)
    # Unwrap nested LaTeX inline formatting macros iteratively
    for _ in range(6):
        prev = s
        s = re.sub(r"\\(?:textbf|mathbf|bm)\{([^{}]+)\}", r"**\1**", s)
        s = re.sub(r"\\underline\{([^{}]+)\}", r"__\1__", s)
        s = re.sub(r"\\(?:textit|emph)\{([^{}]+)\}", r"*\1*", s)
        s = re.sub(r"\\(?:mathrm|text|operatorname)\{([^{}]+)\}", r"\1", s)
        if s == prev:
            break
    # Escaped LaTeX punctuation
    for pat, repl in LATEX_ESCAPED_PUNCT_MAP:
        s = re.sub(pat, repl, s)
    # Clean spacing macros & extra spaces
    s = re.sub(r"\\[,;!]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# ---------------------------------------------------------------------------
# Input parsers: JSON, Markdown, CSV/TSV, LaTeX tabular
# ---------------------------------------------------------------------------


def _normalize_cell(raw: Any) -> CellSpec:
    if isinstance(raw, CellSpec):
        return raw
    if raw is None:
        return CellSpec(text="")
    if isinstance(raw, dict):
        text_val = raw.get("text", "")
        colspan_val = raw.get("colspan", 1)
        rowspan_val = raw.get("rowspan", 1)
        align_val = raw.get("align", "")
        return CellSpec(
            text="" if text_val is None else str(text_val),
            colspan=1 if colspan_val is None else max(1, int(colspan_val)),
            rowspan=1 if rowspan_val is None else max(1, int(rowspan_val)),
            align="" if align_val is None else str(align_val).lower(),
            bold=bool(raw.get("bold", False)),
            underline=bool(raw.get("underline", False)),
            bottom_rule=bool(raw.get("bottom_rule", False)),
        )
    return CellSpec(text=str(raw))


def _section_num_cols(section: list[list[CellSpec]]) -> int:
    max_w = 0
    active: dict[int, int] = {}
    for row in section:
        vcol = 0
        next_active = {c: rem - 1 for c, rem in active.items() if rem > 1}
        for cell in row:
            while vcol in active:
                vcol += 1
            if cell.rowspan > 1:
                for c in range(vcol, vcol + cell.colspan):
                    next_active[c] = cell.rowspan - 1
            vcol += cell.colspan
        row_w = max(vcol, (max(active) + 1) if active else 0)
        if row_w > max_w:
            max_w = row_w
        active = next_active
    return max_w


def _compute_num_cols(headers: list[list[CellSpec]], rows: list[list[CellSpec]]) -> int:
    return max(_section_num_cols(headers), _section_num_cols(rows))


def _pad_and_finalize(model: TableModel) -> TableModel:
    num_cols = _compute_num_cols(model.headers, model.rows)
    if num_cols <= 0 or (not model.headers and not model.rows):
        raise ValueError("Table input is empty (no headers or rows).")
    model.num_cols = num_cols

    # Default alignments: first column left, remaining columns center
    if len(model.alignments) < num_cols:
        default_aligns = ["left"] + ["center"] * max(0, num_cols - 1)
        model.alignments = model.alignments + default_aligns[len(model.alignments) :]
    model.alignments = model.alignments[:num_cols]

    # Mark bottom_rule on any header cell reaching the bottom of the header (including rowspan cells)
    # and on multi-column spanning super-header cells (cmidrule)
    if model.headers:
        header_count = len(model.headers)
        for r_idx, hrow in enumerate(model.headers):
            for cell in hrow:
                eff_rowspan = min(cell.rowspan, header_count - r_idx)
                if r_idx + eff_rowspan == header_count or cell.colspan > 1:
                    cell.bottom_rule = True

    return model


def parse_json_table(text: str) -> TableModel:
    data = json.loads(text)
    if not isinstance(data, dict):
        raise ValueError("JSON table input must be a top-level object (dict).")
    raw_headers = data.get("headers")
    if raw_headers is None:
        raw_headers = []
    if not isinstance(raw_headers, list):
        raise ValueError("JSON 'headers' must be a list.")
    if raw_headers and not isinstance(raw_headers[0], list):
        raw_headers = [raw_headers]
    headers = [[_normalize_cell(c) for c in row] for row in raw_headers]

    raw_rows = data.get("rows")
    if raw_rows is None:
        raw_rows = []
    if not isinstance(raw_rows, list):
        raise ValueError("JSON 'rows' must be a list.")
    rows = [[_normalize_cell(c) for c in row] for row in raw_rows]

    raw_aligns = data.get("alignments") or []
    alignments = ["" if a is None else str(a).lower() for a in raw_aligns]

    raw_notes = data.get("notes")
    if raw_notes is None:
        notes: list[str] = []
    elif isinstance(raw_notes, str):
        notes = [raw_notes] if raw_notes.strip() else []
    elif isinstance(raw_notes, list):
        notes = [str(n) for n in raw_notes if n is not None and str(n).strip()]
    else:
        raise ValueError("JSON 'notes' must be a string or list of strings.")

    cap = data.get("caption")
    cap_en = data.get("caption_en")
    return _pad_and_finalize(
        TableModel(
            headers=headers,
            rows=rows,
            alignments=alignments,
            caption="" if cap is None else str(cap),
            caption_en="" if cap_en is None else str(cap_en),
            notes=notes,
        )
    )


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


_MD_PROSE_PREFIX_RE = re.compile(
    r"^(?:note|notes|source|注|说明|表\s*\d|table\s*\d)\s*[:：.]",
    re.IGNORECASE,
)


def parse_markdown_table(text: str) -> TableModel:
    raw_lines = text.splitlines()

    sep_line_idx = -1
    for idx in range(1, len(raw_lines)):
        if _is_md_separator_line(raw_lines[idx]) and _has_unescaped_pipe(raw_lines[idx - 1]):
            sep_line_idx = idx
            break
    if sep_line_idx == -1:
        for idx, ln in enumerate(raw_lines):
            if _is_md_separator_line(ln):
                sep_line_idx = idx
                break

    if sep_line_idx == -1:
        raise ValueError("Markdown table separator row (---) not found.")

    sep_line = raw_lines[sep_line_idx].strip()
    sep_cells = _split_md_row(sep_line)
    sep_cols = len(sep_cells)
    sep_starts_pipe = sep_line.startswith("|")
    sep_ends_pipe = _is_trailing_unescaped_pipe(sep_line)

    alignments: list[str] = []
    for c in sep_cells:
        c_clean = c.replace(" ", "")
        if c_clean.startswith(":") and c_clean.endswith(":"):
            alignments.append("center")
        elif c_clean.endswith(":"):
            alignments.append("right")
        elif c_clean.startswith(":"):
            alignments.append("left")
        else:
            alignments.append("")

    def is_table_row(line: str, *, strict_cols: bool = False) -> bool:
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

    # Expand upwards to collect header row(s)
    header_start = sep_line_idx
    if sep_line_idx > 0:
        prev = raw_lines[sep_line_idx - 1].strip()
        if is_table_row(prev) or (
            prev
            and _has_unescaped_pipe(prev)
            and not prev.startswith("#")
            and not _MD_PROSE_PREFIX_RE.match(prev)
            and len(_split_md_row(prev)) == sep_cols
        ):
            header_start = sep_line_idx - 1
            j = header_start - 1
            while j >= 0 and is_table_row(raw_lines[j], strict_cols=True):
                header_start = j
                j -= 1

    if header_start == sep_line_idx:
        raise ValueError("Markdown table must contain at least a header row and separator row.")

    # Expand downwards to collect contiguous data rows
    data_end = sep_line_idx + 1
    while data_end < len(raw_lines) and is_table_row(raw_lines[data_end]):
        data_end += 1

    caption = ""
    for ln in raw_lines[:header_start]:
        s = ln.strip()
        if s:
            caption = s.lstrip("#").strip()
            break
    notes = [ln.strip() for ln in raw_lines[data_end:] if ln.strip()]

    header_lines = raw_lines[header_start:sep_line_idx]
    row_lines = raw_lines[sep_line_idx + 1 : data_end]

    headers = [[CellSpec(text=clean_latex_inline(c)) for c in _split_md_row(ln)] for ln in header_lines]
    rows = [[CellSpec(text=clean_latex_inline(c)) for c in _split_md_row(ln)] for ln in row_lines]

    # Fill empty alignments with defaults
    final_aligns: list[str] = []
    for i, a in enumerate(alignments):
        final_aligns.append(a if a else ("left" if i == 0 else "center"))

    return _pad_and_finalize(TableModel(headers=headers, rows=rows, alignments=final_aligns, caption=caption, notes=notes))


def parse_delimited_table(text: str, delimiter: str | None = None) -> TableModel:
    raw = text.strip()
    if delimiter is None:
        first_line = raw.splitlines()[0]
        delimiter = "\t" if "\t" in first_line else ","
    reader = csv.reader(io.StringIO(raw), delimiter=delimiter)
    parsed = [row for row in reader if any(cell.strip() for cell in row)]
    if not parsed:
        raise ValueError("Empty CSV/TSV input.")
    headers = [[CellSpec(text=c.strip()) for c in parsed[0]]]
    rows = [[CellSpec(text=c.strip()) for c in r] for r in parsed[1:]]
    return _pad_and_finalize(TableModel(headers=headers, rows=rows))


def _split_latex_row(row_str: str) -> list[str]:
    """Split a LaTeX table row on unescaped '&' while respecting brace depth."""
    parts: list[str] = []
    buf: list[str] = []
    depth = 0
    i = 0
    while i < len(row_str):
        ch = row_str[i]
        if ch == "\\" and i + 1 < len(row_str):
            buf.append(ch)
            buf.append(row_str[i + 1])
            i += 2
            continue
        if ch == "{":
            depth += 1
            buf.append(ch)
        elif ch == "}":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch == "&" and depth == 0:
            parts.append("".join(buf).strip())
            buf = []
        else:
            buf.append(ch)
        i += 1
    parts.append("".join(buf).strip())
    return parts


def _strip_latex_comment(line: str) -> str:
    """Strip unescaped LaTeX % comments while keeping escaped \\% and line-break \\\\%."""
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
    """Read a balanced {...} or [...] group starting at pos (ignoring escaped delimiters)."""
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


def _parse_latex_col_spec(spec: str) -> list[str]:
    """Parse LaTeX tabular column spec into alignment strings ('left'/'center'/'right'),
    properly skipping nested brace groups like p{3cm}, m{2cm}, @{...}, >{...}, and expanding *{N}{...}.
    """
    aligns: list[str] = []
    pending_align = ""
    i = 0
    n = len(spec)
    while i < n:
        ch = spec[i]
        if ch.isspace() or ch == "|":
            i += 1
            continue
        if ch in ("@", "!", "<"):
            grp = _read_balanced_group(spec, i + 1, "{", "}")
            i = grp[1] if grp is not None else i + 1
            continue
        if ch == ">":
            grp = _read_balanced_group(spec, i + 1, "{", "}")
            if grp is not None:
                decl, i = grp
                if "\\centering" in decl:
                    pending_align = "center"
                elif "\\raggedleft" in decl:
                    pending_align = "right"
                elif "\\raggedright" in decl:
                    pending_align = "left"
            else:
                i += 1
            continue
        if ch == "*":
            g_cnt = _read_balanced_group(spec, i + 1, "{", "}")
            if g_cnt is not None:
                g_sub = _read_balanced_group(spec, g_cnt[1], "{", "}")
                if g_sub is not None:
                    try:
                        count = max(0, int(g_cnt[0].strip()))
                    except ValueError:
                        count = 0
                    sub_aligns = _parse_latex_col_spec(g_sub[0])
                    aligns.extend(sub_aligns * count)
                    pending_align = ""
                    i = g_sub[1]
                    continue
            i += 1
            continue
        if ch in ("p", "m", "b"):
            grp = _read_balanced_group(spec, i + 1, "{", "}")
            i = grp[1] if grp is not None else i + 1
            aligns.append(pending_align or "left")
            pending_align = ""
            continue
        if ch == "D":
            pos = i + 1
            for _ in range(3):
                grp = _read_balanced_group(spec, pos, "{", "}")
                if grp is None:
                    break
                pos = grp[1]
            i = pos
            aligns.append(pending_align or "center")
            pending_align = ""
            continue
        if ch == "S":
            opt = _read_balanced_group(spec, i + 1, "[", "]")
            i = opt[1] if opt is not None else i + 1
            aligns.append(pending_align or "center")
            pending_align = ""
            continue
        if ch in ("l", "L", "J", "X"):
            aligns.append(pending_align or "left")
            pending_align = ""
            i += 1
            continue
        if ch in ("c", "C"):
            aligns.append(pending_align or "center")
            pending_align = ""
            i += 1
            continue
        if ch in ("r", "R"):
            aligns.append(pending_align or "right")
            pending_align = ""
            i += 1
            continue
        i += 1
    return aligns


def _extract_latex_caption(src: str) -> str:
    m = re.search(r"\\caption\b", src)
    if not m:
        return ""
    pos = m.end()
    opt = _read_balanced_group(src, pos, "[", "]")
    if opt is not None:
        pos = opt[1]
    grp = _read_balanced_group(src, pos, "{", "}")
    return clean_latex_inline(grp[0]) if grp is not None else ""


def _strip_latex_command_arg(src: str, cmd: str, has_opt: bool = False) -> str:
    """Remove all occurrences of \\cmd[...]{...} (with balanced braces) from src."""
    pat = re.compile(rf"\\{cmd}\b")
    out: list[str] = []
    pos = 0
    while True:
        m = pat.search(src, pos)
        if not m:
            out.append(src[pos:])
            break
        out.append(src[pos : m.start()])
        cur = m.end()
        if has_opt:
            opt = _read_balanced_group(src, cur, "[", "]")
            if opt is not None:
                cur = opt[1]
        grp = _read_balanced_group(src, cur, "{", "}")
        if grp is not None:
            pos = grp[1]
        else:
            out.append(m.group(0))
            pos = m.end()
    return "".join(out)


def _extract_latex_tabular(src: str) -> tuple[list[str], str, str]:
    m = re.search(r"\\begin\{(tabular\*?|tabularx|tabulary|longtable)\}", src)
    if not m:
        return [], src, ""
    env_name = m.group(1)
    pos = m.end()

    # Optional [pos] before width (rare) or before col_spec
    opt = _read_balanced_group(src, pos, "[", "]")
    if opt is not None:
        pos = opt[1]

    # Width argument {width} for tabular*, tabularx, tabulary
    if env_name in ("tabular*", "tabularx", "tabulary"):
        w_grp = _read_balanced_group(src, pos, "{", "}")
        if w_grp is not None:
            pos = w_grp[1]
        opt2 = _read_balanced_group(src, pos, "[", "]")
        if opt2 is not None:
            pos = opt2[1]

    spec_grp = _read_balanced_group(src, pos, "{", "}")
    alignments: list[str] = []
    if spec_grp is not None:
        alignments = _parse_latex_col_spec(spec_grp[0])
        pos = spec_grp[1]

    end_tag = f"\\end{{{env_name}}}"
    end_idx = src.find(end_tag, pos)
    body = src[pos:end_idx] if end_idx != -1 else src[pos:]
    return alignments, body, env_name


def _normalize_longtable_body(body: str) -> str:
    """Remove in-body \\caption/\\label and repeated continuation header/footer blocks in longtable."""
    s = _strip_latex_command_arg(body, "caption", has_opt=True)
    s = _strip_latex_command_arg(s, "label", has_opt=False)
    marker_re = re.compile(r"\\(?:endfirsthead|endhead|endfoot|endlastfoot)\b")
    markers = list(marker_re.finditer(s))
    if not markers:
        return s
    first_head_end = markers[0].start()
    last_marker_end = markers[-1].end()
    head_part = s[:first_head_end]
    tail_part = s[last_marker_end:]
    if not re.search(r"\\(?:midrule|hline)\b", head_part):
        return f"{head_part}\n\\midrule\n{tail_part}"
    return f"{head_part}\n{tail_part}"


def _parse_latex_cell_wrappers(content: str) -> tuple[str, int, int, str]:
    """Unwrap \\multicolumn and \\multirow wrappers (in either nesting order) using balanced braces."""
    colspan = 1
    rowspan = 1
    align = ""
    s = content.strip()
    while True:
        changed = False
        if s.startswith("\\multicolumn"):
            pos = len("\\multicolumn")
            g1 = _read_balanced_group(s, pos, "{", "}")
            if g1 is not None:
                g2 = _read_balanced_group(s, g1[1], "{", "}")
                if g2 is not None:
                    g3 = _read_balanced_group(s, g2[1], "{", "}")
                    if g3 is not None and not s[g3[1] :].strip():
                        try:
                            colspan = max(1, int(g1[0].strip()))
                        except ValueError:
                            colspan = 1
                        spec_aligns = _parse_latex_col_spec(g2[0])
                        if spec_aligns:
                            align = spec_aligns[0]
                        s = g3[0].strip()
                        changed = True
        if not changed and s.startswith("\\multirow"):
            pos = len("\\multirow")
            opt1 = _read_balanced_group(s, pos, "[", "]")
            if opt1 is not None:
                pos = opt1[1]
            g1 = _read_balanced_group(s, pos, "{", "}")
            if g1 is not None:
                pos = g1[1]
                opt2 = _read_balanced_group(s, pos, "[", "]")
                if opt2 is not None:
                    pos = opt2[1]
                g2 = _read_balanced_group(s, pos, "{", "}")
                if g2 is not None:
                    pos = g2[1]
                    opt3 = _read_balanced_group(s, pos, "[", "]")
                    if opt3 is not None:
                        pos = opt3[1]
                    g3 = _read_balanced_group(s, pos, "{", "}")
                    if g3 is not None and not s[g3[1] :].strip():
                        try:
                            rowspan = max(1, int(g1[0].strip()))
                        except ValueError:
                            rowspan = 1
                        s = g3[0].strip()
                        changed = True
        if not changed:
            break
    return s, colspan, rowspan, align


_BOOKTABS_RULE_RE = re.compile(
    r"\\(?:toprule|midrule|bottomrule|addlinespace)\b(?:\s*\[[^\]]*\])?"
    r"|\\cmidrule\b(?:\s*\[[^\]]*\])?(?:\s*\([^)]*\))?(?:\s*\[[^\]]*\])?\s*\{[^}]*\}"
    r"|\\(?:hline|morecmidrules)\b|\\cline\b\s*\{[^}]*\}"
)


def parse_latex_table(text: str) -> TableModel:
    # Remove LaTeX comments (preserving \% and line-break \\%)
    cleaned_lines = [_strip_latex_comment(ln) for ln in text.splitlines()]
    src = "\n".join(cleaned_lines)

    caption = _extract_latex_caption(src)
    alignments, body, env_name = _extract_latex_tabular(src)
    if env_name == "longtable":
        body = _normalize_longtable_body(body)

    # Split rows by \\
    raw_rows = re.split(r"\\\\(?:\s*\[[^\]]*\])?", body)
    headers: list[list[CellSpec]] = []
    rows: list[list[CellSpec]] = []
    seen_midrule = False
    active_rowspans: dict[int, int] = {}

    for raw_row in raw_rows:
        r = raw_row.strip()
        if not r:
            continue
        has_midrule_before = bool(re.search(r"\\midrule\b(?:\s*\[[^\]]*\])?|\\hline\b", r))
        # Check if midrule is at start (separating header from body)
        if re.match(r"^(?:\\addlinespace\b(?:\s*\[[^\]]*\])?\s*)*(?:\\midrule\b(?:\s*\[[^\]]*\])?|\\hline\b)", r) and headers:
            if not seen_midrule:
                active_rowspans.clear()
            seen_midrule = True
        # Strip rule commands (including optional [width] and (trim) args)
        r_clean = _BOOKTABS_RULE_RE.sub("", r).strip()
        if not r_clean:
            if has_midrule_before and headers:
                if not seen_midrule:
                    active_rowspans.clear()
                seen_midrule = True
            continue

        cells_raw = _split_latex_row(r_clean)
        row_cells: list[CellSpec] = []
        prev_active = dict(active_rowspans)
        next_active = {c: rem - 1 for c, rem in prev_active.items() if rem > 1}
        vcol = 0

        for c_str in cells_raw:
            content, colspan, rowspan, align = _parse_latex_cell_wrappers(c_str)
            cleaned_text = clean_latex_inline(content)

            # Consume standard LaTeX empty placeholder cells under active \multirow spans
            if cleaned_text == "" and all(c in prev_active for c in range(vcol, vcol + colspan)):
                vcol += colspan
                continue

            # If a non-empty cell starts on an occupied rowspan slot (omitted '&'), advance past it
            while vcol in prev_active:
                vcol += 1

            if rowspan > 1:
                for c in range(vcol, vcol + colspan):
                    next_active[c] = rowspan - 1

            row_cells.append(
                CellSpec(
                    text=cleaned_text,
                    colspan=colspan,
                    rowspan=rowspan,
                    align=align,
                )
            )
            vcol += colspan

        active_rowspans = next_active

        if not seen_midrule:
            headers.append(row_cells)
        else:
            rows.append(row_cells)

    # If the LaTeX had no \midrule, treat first row as header and rest as data
    if not rows and len(headers) >= 2:
        rows = headers[1:]
        headers = [headers[0]]

    return _pad_and_finalize(TableModel(headers=headers, rows=rows, alignments=alignments, caption=caption))


def detect_and_parse(text: str, input_type: str = "auto") -> TableModel:
    s = text.lstrip("\ufeff").strip()
    if input_type == "json" or (input_type == "auto" and s.startswith("{")):
        return parse_json_table(s)
    if input_type == "latex" or (
        input_type == "auto"
        and ("\\begin{tabular" in s or "\\begin{longtable" in s or "\\toprule" in s or "\\midrule" in s)
    ):
        return parse_latex_table(s)
    if input_type == "markdown" or (
        input_type == "auto" and any(_is_md_separator_line(ln) for ln in s.splitlines())
    ):
        return parse_markdown_table(s)
    if input_type in ("csv", "tsv", "auto"):
        delim = "\t" if input_type == "tsv" else ("," if input_type == "csv" else None)
        return parse_delimited_table(s, delimiter=delim)
    raise ValueError(f"Unsupported input_type: {input_type}")


# ---------------------------------------------------------------------------
# Auto-highlight best (bold) & second-best (underline) numeric values
# ---------------------------------------------------------------------------

_LEADING_NUM_RE = re.compile(
    r"^([+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?)"
)


def _extract_leading_float(text: str) -> float | None:
    s = text.replace("\u2212", "-")
    # Handle LaTeX/Unicode scientific notation like "1.2 × 10^-3^" before stripping superscripts
    s = re.sub(
        r"(?<![A-Za-z0-9])([+-]?(?:\d+(?:\.\d+)?|\.\d+))\s*[×xX]\s*10\^([+-]?\d+)\^",
        r"\1e\2",
        s,
    )
    plain = re.sub(r"\^[^^]+\^|~[^~]+~", "", s)
    plain = re.sub(r"\*\*|__|\*", "", plain).strip()
    m = _LEADING_NUM_RE.match(plain)
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", ""))
    except ValueError:
        return None


def _map_visual_columns(section: list[list[CellSpec]], num_cols: int) -> list[list[CellSpec | None]]:
    """Map every row of a table section to visual columns [0..num_cols-1], respecting colspan/rowspan."""
    grid: list[list[CellSpec | None]] = [[None] * num_cols for _ in range(len(section))]
    for r_idx, row in enumerate(section):
        c_idx = 0
        for cell in row:
            while c_idx < num_cols and grid[r_idx][c_idx] is not None:
                c_idx += 1
            if c_idx >= num_cols:
                break
            colspan = min(cell.colspan, num_cols - c_idx)
            rowspan = min(cell.rowspan, len(section) - r_idx)
            for dr in range(rowspan):
                for dc in range(colspan):
                    grid[r_idx + dr][c_idx + dc] = cell
            c_idx += colspan
    return grid


def apply_auto_highlight(model: TableModel, mode: str) -> None:
    """mode: 'max', 'min', or 'header-arrow' (detect ↑ / ↓ in header)."""
    if not model.rows or not model.headers:
        return
    header_grid = _map_visual_columns(model.headers, model.num_cols)
    body_grid = _map_visual_columns(model.rows, model.num_cols)

    for col_idx in range(1, model.num_cols):
        col_mode = mode
        if mode == "header-arrow":
            detected = ""
            # Check bottom-most header cell covering col_idx first, then parent spanning headers
            for r_idx in range(len(header_grid) - 1, -1, -1):
                hcell = header_grid[r_idx][col_idx]
                if hcell is None:
                    continue
                if "↑" in hcell.text:
                    detected = "max"
                    break
                if "↓" in hcell.text:
                    detected = "min"
                    break
            if not detected:
                continue
            col_mode = detected

        scored: list[tuple[float, CellSpec]] = []
        seen_ids: set[int] = set()
        for r_idx in range(len(body_grid)):
            cell = body_grid[r_idx][col_idx]
            if cell is None or cell.colspan > 1 or id(cell) in seen_ids:
                continue
            seen_ids.add(id(cell))
            val = _extract_leading_float(cell.text)
            if val is not None:
                scored.append((val, cell))

        if len(scored) < 2:
            continue
        unique_vals = sorted({v for v, _ in scored}, reverse=(col_mode == "max"))
        best_val = unique_vals[0]
        second_val = unique_vals[1] if len(unique_vals) > 1 else None
        for val, cell in scored:
            if val == best_val:
                cell.bold = True
            elif second_val is not None and val == second_val:
                cell.underline = True


# ---------------------------------------------------------------------------
# Rich inline token parser (**bold**, __underline__, *italic*, ^sup^, ~sub~)
# ---------------------------------------------------------------------------

INLINE_TOKEN_RE = re.compile(
    r"(\*\*(?:\^[^^]+\^|~[^~]+~|(?!\*\*)[\s\S])+\*\*"
    r"|__(?:\^[^^]+\^|~[^~]+~|(?!__)[\s\S])+__"
    r"|\*(?:\^[^^]+\^|~[^~]+~|[^*])+\*"
    r"|\^[^^]+\^"
    r"|~[^~]+~)"
)


def _tokenize_inline_recursive(
    text: str,
    *,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    vert: str = "",
) -> list[dict[str, Any]]:
    def make_tok(
        t: str,
        b: bool = bold,
        it: bool = italic,
        u: bool = underline,
        v: str = vert,
    ) -> dict[str, Any]:
        tok: dict[str, Any] = {"text": t}
        if b:
            tok["bold"] = True
        if it:
            tok["italic"] = True
        if u:
            tok["underline"] = True
        if v:
            tok["vert"] = v
        return tok

    tokens: list[dict[str, Any]] = []
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            tokens.append(make_tok(text[pos : m.start()]))
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            tokens.extend(
                _tokenize_inline_recursive(
                    tok[2:-2], bold=True, italic=italic, underline=underline, vert=vert
                )
            )
        elif tok.startswith("__") and tok.endswith("__") and len(tok) > 4:
            tokens.extend(
                _tokenize_inline_recursive(
                    tok[2:-2], bold=bold, italic=italic, underline=True, vert=vert
                )
            )
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            tokens.extend(
                _tokenize_inline_recursive(
                    tok[1:-1], bold=bold, italic=True, underline=underline, vert=vert
                )
            )
        elif tok.startswith("^") and tok.endswith("^") and len(tok) > 2:
            tokens.append(make_tok(tok[1:-1], v="superscript"))
        elif tok.startswith("~") and tok.endswith("~") and len(tok) > 2:
            tokens.append(make_tok(tok[1:-1], v="subscript"))
        pos = m.end()
    if pos < len(text):
        tokens.append(make_tok(text[pos:]))
    return tokens


def tokenize_inline(text: str) -> list[dict[str, Any]]:
    return _tokenize_inline_recursive(text) or [{"text": ""}]


# ---------------------------------------------------------------------------
# Native OOXML (.docx) builder — 100% stdlib, zero pip dependencies
# ---------------------------------------------------------------------------


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _pt_to_eighth_pt(pt: float) -> str:
    return str(max(2, int(round(pt * 8))))


def _pt_to_half_pt(pt: float) -> str:
    return str(max(2, int(round(pt * 2))))


def _mm_to_twips(mm: float) -> str:
    return str(int(round(mm * 56.6929)))


_XML_ILLEGAL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _sanitize_xml_text(text: str) -> str:
    """Strip illegal XML 1.0 control characters before inserting into <w:t>."""
    return _XML_ILLEGAL_CHARS_RE.sub("", text)


def _build_run(
    text: str,
    cfg: TableStyleConfig,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    underline: bool = False,
    vert: str = "",
) -> ET.Element:
    r = ET.Element(_w("r"))
    rpr = ET.SubElement(r, _w("rPr"))
    rfonts = ET.SubElement(rpr, _w("rFonts"))
    rfonts.set(_w("ascii"), cfg.font_en)
    rfonts.set(_w("hAnsi"), cfg.font_en)
    rfonts.set(_w("cs"), cfg.font_en)
    rfonts.set(_w("eastAsia"), cfg.font_zh)

    # ECMA-376 CT_RPr order: rFonts -> b -> bCs -> i -> iCs -> sz -> szCs -> u -> vertAlign
    if bold:
        ET.SubElement(rpr, _w("b"))
        ET.SubElement(rpr, _w("bCs"))
    if italic:
        ET.SubElement(rpr, _w("i"))
        ET.SubElement(rpr, _w("iCs"))
    sz = _pt_to_half_pt(size_pt)
    ET.SubElement(rpr, _w("sz")).set(_w("val"), sz)
    ET.SubElement(rpr, _w("szCs")).set(_w("val"), sz)
    if underline:
        ET.SubElement(rpr, _w("u")).set(_w("val"), "single")
    if vert in ("superscript", "subscript"):
        ET.SubElement(rpr, _w("vertAlign")).set(_w("val"), vert)

    clean_text = _sanitize_xml_text(text).replace("\r\n", "\n").replace("\r", "\n")
    segments = clean_text.split("\n")
    for seg_idx, seg in enumerate(segments):
        if seg_idx > 0:
            ET.SubElement(r, _w("br"))
        if seg or len(segments) == 1:
            t = ET.SubElement(r, _w("t"))
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = seg
    return r


def _build_paragraph(
    text: str,
    cfg: TableStyleConfig,
    size_pt: float,
    align: str = "center",
    bold: bool = False,
    underline: bool = False,
    space_before: int = 0,
    space_after: int = 0,
    keep_next: bool = False,
) -> ET.Element:
    p = ET.Element(_w("p"))
    ppr = ET.SubElement(p, _w("pPr"))
    # ECMA-376 CT_PPrBase order: keepNext -> spacing -> ind -> jc
    if keep_next:
        ET.SubElement(ppr, _w("keepNext"))
    spacing = ET.SubElement(ppr, _w("spacing"))
    spacing.set(_w("before"), str(space_before))
    spacing.set(_w("after"), str(space_after))
    spacing.set(_w("line"), "240")
    spacing.set(_w("lineRule"), "auto")
    # Explicitly reset indentation so cells/captions/notes never inherit Chinese Normal 2-char first-line indent
    ind = ET.SubElement(ppr, _w("ind"))
    ind.set(_w("left"), "0")
    ind.set(_w("right"), "0")
    ind.set(_w("firstLine"), "0")
    ind.set(_w("firstLineChars"), "0")
    jc = ET.SubElement(ppr, _w("jc"))
    jc.set(_w("val"), align if align in ("left", "center", "right") else "center")

    for tok in tokenize_inline(text):
        p.append(
            _build_run(
                tok["text"],
                cfg,
                size_pt=size_pt,
                bold=bold or bool(tok.get("bold")),
                italic=bool(tok.get("italic")),
                underline=underline or bool(tok.get("underline")),
                vert=str(tok.get("vert", "")),
            )
        )
    return p


def _expand_grid(
    rows: list[list[CellSpec]], num_cols: int, is_header: bool = False
) -> list[list[dict[str, Any]]]:
    """Expand colspan/rowspan into a rectangular grid with OOXML vMerge markers."""
    grid: list[list[dict[str, Any] | None]] = [[None] * num_cols for _ in range(len(rows))]
    total_rows = len(rows)
    for r_idx, row in enumerate(rows):
        c_idx = 0
        for cell in row:
            while c_idx < num_cols and grid[r_idx][c_idx] is not None:
                c_idx += 1
            if c_idx >= num_cols:
                break
            colspan = min(cell.colspan, num_cols - c_idx)
            rowspan = min(cell.rowspan, total_rows - r_idx)
            reaches_header_bottom = is_header and (r_idx + rowspan == total_rows)
            for dr in range(rowspan):
                is_bottom_slice = dr == rowspan - 1
                # Never draw bottom_rule on intermediate rowspan slices (dr < rowspan - 1);
                # always draw bottom_rule on the bottom-most slice if reaching the header bottom or flagged.
                eff_bottom = (cell.bottom_rule or reaches_header_bottom) if is_bottom_slice else False
                if dr == 0:
                    slice_cell = replace(cell, bottom_rule=eff_bottom)
                else:
                    slice_cell = CellSpec(text="", bottom_rule=eff_bottom)
                entry = {
                    "cell": slice_cell,
                    "colspan": colspan,
                    "vmerge": "restart" if (rowspan > 1 and dr == 0) else ("continue" if rowspan > 1 else ""),
                }
                grid[r_idx + dr][c_idx] = entry
                for dc in range(1, colspan):
                    grid[r_idx + dr][c_idx + dc] = {"covered": True}
            c_idx += colspan

    # Fill any unpopulated slots with empty cells
    final_rows: list[list[dict[str, Any]]] = []
    for r_idx, r in enumerate(grid):
        is_last_header_row = is_header and (r_idx == total_rows - 1)
        out_row: list[dict[str, Any]] = []
        for slot in r:
            if slot is None:
                out_row.append(
                    {"cell": CellSpec(text="", bottom_rule=is_last_header_row), "colspan": 1, "vmerge": ""}
                )
            elif not slot.get("covered"):
                out_row.append(slot)
        final_rows.append(out_row)
    return final_rows


def build_table_elements(model: TableModel, cfg: TableStyleConfig) -> list[ET.Element]:
    if model.num_cols <= 0 or (not model.headers and not model.rows):
        raise ValueError("Cannot build an empty table (no headers or rows).")

    elements: list[ET.Element] = []

    def add_captions(keep_next: bool) -> None:
        if model.caption:
            elements.append(
                _build_paragraph(
                    model.caption,
                    cfg,
                    size_pt=cfg.caption_size_pt,
                    align="center",
                    bold=True,
                    space_before=120,
                    space_after=60,
                    keep_next=keep_next,
                )
            )
        if model.caption_en:
            elements.append(
                _build_paragraph(
                    model.caption_en,
                    cfg,
                    size_pt=cfg.caption_size_pt,
                    align="center",
                    bold=True,
                    space_before=0,
                    space_after=60,
                    keep_next=keep_next,
                )
            )

    if cfg.caption_position == "top":
        add_captions(keep_next=True)

    tbl = ET.Element(_w("tbl"))
    tbl_pr = ET.SubElement(tbl, _w("tblPr"))
    tbl_w = ET.SubElement(tbl_pr, _w("tblW"))
    tbl_w.set(_w("w"), _mm_to_twips(cfg.width_mm))
    tbl_w.set(_w("type"), "dxa")

    jc = ET.SubElement(tbl_pr, _w("jc"))
    jc.set(_w("val"), "center")

    # Three-line borders in ECMA-376 CT_TblBorders order: top -> left -> bottom -> right -> insideH -> insideV
    borders = ET.SubElement(tbl_pr, _w("tblBorders"))
    top_bottom_sz = _pt_to_eighth_pt(cfg.top_bottom_rule_pt)
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = ET.SubElement(borders, _w(side))
        if side in ("top", "bottom"):
            b.set(_w("val"), "single")
            b.set(_w("sz"), top_bottom_sz)
            b.set(_w("space"), "0")
            b.set(_w("color"), "000000")
        else:
            b.set(_w("val"), "none")

    # Comfortable academic cell padding in ECMA-376 CT_TblCellMar order: top -> left -> bottom -> right
    cell_mar = ET.SubElement(tbl_pr, _w("tblCellMar"))
    for side, val in (("top", "40"), ("left", "80"), ("bottom", "40"), ("right", "80")):
        m = ET.SubElement(cell_mar, _w(side))
        m.set(_w("w"), val)
        m.set(_w("type"), "dxa")

    # Table grid columns (distribute remainder twips so sum(gridCol) == tblW exactly)
    tbl_grid = ET.SubElement(tbl, _w("tblGrid"))
    total_tbl_w = int(_mm_to_twips(cfg.width_mm))
    num_cols = max(1, model.num_cols)
    base_col_w, rem_col_w = divmod(total_tbl_w, num_cols)
    col_widths = [base_col_w + (1 if idx < rem_col_w else 0) for idx in range(num_cols)]
    for cw in col_widths:
        ET.SubElement(tbl_grid, _w("gridCol")).set(_w("w"), str(cw))

    mid_sz = _pt_to_eighth_pt(cfg.mid_rule_pt)

    def append_rows(expanded_rows: list[list[dict[str, Any]]], is_header: bool) -> None:
        for row_slots in expanded_rows:
            tr = ET.SubElement(tbl, _w("tr"))
            tr_pr = ET.SubElement(tr, _w("trPr"))
            ET.SubElement(tr_pr, _w("cantSplit"))
            if is_header:
                ET.SubElement(tr_pr, _w("tblHeader"))

            col_cursor = 0
            for slot in row_slots:
                cell: CellSpec = slot["cell"]
                colspan: int = slot["colspan"]
                vmerge: str = slot["vmerge"]

                tc = ET.SubElement(tr, _w("tc"))
                tc_pr = ET.SubElement(tc, _w("tcPr"))
                tc_w = ET.SubElement(tc_pr, _w("tcW"))
                span_w = sum(col_widths[col_cursor : col_cursor + colspan]) or (base_col_w * colspan)
                tc_w.set(_w("w"), str(span_w))
                tc_w.set(_w("type"), "dxa")

                # ECMA-376 CT_TcPrInner order: tcW -> gridSpan -> vMerge -> tcBorders -> vAlign
                if colspan > 1:
                    ET.SubElement(tc_pr, _w("gridSpan")).set(_w("val"), str(colspan))
                if vmerge == "restart":
                    ET.SubElement(tc_pr, _w("vMerge")).set(_w("val"), "restart")
                elif vmerge == "continue":
                    ET.SubElement(tc_pr, _w("vMerge"))

                if cell.bottom_rule:
                    tc_borders = ET.SubElement(tc_pr, _w("tcBorders"))
                    bot = ET.SubElement(tc_borders, _w("bottom"))
                    bot.set(_w("val"), "single")
                    bot.set(_w("sz"), mid_sz)
                    bot.set(_w("space"), "0")
                    bot.set(_w("color"), "000000")

                ET.SubElement(tc_pr, _w("vAlign")).set(_w("val"), "center")

                if is_header:
                    align = cell.align or "center"
                else:
                    align = cell.align or (
                        model.alignments[col_cursor] if col_cursor < len(model.alignments) else "center"
                    )

                tc.append(
                    _build_paragraph(
                        cell.text,
                        cfg,
                        size_pt=cfg.font_size_pt,
                        align=align,
                        bold=cell.bold or (is_header and cfg.header_bold),
                        underline=cell.underline,
                    )
                )
                col_cursor += colspan

    append_rows(_expand_grid(model.headers, model.num_cols, is_header=True), is_header=True)
    append_rows(_expand_grid(model.rows, model.num_cols, is_header=False), is_header=False)
    elements.append(tbl)

    if cfg.caption_position == "bottom":
        add_captions(keep_next=False)

    for note in model.notes:
        elements.append(
            _build_paragraph(
                note,
                cfg,
                size_pt=cfg.note_size_pt,
                align="left",
                space_before=40,
                space_after=60,
            )
        )

    return elements


CONTENT_TYPES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

RELS_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""


PAPER_SIZES_TWIPS: dict[str, tuple[int, int]] = {
    "a4": (11906, 16838),
    "letter": (12240, 15840),
}


def _compute_page_geometry(cfg: TableStyleConfig | None) -> tuple[int, int, int, int]:
    """Return (pg_w, pg_h, margin_tb, margin_lr) in twips so printable width fits cfg.width_mm."""
    paper_key = (cfg.paper_size if cfg is not None else "A4").strip().lower()
    if "letter" in paper_key:
        pg_w, pg_h = PAPER_SIZES_TWIPS["letter"]
    else:
        pg_w, pg_h = PAPER_SIZES_TWIPS["a4"]

    default_mar = 1440  # 25.4 mm (1 inch)
    min_lr_mar = int(round(10.0 * 56.6929))  # 10.0 mm -> 567 twips
    width_mm = cfg.width_mm if cfg is not None else 150.0
    tbl_w = int(_mm_to_twips(width_mm))

    if pg_w - 2 * default_mar >= tbl_w:
        lr_mar = default_mar
    else:
        lr_mar = max(min_lr_mar, (pg_w - tbl_w) // 2)
    return pg_w, pg_h, default_mar, lr_mar


def write_new_docx(
    elements: list[ET.Element], out_path: Path, cfg: TableStyleConfig | None = None
) -> None:
    doc = ET.Element(_w("document"))
    body = ET.SubElement(doc, _w("body"))
    for el in elements:
        body.append(el)
    # Trailing empty paragraph for smooth editing in Word/WPS
    body.append(ET.Element(_w("p")))
    pg_w, pg_h, mar_tb, mar_lr = _compute_page_geometry(cfg)
    sect_pr = ET.SubElement(body, _w("sectPr"))
    pg_sz = ET.SubElement(sect_pr, _w("pgSz"))
    pg_sz.set(_w("w"), str(pg_w))
    pg_sz.set(_w("h"), str(pg_h))
    pg_mar = ET.SubElement(sect_pr, _w("pgMar"))
    for side, val in (
        ("top", str(mar_tb)),
        ("right", str(mar_lr)),
        ("bottom", str(mar_tb)),
        ("left", str(mar_lr)),
    ):
        pg_mar.set(_w(side), val)

    xml_bytes = ET.tostring(doc, encoding="utf-8", xml_declaration=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", xml_bytes)


_XML_TOKEN_RE = re.compile(
    r"<!--[\s\S]*?-->"
    r"|<!\[CDATA\[[\s\S]*?\]\]>"
    r"|<\?[\s\S]*?\?>"
    r"|</?([A-Za-z_][\w:.-]*)(?:[^\"'>]|\"[^\"]*\"|'[^']*')*>"
)


def _serialize_body_fragments(elements: list[ET.Element], declare_w_ns: bool = False) -> str:
    """Serialize newly generated body elements + trailing paragraph using the w: prefix."""
    ET.register_namespace("w", W_NS)
    items = list(elements) + [ET.Element(_w("p"))]
    if declare_w_ns:
        return "".join(ET.tostring(el, encoding="unicode") for el in items)
    wrapper = ET.Element(_w("_frag"))
    for el in items:
        wrapper.append(el)
    raw = ET.tostring(wrapper, encoding="unicode")
    start = raw.find(">") + 1
    end = raw.rfind("<")
    return raw[start:end]


def _inject_fragments_into_document_xml(doc_xml: str, elements: list[ET.Element]) -> str:
    """Surgically insert serialized OOXML fragments right before the final top-level <w:sectPr>
    (or </w:body> if absent), leaving the existing <w:document ...> declaration, mc:Ignorable,
    namespaces, and body XML byte-for-byte untouched.
    """
    w_ns_match = re.search(
        r'xmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*["\']' + re.escape(W_NS) + r'["\']',
        doc_xml,
    )
    w_prefix = w_ns_match.group(1) if w_ns_match is not None else "w"
    body_tag = f"{w_prefix}:body" if w_prefix else "body"
    sect_pr_tag = f"{w_prefix}:sectPr" if w_prefix else "sectPr"
    fragment_xml = _serialize_body_fragments(elements, declare_w_ns=(w_prefix != "w"))

    body_open: re.Match[str] | None = None
    for m in _XML_TOKEN_RE.finditer(doc_xml):
        tag = m.group(1)
        if not tag:
            continue
        tok = m.group(0)
        if not tok.startswith("</") and tag == body_tag:
            body_open = m
            break

    if body_open is None:
        raise ValueError("Invalid .docx: missing w:body element.")

    # Handle empty self-closing <w:body/>
    if body_open.group(0).endswith("/>"):
        open_no_slash = body_open.group(0)[:-2].rstrip()
        return (
            doc_xml[: body_open.start()]
            + f"{open_no_slash}>{fragment_xml}</{body_tag}>"
            + doc_xml[body_open.end() :]
        )

    depth = 0
    final_sect_pr_start: int | None = None
    body_close_start: int | None = None
    for m in _XML_TOKEN_RE.finditer(doc_xml, body_open.end()):
        tag = m.group(1)
        if not tag:
            continue
        tok = m.group(0)
        is_close = tok.startswith("</")
        is_self_close = tok.endswith("/>")
        if is_close:
            if depth == 0 and tag == body_tag:
                body_close_start = m.start()
                break
            depth = max(0, depth - 1)
        else:
            if depth == 0 and tag == sect_pr_tag:
                final_sect_pr_start = m.start()
            if not is_self_close:
                depth += 1

    if body_close_start is None:
        raise ValueError("Invalid .docx: unclosed w:body element.")

    insert_pos = final_sect_pr_start if final_sect_pr_start is not None else body_close_start
    return doc_xml[:insert_pos] + fragment_xml + doc_xml[insert_pos:]


def append_to_existing_docx(elements: list[ET.Element], target_path: Path) -> Path:
    if not target_path.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_path}")

    with zipfile.ZipFile(target_path, "r") as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]

    doc_bytes: bytes | None = None
    for info, data in entries:
        if info.filename == "word/document.xml":
            doc_bytes = data
            break
    if doc_bytes is None:
        raise ValueError("Invalid .docx: missing word/document.xml.")

    doc_xml = doc_bytes.decode("utf-8")
    new_doc_xml = _inject_fragments_into_document_xml(doc_xml, elements)
    new_doc_bytes = new_doc_xml.encode("utf-8")

    # Validate well-formedness & namespace bindings before touching target_path
    ET.fromstring(new_doc_bytes)

    fd, tmp_name = tempfile.mkstemp(
        dir=str(target_path.parent),
        prefix=f".{target_path.name}.",
        suffix=".tmp",
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    backup_path = target_path.with_suffix(target_path.suffix + ".bak")
    try:
        with zipfile.ZipFile(tmp_path, "w") as zout:
            for info, data in entries:
                out_info = zipfile.ZipInfo(filename=info.filename, date_time=info.date_time)
                out_info.compress_type = info.compress_type
                out_info.comment = info.comment
                out_info.create_system = info.create_system
                out_info.external_attr = info.external_attr
                out_info.internal_attr = info.internal_attr
                payload = new_doc_bytes if info.filename == "word/document.xml" else data
                zout.writestr(out_info, payload, compress_type=info.compress_type)
        try:
            shutil.copymode(target_path, tmp_path)
        except OSError:
            pass
        # Preserve original .bak on repeated --append calls; only create if absent
        if not backup_path.exists():
            shutil.copy2(target_path, backup_path)
        os.replace(tmp_path, target_path)
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise
    return backup_path


# ---------------------------------------------------------------------------
# HTML (clipboard-ready for Word/WPS) & LaTeX booktabs exporters
# ---------------------------------------------------------------------------


def _render_html_inline(text: str) -> str:
    parts: list[str] = []
    for tok in tokenize_inline(text):
        escaped = (
            html.escape(tok["text"])
            .replace("\r\n", "\n")
            .replace("\r", "\n")
            .replace("\n", "<br/>")
        )
        if tok.get("bold"):
            escaped = f"<strong>{escaped}</strong>"
        if tok.get("underline"):
            escaped = f"<u>{escaped}</u>"
        if tok.get("italic"):
            escaped = f"<em>{escaped}</em>"
        if tok.get("vert") == "superscript":
            escaped = f"<sup>{escaped}</sup>"
        elif tok.get("vert") == "subscript":
            escaped = f"<sub>{escaped}</sub>"
        parts.append(escaped)
    return "".join(parts)


def render_html(model: TableModel, cfg: TableStyleConfig) -> str:
    font_css = f"'{cfg.font_en}', '{cfg.font_zh}', serif"
    out = [
        f"<div style=\"font-family:{font_css}; font-size:{cfg.font_size_pt}pt;\">",
    ]
    if model.caption and cfg.caption_position == "top":
        out.append(
            f"<p style=\"text-align:center; font-size:{cfg.caption_size_pt}pt; font-weight:bold; margin:4pt 0;\">"
            f"{_render_html_inline(model.caption)}</p>"
        )
    if model.caption_en and cfg.caption_position == "top":
        out.append(
            f"<p style=\"text-align:center; font-size:{cfg.caption_size_pt}pt; font-weight:bold; margin:2pt 0 4pt 0;\">"
            f"{_render_html_inline(model.caption_en)}</p>"
        )

    out.append(
        f"<table style=\"border-collapse:collapse; width:100%; font-family:{font_css}; font-size:{cfg.font_size_pt}pt; "
        f"border-top:{cfg.top_bottom_rule_pt}pt solid #000; border-bottom:{cfg.top_bottom_rule_pt}pt solid #000;\">"
    )
    out.append("<thead>")
    header_count = len(model.headers)
    for r_idx, hrow in enumerate(model.headers):
        out.append("<tr>")
        for cell in hrow:
            attrs = []
            if cell.colspan > 1:
                attrs.append(f'colspan="{cell.colspan}"')
            if cell.rowspan > 1:
                attrs.append(f'rowspan="{cell.rowspan}"')
            eff_rowspan = min(cell.rowspan, header_count - r_idx)
            has_bottom = cell.bottom_rule or (r_idx + eff_rowspan == header_count)
            border_b = f"border-bottom:{cfg.mid_rule_pt}pt solid #000;" if has_bottom else ""
            weight = "font-weight:bold;" if cfg.header_bold else ""
            style = f"text-align:{cell.align or 'center'}; padding:3pt 6pt; {weight} {border_b}"
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            out.append(f"<th{attr_str} style=\"{style}\">{_render_html_inline(cell.text)}</th>")
        out.append("</tr>")
    out.append("</thead><tbody>")
    active_body_rowspans: dict[int, int] = {}
    for r in model.rows:
        out.append("<tr>")
        vcol = 0
        next_body_rowspans = {c: rem - 1 for c, rem in active_body_rowspans.items() if rem > 1}
        for cell in r:
            while vcol in active_body_rowspans:
                vcol += 1
            attrs = []
            if cell.colspan > 1:
                attrs.append(f'colspan="{cell.colspan}"')
            if cell.rowspan > 1:
                attrs.append(f'rowspan="{cell.rowspan}"')
                for c in range(vcol, vcol + cell.colspan):
                    next_body_rowspans[c] = cell.rowspan - 1
            align = cell.align or (model.alignments[vcol] if vcol < len(model.alignments) else "center")
            dec = ""
            if cell.bold:
                dec += "font-weight:bold;"
            if cell.underline:
                dec += "text-decoration:underline;"
            style = f"text-align:{align}; padding:3pt 6pt; {dec}"
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            out.append(f"<td{attr_str} style=\"{style}\">{_render_html_inline(cell.text)}</td>")
            vcol += cell.colspan
        active_body_rowspans = next_body_rowspans
        out.append("</tr>")
    out.append("</tbody></table>")
    if model.caption and cfg.caption_position == "bottom":
        out.append(
            f"<p style=\"text-align:center; font-size:{cfg.caption_size_pt}pt; font-weight:bold; margin:4pt 0;\">"
            f"{_render_html_inline(model.caption)}</p>"
        )
    if model.caption_en and cfg.caption_position == "bottom":
        out.append(
            f"<p style=\"text-align:center; font-size:{cfg.caption_size_pt}pt; font-weight:bold; margin:2pt 0 4pt 0;\">"
            f"{_render_html_inline(model.caption_en)}</p>"
        )
    for note in model.notes:
        out.append(f"<p style=\"text-align:left; font-size:{cfg.note_size_pt}pt; margin:4pt 0;\">{_render_html_inline(note)}</p>")
    out.append("</div>")
    return "\n".join(out)


def _escape_latex_text(s: str) -> str:
    s = s.replace("\r\n", "\n").replace("\r", "\n").replace("\n", " ")
    s = (
        s.replace("&", "\\&")
        .replace("%", "\\%")
        .replace("$", "\\$")
        .replace("#", "\\#")
        .replace("_", "\\_")
    )
    s = (
        s.replace("±", "$\\pm$")
        .replace("↑", "$\\uparrow$")
        .replace("↓", "$\\downarrow$")
        .replace("×", "$\\times$")
        .replace("≤", "$\\leq$")
        .replace("≥", "$\\geq$")
        .replace("≠", "$\\neq$")
        .replace("°", "$^\\circ$")
    )
    return s


def _render_latex_inline(text: str) -> str:
    parts: list[str] = []
    for tok in tokenize_inline(text):
        chunk = _escape_latex_text(tok["text"])
        if tok.get("vert") == "superscript":
            chunk = f"\\textsuperscript{{{chunk}}}"
        elif tok.get("vert") == "subscript":
            chunk = f"\\textsubscript{{{chunk}}}"
        if tok.get("italic"):
            chunk = f"\\textit{{{chunk}}}"
        if tok.get("underline"):
            chunk = f"\\underline{{{chunk}}}"
        if tok.get("bold"):
            chunk = f"\\textbf{{{chunk}}}"
        parts.append(chunk)
    return "".join(parts)


def _render_latex_cell(cell: CellSpec) -> str:
    txt = _render_latex_inline(cell.text)
    if cell.bold and "\\textbf{" not in txt:
        txt = f"\\textbf{{{txt}}}"
    if cell.underline and "\\underline{" not in txt:
        txt = f"\\underline{{{txt}}}"
    if cell.rowspan > 1:
        txt = f"\\multirow{{{cell.rowspan}}}{{*}}{{{txt}}}"
    if cell.colspan > 1:
        a = (cell.align or "c")[0]
        txt = f"\\multicolumn{{{cell.colspan}}}{{{a}}}{{{txt}}}"
    return txt


def render_latex(model: TableModel) -> str:
    num_cols = model.num_cols or _compute_num_cols(model.headers, model.rows)
    aligns = list(model.alignments)
    if len(aligns) < num_cols:
        default_aligns = ["left"] + ["center"] * max(0, num_cols - 1)
        aligns = aligns + default_aligns[len(aligns) :]
    col_spec = "".join((a[0] if a in ("left", "center", "right") else "c") for a in aligns[:num_cols])

    lines = ["\\begin{table}[htbp]", "\\centering"]
    if model.caption:
        lines.append(f"\\caption{{{_render_latex_inline(model.caption)}}}")
    if model.caption_en:
        lines.append(f"% English caption: {_render_latex_inline(model.caption_en)}")
    lines.append(f"\\begin{{tabular}}{{{col_spec}}}")
    lines.append("\\toprule")

    active_hdr: dict[int, int] = {}
    for r_idx, hrow in enumerate(model.headers):
        parts: list[str] = []
        rules: list[str] = []
        next_active = {c: rem - 1 for c, rem in active_hdr.items() if rem > 1}
        vcol = 0
        for cell in hrow:
            while vcol in active_hdr:
                parts.append("")
                vcol += 1
            parts.append(_render_latex_cell(cell))
            if cell.rowspan > 1:
                for c in range(vcol, vcol + cell.colspan):
                    next_active[c] = cell.rowspan - 1
            elif cell.colspan > 1 and r_idx < len(model.headers) - 1:
                rules.append(f"\\cmidrule(lr){{{vcol + 1}-{vcol + cell.colspan}}}")
            vcol += cell.colspan
        while vcol in active_hdr:
            parts.append("")
            vcol += 1
        active_hdr = next_active
        lines.append(" & ".join(parts) + " \\\\")
        if rules:
            lines.append(" ".join(rules))

    lines.append("\\midrule")
    active_body: dict[int, int] = {}
    for r in model.rows:
        parts = []
        next_active = {c: rem - 1 for c, rem in active_body.items() if rem > 1}
        vcol = 0
        for cell in r:
            while vcol in active_body:
                parts.append("")
                vcol += 1
            parts.append(_render_latex_cell(cell))
            if cell.rowspan > 1:
                for c in range(vcol, vcol + cell.colspan):
                    next_active[c] = cell.rowspan - 1
            vcol += cell.colspan
        while vcol in active_body:
            parts.append("")
            vcol += 1
        active_body = next_active
        lines.append(" & ".join(parts) + " \\\\")

    lines.append("\\bottomrule")
    lines.append("\\end{tabular}")
    if model.notes:
        lines.append("\\begin{tablenotes}")
        lines.append("\\footnotesize")
        for note in model.notes:
            lines.append(f"\\item {_render_latex_inline(note)}")
        lines.append("\\end{tablenotes}")
    lines.append("\\end{table}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Verification gate ([PASS] / [FAIL]) & clipboard helper
# ---------------------------------------------------------------------------

LEAKED_LATEX_RE = re.compile(
    r"\\(?:textbf|textit|emph|mathbf|bm|underline|multicolumn|multirow"
    r"|toprule|midrule|bottomrule|hline|cline|cmidrule|begin|end|caption"
    r"|extracolsep|pm|uparrow|downarrow|times|mathrm)\b"
)


def verify_docx(path: Path, new_table_count: int | None = None) -> dict[str, Any]:
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

    tables = root.findall(f".//{_w('tbl')}")
    if new_table_count is not None:
        target_tables = tables[-new_table_count:] if new_table_count > 0 else []
        texts = [t.text or "" for tbl in target_tables for t in tbl.findall(f".//{_w('t')}")]
    else:
        target_tables = tables[-1:] if tables else []
        texts = [t.text or "" for t in root.findall(f".//{_w('t')}")]

    leaked = sorted({m.group(0) for txt in texts for m in LEAKED_LATEX_RE.finditer(txt)})

    three_line_ok = False
    header_repeat_ok = False
    fonts_ok = False

    if target_tables:
        all_three_line = True
        all_header_repeat = True
        all_fonts = True
        for tbl in target_tables:
            borders = tbl.find(f"{_w('tblPr')}/{_w('tblBorders')}")
            tbl_borders_ok = False
            if borders is not None:
                top = borders.find(_w("top"))
                bot = borders.find(_w("bottom"))
                left = borders.find(_w("left"))
                right = borders.find(_w("right"))
                inside_h = borders.find(_w("insideH"))
                inside_v = borders.find(_w("insideV"))
                tbl_borders_ok = (
                    top is not None
                    and top.get(_w("val")) == "single"
                    and bot is not None
                    and bot.get(_w("val")) == "single"
                    and (left is None or left.get(_w("val")) == "none")
                    and (right is None or right.get(_w("val")) == "none")
                    and (inside_h is None or inside_h.get(_w("val")) == "none")
                    and (inside_v is None or inside_v.get(_w("val")) == "none")
                )

            header_rows = [
                tr
                for tr in tbl.findall(_w("tr"))
                if tr.find(f"{_w('trPr')}/{_w('tblHeader')}") is not None
            ]
            tbl_header_ok = bool(header_rows)

            header_mid_rule_ok = False
            if header_rows:
                last_header_tcs = header_rows[-1].findall(_w("tc"))
                if last_header_tcs:
                    header_mid_rule_ok = all(
                        (b := tc.find(f"{_w('tcPr')}/{_w('tcBorders')}/{_w('bottom')}")) is not None
                        and b.get(_w("val")) == "single"
                        for tc in last_header_tcs
                    )

            all_three_line = all_three_line and tbl_borders_ok and header_mid_rule_ok
            all_header_repeat = all_header_repeat and tbl_header_ok

            runs = tbl.findall(f".//{_w('r')}")
            rfonts = tbl.findall(f".//{_w('rFonts')}")
            tbl_fonts_ok = (
                bool(runs)
                and len(rfonts) >= len(runs)
                and all(bool(rf.get(_w("ascii")) and rf.get(_w("eastAsia"))) for rf in rfonts)
            )
            all_fonts = all_fonts and tbl_fonts_ok

        three_line_ok = all_three_line
        header_repeat_ok = all_header_repeat
        fonts_ok = all_fonts

    passed = bool(target_tables) and three_line_ok and header_repeat_ok and fonts_ok and not leaked
    return {
        "status": "PASS" if passed else "FAIL",
        "table_count": len(tables),
        "three_line_ok": three_line_ok,
        "header_repeat_ok": header_repeat_ok,
        "fonts_ok": fonts_ok,
        "leaked_latex": leaked,
    }


def build_cf_html(html_str: str) -> str:
    """Wrap an HTML fragment in a valid Windows CF_HTML clipboard payload with exact UTF-8 byte offsets."""
    prefix = '<html>\r\n<head><meta charset="utf-8"></head>\r\n<body>\r\n<!--StartFragment-->'
    suffix = "<!--EndFragment-->\r\n</body>\r\n</html>"
    header_template = (
        "Version:0.9\r\n"
        "StartHTML:{start_html:010d}\r\n"
        "EndHTML:{end_html:010d}\r\n"
        "StartFragment:{start_fragment:010d}\r\n"
        "EndFragment:{end_fragment:010d}\r\n"
    )
    dummy_header = header_template.format(
        start_html=0, end_html=0, start_fragment=0, end_fragment=0
    )
    header_bytes = len(dummy_header.encode("utf-8"))
    prefix_bytes = len(prefix.encode("utf-8"))
    frag_bytes = len(html_str.encode("utf-8"))
    suffix_bytes = len(suffix.encode("utf-8"))

    start_html = header_bytes
    start_fragment = header_bytes + prefix_bytes
    end_fragment = start_fragment + frag_bytes
    end_html = end_fragment + suffix_bytes

    header = header_template.format(
        start_html=start_html,
        end_html=end_html,
        start_fragment=start_fragment,
        end_fragment=end_fragment,
    )
    return f"{header}{prefix}{html_str}{suffix}"


def copy_to_clipboard(text: str, is_html: bool = False) -> bool:
    os_name = platform.system()
    try:
        if os_name == "Darwin":
            if is_html:
                html_doc = (
                    text
                    if "<html" in text.lower()
                    else f'<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>{text}</body></html>'
                )
                html_hex = html_doc.encode("utf-8").hex().upper()
                text_hex = text.encode("utf-8").hex().upper()
                script = (
                    f"set the clipboard to {{«class HTML»:«data HTML{html_hex}», "
                    f"«class utf8»:«data utf8{text_hex}»}}\n"
                )
                try:
                    subprocess.run(
                        ["osascript", "-"],
                        input=script.encode("utf-8"),
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=10,
                        check=True,
                    )
                    return True
                except Exception:
                    pass
            subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True)
            return True
        if os_name == "Windows":
            if is_html:
                cf_html = build_cf_html(text)
                ps_script = (
                    "[Console]::InputEncoding=[System.Text.Encoding]::UTF8; "
                    "Add-Type -AssemblyName System.Windows.Forms; "
                    "$h=[Console]::In.ReadToEnd(); "
                    "$d=New-Object System.Windows.Forms.DataObject; "
                    "$d.SetText($h,[System.Windows.Forms.TextDataFormat]::Html); "
                    "$m=[regex]::Match($h,'<!--StartFragment-->([\\s\\S]*?)<!--EndFragment-->'); "
                    "$d.SetText($(if($m.Success){$m.Groups[1].Value}else{$h}),[System.Windows.Forms.TextDataFormat]::UnicodeText); "
                    "[System.Windows.Forms.Clipboard]::SetDataObject($d,$true)"
                )
                try:
                    subprocess.run(
                        ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
                        input=cf_html.encode("utf-8"),
                        stdout=subprocess.DEVNULL,
                        stderr=subprocess.DEVNULL,
                        timeout=10,
                        check=True,
                    )
                    return True
                except Exception:
                    pass
            subprocess.run(
                [
                    "powershell",
                    "-NoProfile",
                    "-Command",
                    "[Console]::InputEncoding=[Text.Encoding]::UTF8; Set-Clipboard -Value ([Console]::In.ReadToEnd())",
                ],
                input=text.encode("utf-8"),
                check=True,
            )
            return True
        linux_cmds = (
            (
                ["wl-copy", "--type", "text/html"],
                ["xclip", "-selection", "clipboard", "-t", "text/html"],
                ["xsel", "--clipboard", "--input"],
            )
            if is_html
            else (
                ["wl-copy"],
                ["xclip", "-selection", "clipboard"],
                ["xsel", "--clipboard", "--input"],
            )
        )
        for cmd in linux_cmds:
            if shutil.which(cmd[0]):
                subprocess.run(
                    cmd,
                    input=text.encode("utf-8"),
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=5,
                    check=True,
                )
                return True
    except Exception:
        return False
    return False


# ---------------------------------------------------------------------------
# CLI entry point
# ---------------------------------------------------------------------------


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Convert tables (JSON/Markdown/CSV/LaTeX) to academic Word three-line tables.")
    parser.add_argument("--file", help="Input file path (.json, .md, .csv, .tsv, .tex); reads stdin if omitted")
    parser.add_argument("--input-type", choices=["auto", "json", "markdown", "csv", "tsv", "latex"], default="auto")
    parser.add_argument("--format", choices=["docx", "html", "latex"], default="docx")
    parser.add_argument("-o", "--output", help="Output file path (required for docx unless --append is set)")
    parser.add_argument("--append", help="Append table to an existing .docx (creates .docx.bak backup)")
    parser.add_argument("--clipboard", action="store_true", help="Copy html/latex output to system clipboard")

    # Style & journal preset options
    parser.add_argument("--journal", help="Target journal preset ID/alias from journal-presets (e.g. ieee-tro, aiaa-jgcd, hkxb-cn)")
    parser.add_argument("--span", choices=["single", "double"], default="double", help="Use single or double column width from journal preset")
    parser.add_argument("--size", help="Font size in pt or Chinese size name (e.g. 五号, 小五, 9, 10.5)")
    parser.add_argument("--font-en", help="Latin/numeric font (default: Times New Roman)")
    parser.add_argument("--font-zh", help="CJK font (default: 宋体)")
    parser.add_argument("--caption", help="Override table caption")
    parser.add_argument("--caption-en", help="Optional English bilingual caption")
    parser.add_argument("--note", action="append", default=[], help="Add a table footnote (repeatable)")
    parser.add_argument(
        "--auto-highlight",
        choices=["none", "max", "min", "header-arrow"],
        default="none",
        help="Auto bold best & underline second-best values per numeric column",
    )

    args = parser.parse_args(argv)

    try:
        if args.file:
            raw_text = Path(args.file).read_text(encoding="utf-8-sig")
            in_type = args.input_type
            if in_type == "auto":
                ext = Path(args.file).suffix.lower()
                in_type = {".json": "json", ".md": "markdown", ".csv": "csv", ".tsv": "tsv", ".tex": "latex"}.get(ext, "auto")
        else:
            raw_text = sys.stdin.read()
            in_type = args.input_type

        if not raw_text.strip():
            print("[ERROR] Empty input.", file=sys.stderr)
            return 1

        model = detect_and_parse(raw_text, input_type=in_type)
        if args.caption:
            model.caption = args.caption
        if args.caption_en:
            model.caption_en = args.caption_en
        if args.note:
            model.notes.extend(args.note)
        if args.auto_highlight != "none":
            apply_auto_highlight(model, args.auto_highlight)

        cfg = TableStyleConfig()
        if args.journal:
            preset = load_journal_preset(args.journal)
            apply_journal_preset(cfg, preset, span=args.span)
        if args.size:
            cfg.font_size_pt = parse_font_size(args.size)
            _sync_derived_font_sizes(cfg)
        if args.font_en:
            cfg.font_en = args.font_en
        if args.font_zh:
            cfg.font_zh = args.font_zh

        if args.format == "docx":
            if args.clipboard:
                print(
                    "[WARN] --clipboard is ignored for --format docx; use --format html --clipboard or --format latex --clipboard.",
                    file=sys.stderr,
                )
            elements = build_table_elements(model, cfg)
            new_tbl_cnt = sum(1 for el in elements if el.tag == _w("tbl"))
            if args.append:
                target = Path(args.append)
                bak = append_to_existing_docx(elements, target)
                report = verify_docx(target, new_table_count=new_tbl_cnt)
                report["output"] = str(target.resolve())
                report["backup"] = str(bak.resolve())
            else:
                out_path = Path(args.output) if args.output else Path("table_output.docx")
                write_new_docx(elements, out_path, cfg=cfg)
                report = verify_docx(out_path)
                report["output"] = str(out_path.resolve())
            if cfg.journal_id:
                report["journal_preset"] = cfg.journal_id
            print(json.dumps(report, ensure_ascii=False, indent=2))
            return 0 if report["status"] == "PASS" else 1

        rendered = render_html(model, cfg) if args.format == "html" else render_latex(model)
        if args.output:
            Path(args.output).write_text(rendered, encoding="utf-8")
        if args.clipboard:
            ok = copy_to_clipboard(rendered, is_html=(args.format == "html"))
            if not ok:
                print("[WARN] Clipboard copy unavailable on this environment.", file=sys.stderr)
        if not args.output:
            print(rendered)
        return 0
    except (KeyError, ValueError, FileNotFoundError, json.JSONDecodeError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
