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
import io
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import zipfile
from dataclasses import dataclass, field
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
        "layout": {"single_column_width_mm": 150.0, "double_column_width_mm": 150.0},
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
        "layout": {"single_column_width_mm": 88.9, "double_column_width_mm": 181.8},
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
        "layout": {"single_column_width_mm": 88.9, "double_column_width_mm": 181.8},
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
        "layout": {"single_column_width_mm": 84.0, "double_column_width_mm": 175.0},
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
        "layout": {"single_column_width_mm": 80.0, "double_column_width_mm": 170.0},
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
    candidates = []
    if env_dir:
        candidates.append(Path(env_dir))
    candidates.extend(
        [
            REPO_ROOT.parent / "journal-presets",
            REPO_ROOT / "journal-presets",
            Path.home() / "journal-presets",
        ]
    )
    for c in candidates:
        if (c / "scripts" / "resolve_preset.py").is_file():
            return c
    return None


def load_journal_preset(query: str) -> dict[str, Any]:
    jp_repo = find_journal_presets_repo()
    if jp_repo is not None:
        sys.path.insert(0, str(jp_repo / "scripts"))
        try:
            import resolve_preset  # type: ignore

            return resolve_preset.find_preset(query)
        finally:
            if str(jp_repo / "scripts") in sys.path:
                sys.path.remove(str(jp_repo / "scripts"))

    q = query.strip().lower()
    if q in BUILTIN_JOURNAL_PRESETS:
        return BUILTIN_JOURNAL_PRESETS[q]
    for p in BUILTIN_JOURNAL_PRESETS.values():
        if p["short_name"].lower() == q:
            return p
    raise KeyError(
        f"Journal preset '{query}' not found in built-in presets, and local journal-presets repo was not detected."
    )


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
    if span == "single" and lay.get("single_column_width_mm"):
        cfg.width_mm = float(lay["single_column_width_mm"])
    elif lay.get("double_column_width_mm"):
        cfg.width_mm = float(lay["double_column_width_mm"])
    return cfg


# ---------------------------------------------------------------------------
# Text normalization & LaTeX inline cleanup
# ---------------------------------------------------------------------------

LATEX_SYMBOL_MAP = [
    (r"\\pm\b", "±"),
    (r"\\mp\b", "∓"),
    (r"\\times\b", "×"),
    (r"\\cdot\b", "·"),
    (r"\\uparrow\b", "↑"),
    (r"\\downarrow\b", "↓"),
    (r"\\leq\b|\\le\b", "≤"),
    (r"\\geq\b|\\ge\b", "≥"),
    (r"\\neq\b|\\ne\b", "≠"),
    (r"\\approx\b", "≈"),
    (r"\\infty\b", "∞"),
    (r"\\degree\b|\^\{\\circ\}|\^\\circ", "°"),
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
    (r"\\%", "%"),
    (r"\\_", "_"),
    (r"\\&", "&"),
]


def clean_latex_inline(text: str) -> str:
    """Convert common LaTeX cell formatting/symbols into clean markdown-like rich text."""
    s = text.strip()
    # Unwrap $...$
    s = re.sub(r"\$([^$]+)\$", r"\1", s)
    # \textbf{...} / \mathbf{...} -> **...**
    s = re.sub(r"\\(?:textbf|mathbf|bm)\{([^{}]+)\}", r"**\1**", s)
    # \underline{...} -> __...__
    s = re.sub(r"\\underline\{([^{}]+)\}", r"__\1__", s)
    # \textit{...} / \emph{...} -> *...*
    s = re.sub(r"\\(?:textit|emph)\{([^{}]+)\}", r"*\1*", s)
    # \mathrm{...} / \text{...} -> plain
    s = re.sub(r"\\(?:mathrm|text|operatorname)\{([^{}]+)\}", r"\1", s)
    # Superscripts & subscripts: ^{...} -> ^...^, _{...} -> ~...~
    s = re.sub(r"\^\{([^{}]+)\}", r"^\1^", s)
    s = re.sub(r"_\{([^{}]+)\}", r"~\1~", s)
    # Apply symbol replacements
    for pat, repl in LATEX_SYMBOL_MAP:
        s = re.sub(pat, repl, s)
    # Clean residual braces & extra spaces
    s = re.sub(r"\\[,;!]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


# ---------------------------------------------------------------------------
# Input parsers: JSON, Markdown, CSV/TSV, LaTeX tabular
# ---------------------------------------------------------------------------


def _normalize_cell(raw: Any) -> CellSpec:
    if isinstance(raw, CellSpec):
        return raw
    if isinstance(raw, dict):
        return CellSpec(
            text=str(raw.get("text", "")),
            colspan=max(1, int(raw.get("colspan", 1))),
            rowspan=max(1, int(raw.get("rowspan", 1))),
            align=str(raw.get("align", "")).lower(),
            bold=bool(raw.get("bold", False)),
            underline=bool(raw.get("underline", False)),
            bottom_rule=bool(raw.get("bottom_rule", False)),
        )
    return CellSpec(text=str(raw))


def _compute_num_cols(headers: list[list[CellSpec]], rows: list[list[CellSpec]]) -> int:
    max_cols = 0
    for r in headers + rows:
        width = sum(c.colspan for c in r)
        if width > max_cols:
            max_cols = width
    return max_cols


def _pad_and_finalize(model: TableModel) -> TableModel:
    num_cols = _compute_num_cols(model.headers, model.rows)
    model.num_cols = num_cols

    # Default alignments: first column left, remaining columns center
    if len(model.alignments) < num_cols:
        default_aligns = ["left"] + ["center"] * max(0, num_cols - 1)
        model.alignments = model.alignments + default_aligns[len(model.alignments) :]
    model.alignments = model.alignments[:num_cols]

    # Mark bottom_rule on the last header row cells & any multi-level spanned header cells
    if model.headers:
        for r_idx, hrow in enumerate(model.headers):
            is_last_header = r_idx == len(model.headers) - 1
            for cell in hrow:
                if is_last_header or cell.colspan > 1:
                    cell.bottom_rule = True

    return model


def parse_json_table(text: str) -> TableModel:
    data = json.loads(text)
    raw_headers = data.get("headers", [])
    if raw_headers and not isinstance(raw_headers[0], list):
        raw_headers = [raw_headers]
    headers = [[_normalize_cell(c) for c in row] for row in raw_headers]
    rows = [[_normalize_cell(c) for c in row] for row in data.get("rows", [])]
    alignments = [str(a).lower() for a in data.get("alignments", [])]
    notes = data.get("notes", [])
    if isinstance(notes, str):
        notes = [notes] if notes.strip() else []
    return _pad_and_finalize(
        TableModel(
            headers=headers,
            rows=rows,
            alignments=alignments,
            caption=str(data.get("caption", "")),
            caption_en=str(data.get("caption_en", "")),
            notes=[str(n) for n in notes],
        )
    )


def parse_markdown_table(text: str) -> TableModel:
    lines = [ln.strip() for ln in text.strip().splitlines() if ln.strip()]
    caption = ""
    notes: list[str] = []
    table_lines: list[str] = []
    for ln in lines:
        if "|" in ln:
            table_lines.append(ln)
        elif not table_lines and not caption:
            caption = ln.lstrip("#").strip()
        elif table_lines:
            notes.append(ln)

    if len(table_lines) < 2:
        raise ValueError("Markdown table must contain at least a header row and separator row.")

    def split_md_row(line: str) -> list[str]:
        s = line.strip()
        if s.startswith("|"):
            s = s[1:]
        if s.endswith("|"):
            s = s[:-1]
        return [c.strip() for c in re.split(r"(?<!\\)\|", s)]

    sep_idx = -1
    alignments: list[str] = []
    for idx, ln in enumerate(table_lines):
        cells = split_md_row(ln)
        if cells and all(re.match(r"^:?-{2,}:?$", c.replace(" ", "")) for c in cells):
            sep_idx = idx
            for c in cells:
                c = c.replace(" ", "")
                if c.startswith(":") and c.endswith(":"):
                    alignments.append("center")
                elif c.endswith(":"):
                    alignments.append("right")
                elif c.startswith(":"):
                    alignments.append("left")
                else:
                    alignments.append("")
            break

    if sep_idx == -1:
        raise ValueError("Markdown table separator row (---) not found.")

    headers = [[CellSpec(text=clean_latex_inline(c)) for c in split_md_row(ln)] for ln in table_lines[:sep_idx]]
    rows = [[CellSpec(text=clean_latex_inline(c)) for c in split_md_row(ln)] for ln in table_lines[sep_idx + 1 :]]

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


def parse_latex_table(text: str) -> TableModel:
    # Remove LaTeX comments
    cleaned_lines = [re.sub(r"(?<!\\)%.*$", "", ln) for ln in text.splitlines()]
    src = "\n".join(cleaned_lines)

    caption = ""
    cap_m = re.search(r"\\caption\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}", src)
    if cap_m:
        caption = clean_latex_inline(cap_m.group(1))

    # Extract tabular body
    tab_m = re.search(
        r"\\begin\{tabular\*?\}[\s\S]*?\{([^}]*)\}([\s\S]*?)\\end\{tabular\*?\}",
        src,
    )
    alignments: list[str] = []
    if tab_m:
        col_spec = tab_m.group(1)
        body = tab_m.group(2)
        for ch in col_spec:
            if ch == "l":
                alignments.append("left")
            elif ch == "c":
                alignments.append("center")
            elif ch == "r":
                alignments.append("right")
    else:
        body = src

    # Split rows by \\
    raw_rows = re.split(r"\\\\(?:\s*\[[^\]]*\])?", body)
    headers: list[list[CellSpec]] = []
    rows: list[list[CellSpec]] = []
    seen_midrule = False

    for raw_row in raw_rows:
        r = raw_row.strip()
        if not r:
            continue
        has_midrule_before = bool(re.search(r"\\midrule\b|\\hline\b", r))
        # Check if midrule is at start (separating header from body)
        if re.match(r"^(?:\\midrule|\\hline)\b", r) and headers:
            seen_midrule = True
        # Strip rule commands
        r_clean = re.sub(
            r"\\(?:toprule|midrule|bottomrule|hline|cline\{[^}]*\}|cmidrule(?:\([^)]*\))?\{[^}]*\})",
            "",
            r,
        ).strip()
        if not r_clean:
            if has_midrule_before and headers:
                seen_midrule = True
            continue

        cells_raw = _split_latex_row(r_clean)
        row_cells: list[CellSpec] = []
        for c_str in cells_raw:
            colspan = 1
            rowspan = 1
            align = ""
            content = c_str.strip()

            mc = re.match(r"^\\multicolumn\{(\d+)\}\{([^}]*)\}\{([\s\S]*)\}$", content)
            if mc:
                colspan = int(mc.group(1))
                spec = mc.group(2)
                if "l" in spec:
                    align = "left"
                elif "r" in spec:
                    align = "right"
                elif "c" in spec:
                    align = "center"
                content = mc.group(3).strip()

            mr = re.match(r"^\\multirow\{(\d+)\}\{[^}]*\}\{([\s\S]*)\}$", content)
            if mr:
                rowspan = int(mr.group(1))
                content = mr.group(2).strip()

            row_cells.append(
                CellSpec(
                    text=clean_latex_inline(content),
                    colspan=colspan,
                    rowspan=rowspan,
                    align=align,
                )
            )

        if not seen_midrule:
            headers.append(row_cells)
            # If no explicit \midrule was seen yet and first row has no colspan, wait for next row to confirm
        else:
            rows.append(row_cells)

    # If the LaTeX had no \midrule, treat first row as header and rest as data
    if not rows and len(headers) >= 2:
        rows = headers[1:]
        headers = [headers[0]]

    return _pad_and_finalize(TableModel(headers=headers, rows=rows, alignments=alignments, caption=caption))


def detect_and_parse(text: str, input_type: str = "auto") -> TableModel:
    s = text.strip()
    if input_type == "json" or (input_type == "auto" and s.startswith("{")):
        return parse_json_table(s)
    if input_type == "latex" or (
        input_type == "auto" and ("\\begin{tabular" in s or "\\toprule" in s or "\\midrule" in s)
    ):
        return parse_latex_table(s)
    if input_type == "markdown" or (input_type == "auto" and "|" in s and re.search(r"\|?\s*:?-{2,}:?\s*\|", s)):
        return parse_markdown_table(s)
    if input_type in ("csv", "tsv", "auto"):
        delim = "\t" if input_type == "tsv" else ("," if input_type == "csv" else None)
        return parse_delimited_table(s, delimiter=delim)
    raise ValueError(f"Unsupported input_type: {input_type}")


# ---------------------------------------------------------------------------
# Auto-highlight best (bold) & second-best (underline) numeric values
# ---------------------------------------------------------------------------


def _extract_leading_float(text: str) -> float | None:
    plain = re.sub(r"\*\*|__|\*|\^[^^]+\^|~[^~]+~", "", text).strip()
    m = re.match(r"^([+-]?\d+(?:\.\d+)?)", plain)
    if not m:
        return None
    try:
        return float(m.group(1))
    except ValueError:
        return None


def apply_auto_highlight(model: TableModel, mode: str) -> None:
    """mode: 'max', 'min', or 'header-arrow' (detect ↑ / ↓ in header)."""
    if not model.rows or not model.headers:
        return
    last_header = model.headers[-1]
    for col_idx in range(1, model.num_cols):
        col_mode = mode
        if mode == "header-arrow":
            h_text = last_header[col_idx].text if col_idx < len(last_header) else ""
            if "↑" in h_text:
                col_mode = "max"
            elif "↓" in h_text:
                col_mode = "min"
            else:
                continue

        scored: list[tuple[float, CellSpec]] = []
        for row in model.rows:
            if col_idx < len(row):
                val = _extract_leading_float(row[col_idx].text)
                if val is not None:
                    scored.append((val, row[col_idx]))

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
    r"(\*\*[^*]+\*\*|__[^_]+__|\*[^*]+\*|\^[^^]+\^|~[^~]+~)"
)


def tokenize_inline(text: str) -> list[dict[str, Any]]:
    tokens: list[dict[str, Any]] = []
    pos = 0
    for m in INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            tokens.append({"text": text[pos : m.start()]})
        tok = m.group(0)
        if tok.startswith("**") and tok.endswith("**"):
            tokens.append({"text": tok[2:-2], "bold": True})
        elif tok.startswith("__") and tok.endswith("__"):
            tokens.append({"text": tok[2:-2], "underline": True})
        elif tok.startswith("*") and tok.endswith("*"):
            tokens.append({"text": tok[1:-1], "italic": True})
        elif tok.startswith("^") and tok.endswith("^"):
            tokens.append({"text": tok[1:-1], "vert": "superscript"})
        elif tok.startswith("~") and tok.endswith("~"):
            tokens.append({"text": tok[1:-1], "vert": "subscript"})
        pos = m.end()
    if pos < len(text):
        tokens.append({"text": text[pos:]})
    return tokens or [{"text": ""}]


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

    sz = _pt_to_half_pt(size_pt)
    ET.SubElement(rpr, _w("sz")).set(_w("val"), sz)
    ET.SubElement(rpr, _w("szCs")).set(_w("val"), sz)
    if bold:
        ET.SubElement(rpr, _w("b"))
        ET.SubElement(rpr, _w("bCs"))
    if italic:
        ET.SubElement(rpr, _w("i"))
        ET.SubElement(rpr, _w("iCs"))
    if underline:
        ET.SubElement(rpr, _w("u")).set(_w("val"), "single")
    if vert in ("superscript", "subscript"):
        ET.SubElement(rpr, _w("vertAlign")).set(_w("val"), vert)

    t = ET.SubElement(r, _w("t"))
    t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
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
    if keep_next:
        ET.SubElement(ppr, _w("keepNext"))
    jc = ET.SubElement(ppr, _w("jc"))
    jc.set(_w("val"), align if align in ("left", "center", "right") else "center")
    spacing = ET.SubElement(ppr, _w("spacing"))
    spacing.set(_w("before"), str(space_before))
    spacing.set(_w("after"), str(space_after))
    spacing.set(_w("line"), "240")
    spacing.set(_w("lineRule"), "auto")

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


def _expand_grid(rows: list[list[CellSpec]], num_cols: int) -> list[list[dict[str, Any]]]:
    """Expand colspan/rowspan into a rectangular grid with OOXML vMerge markers."""
    grid: list[list[dict[str, Any] | None]] = [[None] * num_cols for _ in range(len(rows))]
    for r_idx, row in enumerate(rows):
        c_idx = 0
        for cell in row:
            while c_idx < num_cols and grid[r_idx][c_idx] is not None:
                c_idx += 1
            if c_idx >= num_cols:
                break
            colspan = min(cell.colspan, num_cols - c_idx)
            rowspan = min(cell.rowspan, len(rows) - r_idx)
            for dr in range(rowspan):
                entry = {
                    "cell": cell if dr == 0 else CellSpec(text="", bottom_rule=cell.bottom_rule if dr == rowspan - 1 else False),
                    "colspan": colspan,
                    "vmerge": "restart" if (rowspan > 1 and dr == 0) else ("continue" if rowspan > 1 else ""),
                }
                grid[r_idx + dr][c_idx] = entry
                for dc in range(1, colspan):
                    grid[r_idx + dr][c_idx + dc] = {"covered": True}
            c_idx += colspan

    # Fill any unpopulated slots with empty cells
    final_rows: list[list[dict[str, Any]]] = []
    for r in grid:
        out_row: list[dict[str, Any]] = []
        for slot in r:
            if slot is None:
                out_row.append({"cell": CellSpec(text=""), "colspan": 1, "vmerge": ""})
            elif not slot.get("covered"):
                out_row.append(slot)
        final_rows.append(out_row)
    return final_rows


def build_table_elements(model: TableModel, cfg: TableStyleConfig) -> list[ET.Element]:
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

    # Three-line borders: top & bottom solid, all vertical & internal horizontal = none
    borders = ET.SubElement(tbl_pr, _w("tblBorders"))
    top_bottom_sz = _pt_to_eighth_pt(cfg.top_bottom_rule_pt)
    for side in ("top", "bottom"):
        b = ET.SubElement(borders, _w(side))
        b.set(_w("val"), "single")
        b.set(_w("sz"), top_bottom_sz)
        b.set(_w("space"), "0")
        b.set(_w("color"), "000000")
    for side in ("left", "right", "insideH", "insideV"):
        b = ET.SubElement(borders, _w(side))
        b.set(_w("val"), "none")

    # Comfortable academic cell padding
    cell_mar = ET.SubElement(tbl_pr, _w("tblCellMar"))
    for side, val in (("top", "40"), ("bottom", "40"), ("left", "80"), ("right", "80")):
        m = ET.SubElement(cell_mar, _w(side))
        m.set(_w("w"), val)
        m.set(_w("type"), "dxa")

    # Table grid columns
    tbl_grid = ET.SubElement(tbl, _w("tblGrid"))
    col_w = int(round(int(_mm_to_twips(cfg.width_mm)) / max(1, model.num_cols)))
    for _ in range(model.num_cols):
        ET.SubElement(tbl_grid, _w("gridCol")).set(_w("w"), str(col_w))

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
                tc_w.set(_w("w"), str(col_w * colspan))
                tc_w.set(_w("type"), "dxa")

                if colspan > 1:
                    ET.SubElement(tc_pr, _w("gridSpan")).set(_w("val"), str(colspan))
                if vmerge == "restart":
                    ET.SubElement(tc_pr, _w("vMerge")).set(_w("val"), "restart")
                elif vmerge == "continue":
                    ET.SubElement(tc_pr, _w("vMerge"))

                ET.SubElement(tc_pr, _w("vAlign")).set(_w("val"), "center")

                if cell.bottom_rule:
                    tc_borders = ET.SubElement(tc_pr, _w("tcBorders"))
                    bot = ET.SubElement(tc_borders, _w("bottom"))
                    bot.set(_w("val"), "single")
                    bot.set(_w("sz"), mid_sz)
                    bot.set(_w("space"), "0")
                    bot.set(_w("color"), "000000")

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

    append_rows(_expand_grid(model.headers, model.num_cols), is_header=True)
    append_rows(_expand_grid(model.rows, model.num_cols), is_header=False)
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


def write_new_docx(elements: list[ET.Element], out_path: Path) -> None:
    doc = ET.Element(_w("document"))
    body = ET.SubElement(doc, _w("body"))
    for el in elements:
        body.append(el)
    # Trailing empty paragraph for smooth editing in Word/WPS
    body.append(ET.Element(_w("p")))
    sect_pr = ET.SubElement(body, _w("sectPr"))
    pg_sz = ET.SubElement(sect_pr, _w("pgSz"))
    pg_sz.set(_w("w"), "11906")  # A4 width
    pg_sz.set(_w("h"), "16838")  # A4 height
    pg_mar = ET.SubElement(sect_pr, _w("pgMar"))
    for side, val in (("top", "1440"), ("right", "1440"), ("bottom", "1440"), ("left", "1440")):
        pg_mar.set(_w(side), val)

    xml_bytes = ET.tostring(doc, encoding="utf-8", xml_declaration=True)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", CONTENT_TYPES_XML)
        zf.writestr("_rels/.rels", RELS_XML)
        zf.writestr("word/document.xml", xml_bytes)


def append_to_existing_docx(elements: list[ET.Element], target_path: Path) -> Path:
    if not target_path.is_file():
        raise FileNotFoundError(f"Target .docx not found: {target_path}")
    backup_path = target_path.with_suffix(target_path.suffix + ".bak")
    shutil.copy2(target_path, backup_path)

    with zipfile.ZipFile(target_path, "r") as zin:
        items = {name: zin.read(name) for name in zin.namelist()}

    root = ET.fromstring(items["word/document.xml"])
    body = root.find(_w("body"))
    if body is None:
        raise ValueError("Invalid .docx: missing w:body element.")

    sect_pr = body.find(_w("sectPr"))
    insert_idx = list(body).index(sect_pr) if sect_pr is not None else len(list(body))
    for offset, el in enumerate(elements):
        body.insert(insert_idx + offset, el)
    body.insert(insert_idx + len(elements), ET.Element(_w("p")))

    items["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(target_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, content in items.items():
            zout.writestr(name, content)
    return backup_path


# ---------------------------------------------------------------------------
# HTML (clipboard-ready for Word/WPS) & LaTeX booktabs exporters
# ---------------------------------------------------------------------------


def _render_html_inline(text: str) -> str:
    parts: list[str] = []
    for tok in tokenize_inline(text):
        escaped = html.escape(tok["text"])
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
        out.append(f"<p style=\"text-align:center; font-weight:bold; margin:4pt 0;\">{_render_html_inline(model.caption)}</p>")
    if model.caption_en and cfg.caption_position == "top":
        out.append(f"<p style=\"text-align:center; font-weight:bold; margin:2pt 0 4pt 0;\">{_render_html_inline(model.caption_en)}</p>")

    out.append(
        f"<table style=\"border-collapse:collapse; width:100%; font-family:{font_css}; font-size:{cfg.font_size_pt}pt; "
        f"border-top:{cfg.top_bottom_rule_pt}pt solid #000; border-bottom:{cfg.top_bottom_rule_pt}pt solid #000;\">"
    )
    out.append("<thead>")
    for hrow in model.headers:
        out.append("<tr>")
        for cell in hrow:
            attrs = []
            if cell.colspan > 1:
                attrs.append(f'colspan="{cell.colspan}"')
            if cell.rowspan > 1:
                attrs.append(f'rowspan="{cell.rowspan}"')
            border_b = f"border-bottom:{cfg.mid_rule_pt}pt solid #000;" if cell.bottom_rule else ""
            weight = "font-weight:bold;" if cfg.header_bold else ""
            style = f"text-align:{cell.align or 'center'}; padding:3pt 6pt; {weight} {border_b}"
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            out.append(f"<th{attr_str} style=\"{style}\">{_render_html_inline(cell.text)}</th>")
        out.append("</tr>")
    out.append("</thead><tbody>")
    for r in model.rows:
        out.append("<tr>")
        for idx, cell in enumerate(r):
            attrs = []
            if cell.colspan > 1:
                attrs.append(f'colspan="{cell.colspan}"')
            if cell.rowspan > 1:
                attrs.append(f'rowspan="{cell.rowspan}"')
            align = cell.align or (model.alignments[idx] if idx < len(model.alignments) else "center")
            dec = ""
            if cell.bold:
                dec += "font-weight:bold;"
            if cell.underline:
                dec += "text-decoration:underline;"
            style = f"text-align:{align}; padding:3pt 6pt; {dec}"
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            out.append(f"<td{attr_str} style=\"{style}\">{_render_html_inline(cell.text)}</td>")
        out.append("</tr>")
    out.append("</tbody></table>")
    for note in model.notes:
        out.append(f"<p style=\"text-align:left; font-size:{cfg.note_size_pt}pt; margin:4pt 0;\">{_render_html_inline(note)}</p>")
    out.append("</div>")
    return "\n".join(out)


def _render_latex_cell(cell: CellSpec) -> str:
    txt = cell.text
    txt = re.sub(r"\*\*([^*]+)\*\*", r"\\textbf{\1}", txt)
    txt = re.sub(r"__([^_]+)__", r"\\underline{\1}", txt)
    txt = txt.replace("%", "\\%").replace("±", "$\\pm$").replace("↑", "$\\uparrow$").replace("↓", "$\\downarrow$")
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
    col_spec = "".join((a[0] if a in ("left", "center", "right") else "c") for a in model.alignments)
    lines = ["\\begin{table}[htbp]", "\\centering"]
    if model.caption:
        lines.append(f"\\caption{{{model.caption}}}")
    lines.append(f"\\begin{{tabular}}{{{col_spec}}}")
    lines.append("\\toprule")
    for r_idx, hrow in enumerate(model.headers):
        lines.append(" & ".join(_render_latex_cell(c) for c in hrow) + " \\\\")
        if r_idx < len(model.headers) - 1:
            # Emit cmidrule for spanned headers
            col = 1
            rules = []
            for c in hrow:
                if c.colspan > 1:
                    rules.append(f"\\cmidrule(lr){{{col}-{col + c.colspan - 1}}}")
                col += c.colspan
            if rules:
                lines.append(" ".join(rules))
    lines.append("\\midrule")
    for r in model.rows:
        lines.append(" & ".join(_render_latex_cell(c) for c in r) + " \\\\")
    lines.append("\\bottomrule")
    lines.append("\\end{tabular}")
    lines.append("\\end{table}")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Verification gate ([PASS] / [FAIL]) & clipboard helper
# ---------------------------------------------------------------------------

LEAKED_LATEX_RE = re.compile(
    r"\\(?:textbf|underline|multicolumn|multirow|toprule|midrule|bottomrule|pm|uparrow|downarrow|times|mathrm)\b"
)


def verify_docx(path: Path) -> dict[str, Any]:
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))

    tables = root.findall(f".//{_w('tbl')}")
    texts = [t.text or "" for t in root.findall(f".//{_w('t')}")]
    leaked = sorted({m.group(0) for txt in texts for m in LEAKED_LATEX_RE.finditer(txt)})

    three_line_ok = False
    header_repeat_ok = False
    fonts_ok = False

    if tables:
        tbl = tables[-1]
        borders = tbl.find(f"{_w('tblPr')}/{_w('tblBorders')}")
        if borders is not None:
            top = borders.find(_w("top"))
            bot = borders.find(_w("bottom"))
            left = borders.find(_w("left"))
            right = borders.find(_w("right"))
            inside_v = borders.find(_w("insideV"))
            three_line_ok = (
                top is not None
                and top.get(_w("val")) == "single"
                and bot is not None
                and bot.get(_w("val")) == "single"
                and (left is None or left.get(_w("val")) == "none")
                and (right is None or right.get(_w("val")) == "none")
                and (inside_v is None or inside_v.get(_w("val")) == "none")
            )
        header_repeat_ok = tbl.find(f".//{_w('tblHeader')}") is not None
        rfonts = tbl.findall(f".//{_w('rFonts')}")
        fonts_ok = any(rf.get(_w("ascii")) and rf.get(_w("eastAsia")) for rf in rfonts)

    passed = bool(tables) and three_line_ok and header_repeat_ok and fonts_ok and not leaked
    return {
        "status": "PASS" if passed else "FAIL",
        "table_count": len(tables),
        "three_line_ok": three_line_ok,
        "header_repeat_ok": header_repeat_ok,
        "fonts_ok": fonts_ok,
        "leaked_latex": leaked,
    }


def copy_to_clipboard(text: str) -> bool:
    os_name = platform.system()
    try:
        if os_name == "Darwin":
            subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True)
            return True
        if os_name == "Windows":
            subprocess.run(
                ["powershell", "-NoProfile", "-Command", "[Console]::InputEncoding=[Text.Encoding]::UTF8; Set-Clipboard -Value ([Console]::In.ReadToEnd())"],
                input=text.encode("utf-8"),
                check=True,
            )
            return True
        for cmd in (["wl-copy"], ["xclip", "-selection", "clipboard"], ["xsel", "--clipboard", "--input"]):
            if shutil.which(cmd[0]):
                subprocess.run(cmd, input=text.encode("utf-8"), check=True)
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

    if args.file:
        raw_text = Path(args.file).read_text(encoding="utf-8")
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
    if args.font_en:
        cfg.font_en = args.font_en
    if args.font_zh:
        cfg.font_zh = args.font_zh

    if args.format == "docx":
        elements = build_table_elements(model, cfg)
        if args.append:
            target = Path(args.append)
            bak = append_to_existing_docx(elements, target)
            report = verify_docx(target)
            report["output"] = str(target.resolve())
            report["backup"] = str(bak.resolve())
        else:
            out_path = Path(args.output) if args.output else Path("table_output.docx")
            write_new_docx(elements, out_path)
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
        ok = copy_to_clipboard(rendered)
        if not ok:
            print("[WARN] Clipboard copy unavailable on this environment.", file=sys.stderr)
    if not args.output:
        print(rendered)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
