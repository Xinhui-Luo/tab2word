# tab2word

**English** | [简体中文](./README.md)

> **Zero-dependency** academic three-line table converter for Microsoft Word / WPS (`.docx`), HTML clipboard, and LaTeX `booktabs` — powered by pure Python 3.9+ standard library OOXML generation and native [journal-presets](https://github.com/Xinhui-Luo/journal-presets) integration.

## Highlights

- **Zero external dependencies**: Pure Python 3.9+ stdlib (`zipfile` + `xml.etree.ElementTree`) — no Pandoc, no `python-docx`.
- **Publication-grade three-line defaults**: 1.5pt top/bottom rules, 0.5pt header mid-rule, zero vertical borders, Times New Roman + SimSun (`宋体`), repeating header rows (`w:tblHeader`), non-splitting rows (`w:cantSplit`), and dynamic A4/Letter page margins so wide tables never overflow.
- **Multi-format inputs & exports**: Structured JSON (with `colspan`/`rowspan` and multiline `\n` breaks), Markdown pipe tables, CSV/TSV, LaTeX `booktabs`/`tabular`/`tabularx`/`longtable`, paper extraction by table number (`extract_paper_tab.py`), plus reverse export to `--format latex` and rich `--format html --clipboard`.
- **Auto-highlight**: `--auto-highlight header-arrow` automatically bolds the best and underlines the second-best value per numeric column based on `↑` / `↓` header indicators (including multi-level headers and scientific notation).
- **Journal preset integration**: `--journal ieee-tro`, `--journal aiaa-jgcd`, `--journal hkxb-cn`, `--journal aas-cn`, etc. with `--span single|double`. Automatically discovers sibling or agent-skill `journal-presets` repos or `JOURNAL_PRESETS_DIR`.
- **Safe append & verification gate**: `--append paper.docx` preserves the original `.docx.bak` backup and namespaces untouched, and runs an OOXML self-check (`"status": "PASS"`, `three_line_ok`, `header_repeat_ok`, `fonts_ok`, `leaked_latex == []`).

## Quick Start

```bash
git clone https://github.com/Xinhui-Luo/tab2word.git
cd tab2word

# 1. Markdown / CSV / LaTeX / JSON -> native Word three-line table (.docx)
python3 scripts/tab2word.py --file table.md --auto-highlight header-arrow -o out.docx

# 2. Apply target journal preset (single or double column width)
python3 scripts/tab2word.py --file table.tex --journal ieee-tro --span double -o tro_table.docx
python3 scripts/tab2word.py --file table.json --journal hkxb-cn --span single -o hkxb_table.docx

# 3. Losslessly append to an existing manuscript (creates paper.docx.bak once)
python3 scripts/tab2word.py --file table.csv --append paper.docx

# 4. Export LaTeX booktabs or copy rich HTML directly to the clipboard
python3 scripts/tab2word.py --file table.csv --format latex
python3 scripts/tab2word.py --file table.md --format html --clipboard

# 5. Extract target tables by number from .tex / .md / .pdf papers
python3 scripts/extract_paper_tab.py paper.tex --tab "1, 3-4"
```

## Use as an AI Agent Skill

Clone or symlink `tab2word` (and optionally [journal-presets](https://github.com/Xinhui-Luo/journal-presets)) into your agent's skills directory (Claude Code `~/.claude/skills/`, Codex `~/.codex/skills/`, Antigravity `~/.gemini/config/skills/`, Mira `~/.mirasim/skills/`, or `~/.agents/skills/`):

```bash
git clone https://github.com/Xinhui-Luo/tab2word.git ~/.claude/skills/tab2word
git clone https://github.com/Xinhui-Luo/journal-presets.git ~/.claude/skills/journal-presets

# Or point to an existing local checkout via environment variable:
export JOURNAL_PRESETS_DIR=/path/to/journal-presets
```

Then simply prompt your agent:
- *"Convert Table 2 from this screenshot into a Word three-line table."*
- *"Format this experiment CSV using the `IEEE T-RO` double-column preset, bolding the best and underlining the second-best per metric."*
- *"Extract Table 1 and Table 3 from `paper.tex` and append them to `thesis.docx`."*

## Research Skill Suite

| Repository | Purpose | Status |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | Literature discovery, attribution-audited deep reading, and Obsidian research vault | ✅ Open Source |
| [eq2word](https://github.com/Xinhui-Luo/eq2word) | Paper equations (screenshots / text / PDF) → native Word OMML | ✅ Open Source |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | Machine-readable formatting presets for 27 Control/Robotics/Aerospace journals | ✅ Open Source |
| **tab2word** (this repo) | Zero-dependency academic three-line table converter for Word/WPS (`.docx`) | ✅ Open Source |
| [cite-guard](https://github.com/Xinhui-Luo/cite-guard) | Academic reference verification against Crossref/OpenAlex/arXiv, metadata enrichment & GB/T 7714 / journal / `.docx` export | ✅ Open Source |

## License

[MIT](./LICENSE)
