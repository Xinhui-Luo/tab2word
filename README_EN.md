# tab2word

**English** | [简体中文](./README.md)

> **Zero-dependency** academic three-line table converter for Microsoft Word / WPS (`.docx`), HTML clipboard, and LaTeX `booktabs` — powered by pure Python 3 standard library OOXML generation and native [journal-presets](https://github.com/Xinhui-Luo/journal-presets) integration.

## Highlights

- **Zero external dependencies**: Pure Python 3 stdlib (`zipfile` + `xml.etree.ElementTree`) — no Pandoc, no `python-docx`.
- **Publication-grade three-line defaults**: 1.5pt top/bottom rules, 0.5pt header mid-rule, zero vertical borders, Times New Roman + SimSun (`宋体`), repeating header rows (`w:tblHeader`), non-splitting rows (`w:cantSplit`).
- **Multi-format inputs**: Structured JSON (with `colspan`/`rowspan`), Markdown pipe tables, CSV/TSV, LaTeX `booktabs`/`tabular`, and paper extraction by table number (`extract_paper_tab.py`).
- **Auto-highlight**: `--auto-highlight header-arrow` automatically bolds the best and underlines the second-best value per numeric column based on `↑` / `↓` header indicators.
- **Journal preset integration**: `--journal ieee-tro`, `--journal aiaa-jgcd`, `--journal hkxb-cn`, etc.
- **Safe append & verification gate**: `--append paper.docx` creates `.docx.bak` automatically and runs an OOXML self-check (`[PASS]` / `leaked_latex == []`).

## Quick Start

```bash
git clone https://github.com/Xinhui-Luo/tab2word.git
cd tab2word

python3 scripts/tab2word.py --file table.md --auto-highlight header-arrow -o out.docx
python3 scripts/tab2word.py --file table.tex --journal ieee-tro -o tro_table.docx
python3 scripts/tab2word.py --file table.csv --append paper.docx
```

## Research Skill Suite

| Repository | Purpose | Status |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | Literature discovery, attribution-audited deep reading, and Obsidian research vault | ✅ Open Source |
| [eq2word](https://github.com/Xinhui-Luo/eq2word) | Paper equations (screenshots / text / PDF) → native Word OMML | ✅ Open Source |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | Machine-readable formatting presets for 27 Control/Robotics/Aerospace journals | ✅ Open Source |
| **tab2word** (this repo) | Zero-dependency academic three-line table converter for Word/WPS (`.docx`) | ✅ Open Source |

## License

[MIT](./LICENSE)
