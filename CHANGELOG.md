# Changelog

All notable changes to `tab2word` will be documented in this file.

## [1.1.1] - 2026-12-14

### Improved
- **GPT-6.3 Astra & OpenAI Codex Skill Compatibility (`SKILL.md`, `agents/openai.yaml`, `tests/test_tab2word.py`)**:
  - Tightened `SKILL.md` frontmatter `description` (566 → 258 chars) with front-loaded triggers to prevent skill-index truncation in Codex;
  - Added official `agents/openai.yaml` metadata (`interface` + `policy.allow_implicit_invocation: true`) and explicit autonomous execution / user-override rules to avoid mid-task approval pauses;
  - Added `test_skill_metadata_and_openai_yaml` regression guard in `tests/test_tab2word.py`.

## [1.1.0] - 2026-12-07

### Added
- Cross-skill `journal-presets` auto-discovery across `JOURNAL_PRESETS_DIR`, un-resolved symlink sibling directory, repo sibling, and common agent skills directories (`~/.agents/skills`, `~/.mirasim/skills`, `~/.claude/skills`, `~/.gemini/config/skills`, `~/.codex/skills`), loaded cleanly via `importlib.util.spec_from_file_location`.
- Expanded built-in fallback journal presets & aliases (`aas-cn` / `自动化学报`, `JGCD`, `TRO`, `TAC`, `HKXB`, `航空学报`, `thesis`, `cn-thesis`) with explicit `paper_size` metadata.
- Dynamic page size (`A4` vs `Letter`) and left/right margin calculation in `write_new_docx()` so all 27 journal presets fit cleanly without table margin overflow.
- Multiline cell text support: converts `\n` into Word `<w:br/>` runs in `.docx` and `<br/>` in HTML.
- Cross-platform CI test matrix on `ubuntu-24.04` (Python 3.9) and `ubuntu-latest` / `windows-latest` / `macos-latest` (Python 3.12).

### Fixed
- Automatically scale footnote (`note_size_pt`) and caption (`caption_size_pt`) sizes proportionally when `--journal` or `--size` selects a smaller table font.
- Distribute remainder twips evenly across `<w:gridCol>` and `<w:tcW>` so `sum(gridCol) == tblW` exactly; guard against empty tables (`headers=[]`, `rows=[]`).
- Catch CLI input/preset errors (`KeyError`, `ValueError`, `FileNotFoundError`, `JSONDecodeError`) with concise `[ERROR]` messages on stderr and exit code `1`; emit a warning when `--clipboard` is combined with `--format docx`.
- Harden Markdown parser: unescape `\|` inside cells, avoid stripping trailing escaped `\|`, support single-dash GFM separators (`| - | :-: |`), and ignore non-table prose containing `|` (e.g. `Note: |x| < 1`).
- Harden JSON parser: map JSON `null` values to `""` instead of `"None"` and validate top-level object (`dict`).
- Fix `render_latex()` to emit empty `&` placeholders under `rowspan > 1`, offset `\cmidrule` ranges across active rowspans, escape `&`, `_`, `#`, `$`, `%` in cells/captions/notes, and emit notes as `\begin{tablenotes}`.
- Scope `verify_docx()` in `--append` mode to newly appended tables so existing paper prose mentioning LaTeX commands does not trigger false failures; enforce `all(...)` on `fonts_ok` and expand `LEAKED_LATEX_RE`.
- Harden `extract_paper_tab.py`: fix Chinese PDF regex (`表1不同算法`, `表1.2仿真`, `表 2-1`), distinguish chapter-numbered tables (`表 1.1` vs `表 2.1`), support multiple tables per PDF page, prioritize line-start captions over mid-sentence mentions, close `fitz.open()` with a context manager, skip creating empty temp dirs on zero matches, skip Markdown fenced code blocks, strip `%` comments and resolve relative `\input`/`\include` (with cycle guard) plus `sidewaystable`/`longtable`/`\caption[short]{long}` in `.tex`, and accept natural `--tab` specs (`"Table 2"`, `"表 1-3"`, `"1–3"`, `"1, 3 - 4"`).
- Add UTF-8 stdout/stderr reconfiguration and align `fitz` detection in `check_env.py`.

## [1.0.0] - 2026-12-07

### Added
- Initial zero-dependency academic three-line table converter (`scripts/tab2word.py`), paper table extractor (`scripts/extract_paper_tab.py`), and environment check (`scripts/check_env.py`).
- Native OOXML `.docx` generation, HTML clipboard export (macOS `osascript`, Windows `CF_HTML`, Linux `text/html`), and LaTeX `booktabs` export.
- Multi-level `colspan`/`rowspan` headers, `--auto-highlight`, `--journal` preset integration, and safe `--append` with surgical XML injection and original `.docx.bak` preservation.
- P0 hardening fixes for OOXML element ordering, paragraph indent reset, LaTeX `\multirow` placeholders, multi-level header bottom rules, and XML control character / UTF-8 BOM handling.
