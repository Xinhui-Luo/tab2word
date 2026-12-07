# tab2word

[English](./README_EN.md) | **简体中文**

> **零外部依赖**的论文三线表生成器：把**表格截图、LaTeX `booktabs`、Markdown、CSV/TSV 或整篇论文指定表号**一键转化为 **Microsoft Word / WPS 原生可编辑三线表（`.docx`）**，原生联动 [journal-presets](https://github.com/Xinhui-Luo/journal-presets) 27 个控制/机器人/航空航天期刊规范。

---

## 为什么做 `tab2word`？

作为 [eq2word](https://github.com/Xinhui-Luo/eq2word) 的姊妹项目，`tab2word` 专治写论文第二大机械痛点——**调三线表**：

- **纯标准库零依赖**：无需安装 Pandoc、无需 `pip install python-docx`，stock Python 3.9+ 在 Windows / macOS / Linux 开箱即用；
- **学术三线表一步到位**：顶/底线 `1.5pt` + 栏目线 `0.5pt` + 无竖线 + 宋体/Times New Roman 五号 + **跨页自动重复标题行**（`w:tblHeader`）+ 禁止行内跨页断行（`w:cantSplit`）；
- **复杂表格完整支持**：多级合并表头（`colspan` / `rowspan` + 自动短横线）、`**最优值加粗**`、`__次优值下划线__`、`±` / `↑` / `↓` / 上下标、中英文双语表题与表注；
- **自动高亮最优指标**：`--auto-highlight header-arrow` 自动识别表头 `↑`/`↓` 方向，逐列标粗最优值、下划线次优值；
- **原生联动期刊规范库**：`--journal ieee-tro` / `--journal aiaa-jgcd` / `--journal hkxb-cn` 一键套用目标期刊字号、线宽与单双栏物理宽度；
- **安全追加 + OOXML 自检门禁**：`--append paper.docx` 自动创建 `.docx.bak` 备份无损注入，并校验 `three_line_ok` / `header_repeat_ok` / `fonts_ok` / `leaked_latex == []`。

---

## 快速上手

```bash
git clone https://github.com/Xinhui-Luo/tab2word.git
cd tab2word

# 1. Markdown / CSV / LaTeX / JSON 转 Word 标准三线表
python3 scripts/tab2word.py --file table.md --auto-highlight header-arrow -o out.docx

# 2. 按目标期刊规范排版（自动联动同级 journal-presets 仓库，或使用内置预设）
python3 scripts/tab2word.py --file table.tex --journal ieee-tro --span double -o tro_table.docx
python3 scripts/tab2word.py --file table.json --journal hkxb-cn -o hkxb_table.docx

# 3. 无损追加到已有论文草稿（自动生成 paper.docx.bak 备份）
python3 scripts/tab2word.py --file table.csv --append paper.docx

# 4. 反向导出 LaTeX booktabs 或写入 HTML 剪贴板
python3 scripts/tab2word.py --file table.csv --format latex
python3 scripts/tab2word.py --file table.md --format html --clipboard

# 5. 从整篇论文按表号提取（.tex / .md / .pdf）
python3 scripts/extract_paper_tab.py paper.tex --tab "1, 3-4"
```

---

## 作为 AI Agent Skill 使用

把本仓库（以及可选的 [journal-presets](https://github.com/Xinhui-Luo/journal-presets)）克隆或软链到你的 Agent Skills 目录（如 `~/.claude/skills/`、`~/.codex/skills/`、`~/.gemini/config/skills/`、`~/.mirasim/skills/` 或 `~/.agents/skills/`）：

```bash
git clone https://github.com/Xinhui-Luo/tab2word.git ~/.claude/skills/tab2word
git clone https://github.com/Xinhui-Luo/journal-presets.git ~/.claude/skills/journal-presets

# 若 journal-presets 位于自定义路径，也可通过环境变量指定：
export JOURNAL_PRESETS_DIR=/path/to/journal-presets
```

安装后直接说：

- 「把这张论文截图里的 Table 2 转成 Word 三线表」
- 「把这份实验 CSV 按 `IEEE T-RO` 规范做成三线表，自动标粗每列最优值、下划线次优值」
- 「提取这篇 `paper.tex` 里的表 1 和表 3，追加到我的 `毕业论文.docx` 里」

---

## 科研 Skill 矩阵（Research Skill Suite）

| 项目 | 定位 | 状态 |
| :--- | :--- | :--- |
| [research-lets-go](https://github.com/Xinhui-Luo/research-lets-go) | 科研前半程：文献检索验真、归因精读、逆向降维开题、Obsidian 知识库 | ✅ 已开源 |
| [eq2word](https://github.com/Xinhui-Luo/eq2word) | 论文公式截图/文本/整篇 PDF → Word 原生可编辑 OMML 公式 | ✅ 已开源 |
| [journal-presets](https://github.com/Xinhui-Luo/journal-presets) | 控制·机器人·航空航天 27 个中英文期刊机器可读排版规范底座 | ✅ 已开源 |
| **tab2word**（本仓库） | 论文表格截图/LaTeX/CSV → Word 原生标准学术三线表（零依赖） | ✅ 已开源 |
| [cite-guard](https://github.com/Xinhui-Luo/cite-guard) | 参考文献防幻觉验真 + 元数据补全 + GB/T 7714 / 期刊格式与 Word `.docx` 导出 | ✅ 已开源 |

## License

[MIT](./LICENSE)
