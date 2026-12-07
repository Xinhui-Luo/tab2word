---
name: tab2word
description: >-
  Convert academic paper tables from screenshots, LaTeX booktabs/tabular code,
  Markdown, CSV/TSV, or uploaded papers (by table number, e.g. "Table 2", "表 1-3")
  into Microsoft Word / WPS native three-line tables (.docx) with zero external
  dependencies, Times New Roman + SimSun (宋体) 10.5pt (五号), repeating header rows,
  colspan/rowspan merging, best/second-best auto-highlighting, and native
  --journal preset integration (IEEE T-RO, TAC, AIAA JGCD, 航空学报, 自动化学报, etc.).
  Use when the user asks to transcribe, format, or convert tables into Word
  academic three-line tables.
---

# tab2word：论文表格转 Word 标准学术三线表

把论文里的**表格截图、LaTeX `booktabs`/`tabular` 代码、Markdown/CSV 实验数据、或整篇论文指定表号**（如「提取这篇论文的 Table 2 和 Table 4 转成三线表」），零外部依赖转化为 **Microsoft Word / WPS 原生可编辑三线表（`.docx`）**。

## 默认学术三线表铁律（除非用户或 `--journal` 覆盖）

- **三线边框**：顶线 & 底线 `1.5pt` 实线，表头栏目线 `0.5pt` 实线，多级合并表头自动加 `0.5pt` 短横线；**清除全部竖线与内部横线**。
- **字体与字号**：西文/数字为 **Times New Roman（新罗马）**，中文为 **宋体**，默认 **五号（10.5pt）**；表注默认小五（9pt），随小字号期刊/自定义 `--size` 自动联动缩放。
- **学术排版细节**：表头默认加粗居中且开启 Word 跨页重复标题行（`w:tblHeader`），数据行禁止跨页断行（`w:cantSplit`）；支持 `**最佳值加粗**`、`__次佳值下划线__`、`*斜体*`、`^上标^`、`~下标~`、单元格内 `\n` 换行（`<w:br/>`）与 `±`/`↑`/`↓`；新建 `.docx` 自动匹配期刊纸型（A4/Letter）并动态调整左右页边距防止宽表溢出。
- **期刊一键联动**：支持 `--journal <id>`，按优先级自动发现 `JOURNAL_PRESETS_DIR`、同级目录或常见 Agent Skills 目录下的 [journal-presets](https://github.com/Xinhui-Luo/journal-presets)（27 个控制/机器人/航空航天期刊规范，如 `ieee-tro`、`aiaa-jgcd`、`hkxb-cn`、`aas-cn`、`cn-thesis-default`），未安装时自动回退至内置核心预设与常用别名。

---

## 一、输入路由（4 类入口）

1. **表格截图 / 拍照（单表或多级表头）**
   - 视觉核读图片，严格按 [recognition-checklist.md](./references/recognition-checklist.md) 逐格核对小数点、正负号、`±`、合并表头（`colspan`/`rowspan`）与粗体/下划线标注。
   - **防幻觉硬约束**：数字模糊或被水印遮挡时，**绝不静默编造数字**，必须在对应单元格标 `[存疑]` 并在回复中列出待核位置。
   - 将识别结果写成结构化 JSON 临时文件后调用 `tab2word.py`。JSON Schema 如下：
     ```json
     {
       "caption": "表 1 消融实验对比",
       "caption_en": "Table 1 Ablation study comparison",
       "alignments": ["left", "center", "center"],
       "headers": [
         [{"text": "方法", "rowspan": 2}, {"text": "指标", "colspan": 2}],
         ["RMSE ↓", "成功率 (%) ↑"]
       ],
       "rows": [
         ["基线", "0.45 ± 0.08", "82.5"],
         ["**本文方法**", {"text": "0.14 ± 0.02", "bold": true}, {"text": "98.2", "underline": false}]
       ],
       "notes": ["注：数据为 20 次仿真均值。"]
     }
     ```
     - 顶层字段：`headers`（一维或二维数组）、`rows`（二维数组）、可选 `caption` / `caption_en` / `notes`（字符串或字符串数组）/ `alignments`（`"left"` | `"center"` | `"right"`）。
     - 单元格可为纯字符串，或对象 `{"text", "colspan", "rowspan", "align", "bold", "underline", "bottom_rule"}`；JSON `null` 自动视为空字符串 `""`。
2. **LaTeX `tabular` / `booktabs` 代码**
   - 直接写入临时 `.tex` 文件交给 `tab2word.py` 解析（支持 `tabular` / `tabular*` / `tabularx` / `tabulary` / `longtable`，自动处理 `\multicolumn`、`\multirow`、`\textbf`、`\underline`、`\pm`、`\uparrow`、`\downarrow` 等）。
3. **Markdown / CSV / TSV 实验日志**
   - 直接传入 `tab2word.py`；若用户要求“自动标粗最优值、下划线次优值”，附加 `--auto-highlight header-arrow`（自动识别表头 `↑`/`↓`）或 `--auto-highlight max|min`。
4. **整篇论文按表号提取（`.tex` / `.md` / `.pdf`）**
   - 先运行提取脚本：
     ```bash
     python3 "<SKILL_DIR>/scripts/extract_paper_tab.py" "<论文路径>" --tab "1, 3-4"
     ```
   - `.tex` / `.md` 直接得到结构化表格代码；`.pdf` 若输出高清页图则看图转录，若返回 `agent-direct-read` 则直接用读文件/视觉能力核读该页。

---

## 二、执行与自检闭环（纯标准库，零外部依赖）

1. **环境快速体检（可选）**：
   ```bash
   python3 "<SKILL_DIR>/scripts/check_env.py"
   ```
2. **执行转换（优先用 `--file` 传入，规避终端转义坑）**：
   ```bash
   # 生成标准三线表 .docx
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<表格文件>" -o "<输出路径>.docx"

   # 按目标期刊规范排版（如 IEEE T-RO / AIAA JGCD / 航空学报 / 自动化学报）
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<表格文件>" --journal ieee-tro --span double -o "<输出路径>.docx"

   # 自定义格式、字体字号、双语表题与表注
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<数据文件>" --input-type csv \
     --size 小五 --font-en "Times New Roman" --font-zh "宋体" \
     --caption "表 1 对比结果" --caption-en "Table 1 Comparison" \
     --note "注：最优值加粗，次优值下划线。" \
     --auto-highlight header-arrow -o "<输出路径>.docx"

   # 无损追加到已有论文草稿（自动生成 .docx.bak 备份，不覆盖原始备份）
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<表格文件>" --append "<已有论文.docx>"

   # 输出 HTML 到剪贴板或反向导出 LaTeX booktabs
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<表格文件>" --format html --clipboard
   python3 "<SKILL_DIR>/scripts/tab2word.py" --file "<表格文件>" --format latex
   ```
   - **常用 CLI 参数速查**：`--file`、`--input-type {auto,json,markdown,csv,tsv,latex}`、`--format {docx,html,latex}`、`-o/--output`、`--append`、`--clipboard`（用于 `html`/`latex`）、`--journal`、`--span {single,double}`、`--size`（如 `五号`/`小五`/`9`/`10.5`）、`--font-en`、`--font-zh`、`--caption`、`--caption-en`、`--note`（可重复）、`--auto-highlight {none,max,min,header-arrow}`。
   - **环境变量**：如需指定自定义位置的 `journal-presets` 仓库，可设置 `JOURNAL_PRESETS_DIR=/path/to/journal-presets`。
3. **校验与交付**：
   - `docx` 模式必须检查返回的 `"status": "PASS"`、`three_line_ok: true`、`header_repeat_ok: true`、`fonts_ok: true`、`leaked_latex: []`；若出现 `FAIL` 必须修正后重跑直到 `PASS`。
   - 交付时给出：最终 `.docx` 路径、干净的 Markdown 预览以便核对数值，以及任何 `[存疑]` 提示。

---

## 三、深入参考

- 截图识别与合并表头防幻觉自检表：[references/recognition-checklist.md](./references/recognition-checklist.md)
- 输出格式切换与 Word/WPS 粘贴指南：[references/format-switching.md](./references/format-switching.md)
