# 输出格式切换与 Word / WPS 粘贴指南

| 模式 (`--format`) | 适用场景 | 说明 |
| :--- | :--- | :--- |
| `docx`（默认） | 论文定稿、多级合并表头、批量制表、追加到已有论文 | 生成原生 OOXML `.docx`，精确控制三线边框（1.5pt/0.5pt）、新罗马+宋体、跨页重复标题行与行不跨页断开；支持 `--append <已有.docx>`（自动 `.bak` 备份）。 |
| `html`（配 `--clipboard`） | 临时快速粘进网页/飞书/Notion 或单表快速预览 | 输出带内联 CSS 三线边框的 HTML 表格。 |
| `latex` | 把 CSV/Markdown/截图表格反向转为论文 LaTeX `booktabs` 代码 | 自动生成 `\toprule` / `\cmidrule` / `\midrule` / `\bottomrule` 与 `\multicolumn` / `\multirow`。 |

## Word / WPS 打开提示

- 生成的 `.docx` 严格遵循 ECMA-376 OOXML 标准，Microsoft Word（Windows / macOS）与 WPS Office 均原生兼容。
- 如需调整列宽比例，在 Word 中选中表格 → 「表格布局」 → 「自动调整」 → 「根据窗口自动调整表格」即可一键微调。
