#!/usr/bin/env python3
"""Unit tests for tab2word core engine, journal preset integration, and paper extractor."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

import extract_paper_tab
import tab2word


class TestTab2Word(unittest.TestCase):
    def test_markdown_to_docx_and_auto_highlight(self) -> None:
        md = """
| Method | RMSE (m) ↓ | Success Rate (%) ↑ | Time (ms) ↓ |
| :--- | :---: | :---: | :---: |
| PID | 0.45 ± 0.08 | 82.5 | 1.2 |
| MPC | 0.21 ± 0.04 | 94.0 | 8.5 |
| Ours | 0.14 ± 0.02 | 98.2 | 3.1 |
"""
        with tempfile.TemporaryDirectory() as tmp:
            in_file = Path(tmp) / "t.md"
            out_file = Path(tmp) / "out.docx"
            in_file.write_text(md, encoding="utf-8")

            rc = tab2word.main(
                [
                    "--file",
                    str(in_file),
                    "--auto-highlight",
                    "header-arrow",
                    "--caption",
                    "表 1 不同控制算法性能对比",
                    "-o",
                    str(out_file),
                ]
            )
            self.assertEqual(rc, 0)
            self.assertTrue(out_file.is_file())
            report = tab2word.verify_docx(out_file)
            self.assertEqual(report["status"], "PASS")
            self.assertEqual(report["table_count"], 1)
            self.assertEqual(report["leaked_latex"], [])

            # Inspect XML to verify bold (best) and underline (second-best) exist
            with zipfile.ZipFile(out_file, "r") as zf:
                xml_str = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("Times New Roman", xml_str)
            self.assertIn("宋体", xml_str)
            self.assertIn("tblHeader", xml_str)
            self.assertIn("cantSplit", xml_str)
            self.assertIn('w:val="single"', xml_str)

    def test_latex_booktabs_with_multicolumn_and_symbols(self) -> None:
        tex = r"""
\begin{table}[t]
\centering
\caption{Tracking Performance Comparison}
\begin{tabular}{lccc}
\toprule
Method & \multicolumn{2}{c}{Position Error (mm) $\downarrow$} & Runtime (ms) \\
\cmidrule(lr){2-3}
 & Mean & Std & Mean \\
\midrule
Baseline & $1.20 \pm 0.15$ & 0.30 & 12.4 \\
Proposed & \textbf{0.62 $\pm$ 0.05} & \underline{0.11} & \textbf{4.8} \\
\bottomrule
\end{tabular}
\end{table}
"""
        with tempfile.TemporaryDirectory() as tmp:
            in_file = Path(tmp) / "t.tex"
            out_file = Path(tmp) / "latex_out.docx"
            in_file.write_text(tex, encoding="utf-8")

            rc = tab2word.main(["--file", str(in_file), "-o", str(out_file)])
            self.assertEqual(rc, 0)
            report = tab2word.verify_docx(out_file)
            self.assertEqual(report["status"], "PASS")
            self.assertEqual(report["leaked_latex"], [])

            with zipfile.ZipFile(out_file, "r") as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
            # Verify gridSpan=2 exists for \multicolumn{2}
            spans = root.findall(f".//{tab2word._w('gridSpan')}")
            self.assertTrue(any(s.get(tab2word._w("val")) == "2" for s in spans))
            full_text = "".join(t.text or "" for t in root.findall(f".//{tab2word._w('t')}"))
            self.assertIn("±", full_text)
            self.assertIn("↓", full_text)

    def test_json_multilevel_rowspan_and_append_backup(self) -> None:
        payload = {
            "caption": "表 2 消融实验结果",
            "caption_en": "Table 2 Ablation study results",
            "headers": [
                [
                    {"text": "模块", "rowspan": 2},
                    {"text": "仿真工况", "colspan": 2},
                ],
                [
                    {"text": "超调量 (%) ↓"},
                    {"text": "调节时间 (s) ↓"},
                ],
            ],
            "rows": [
                ["无观测器", "12.4", "3.8"],
                ["**完整方法**", "**2.1**", "**1.4**"],
            ],
            "notes": ["注：所有数据均为 20 次蒙特卡洛实验均值。"],
        }
        with tempfile.TemporaryDirectory() as tmp:
            in_file = Path(tmp) / "t.json"
            out_file = Path(tmp) / "paper.docx"
            in_file.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

            rc1 = tab2word.main(["--file", str(in_file), "--journal", "hkxb-cn", "-o", str(out_file)])
            self.assertEqual(rc1, 0)
            self.assertEqual(tab2word.verify_docx(out_file)["table_count"], 1)

            # Append second table to existing paper.docx
            rc2 = tab2word.main(["--file", str(in_file), "--journal", "ieee-tro", "--append", str(out_file)])
            self.assertEqual(rc2, 0)
            self.assertTrue(out_file.with_suffix(".docx.bak").is_file())
            self.assertEqual(tab2word.verify_docx(out_file)["table_count"], 2)

            with zipfile.ZipFile(out_file, "r") as zf:
                xml_str = zf.read("word/document.xml").decode("utf-8")
            self.assertIn("vMerge", xml_str)
            self.assertIn("Table 2 Ablation study results", xml_str)

    def test_csv_html_and_latex_exporters(self) -> None:
        csv_text = "Algorithm,MAE,RMSE\nLQR,0.12,0.18\nNMPC,0.05,0.07\n"
        model = tab2word.detect_and_parse(csv_text, input_type="csv")
        cfg = tab2word.TableStyleConfig()
        html_out = tab2word.render_html(model, cfg)
        self.assertIn("<table", html_out)
        self.assertIn("NMPC", html_out)

        latex_out = tab2word.render_latex(model)
        self.assertIn("\\toprule", latex_out)
        self.assertIn("\\bottomrule", latex_out)

    def test_extract_paper_tab_from_tex(self) -> None:
        tex_doc = r"""
\section{Experiments}
\begin{table}[ht]
\caption{First Table}
\begin{tabular}{lc}\toprule A & 1 \\\bottomrule\end{tabular}
\end{table}
\begin{table*}[ht]
\caption{Second Table}
\begin{tabular}{lc}\toprule B & 2 \\\bottomrule\end{tabular}
\end{table*}
"""
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "paper.tex"
            p.write_text(tex_doc, encoding="utf-8")
            res = extract_paper_tab.extract_from_tex(p, [2])
            self.assertEqual(res["total_tables_found"], 2)
            self.assertEqual(len(res["matched"]), 1)
            self.assertEqual(res["matched"][0]["caption"], "Second Table")


if __name__ == "__main__":
    unittest.main()
