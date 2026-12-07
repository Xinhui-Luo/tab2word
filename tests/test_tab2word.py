#!/usr/bin/env python3
"""Unit tests for tab2word core engine, journal preset integration, and paper extractor."""

from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
import unittest
from unittest import mock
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

    def test_append_preserves_word_namespaces_zipinfo_and_original_backup(self) -> None:
        realistic_doc_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document '
            'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" '
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
            'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" '
            'mc:Ignorable="w14 w15">'
            "<w:body>"
            '<w:p w14:paraId="1A2B3C4D" w14:textId="77777777">'
            "<w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr></w:pPr>"
            "<w:r><w:t>Existing Thesis Paragraph</w:t></w:r>"
            "</w:p>"
            '<w:sectPr w:rsidR="00123456">'
            '<w:pgSz w:w="11906" w:h="16838"/>'
            '<w:sectPrChange w:id="1" w:author="Reviewer"><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange>'
            "</w:sectPr>"
            "</w:body>"
            "</w:document>"
        )
        with tempfile.TemporaryDirectory() as tmp:
            target = Path(tmp) / "thesis.docx"
            with zipfile.ZipFile(target, "w") as zf:
                zf.writestr("[Content_Types].xml", tab2word.CONTENT_TYPES_XML, compress_type=zipfile.ZIP_DEFLATED)
                zf.writestr("_rels/.rels", tab2word.RELS_XML, compress_type=zipfile.ZIP_DEFLATED)
                zf.writestr("word/document.xml", realistic_doc_xml.encode("utf-8"), compress_type=zipfile.ZIP_DEFLATED)
                zf.writestr("word/media/img.bin", b"\x89PNG\r\n\x1a\nFAKEIMAGE", compress_type=zipfile.ZIP_STORED)

            orig_bytes = target.read_bytes()

            md1 = "| Method | Score ↑ |\n| :--- | :---: |\n| A | 90.0 |\n| B | 95.0 |\n"
            md2 = "| Model | Latency ↓ |\n| :--- | :---: |\n| X | 3.2 |\n| Y | 1.8 |\n"
            cfg = tab2word.TableStyleConfig()

            els1 = tab2word.build_table_elements(tab2word.detect_and_parse(md1, "markdown"), cfg)
            bak1 = tab2word.append_to_existing_docx(els1, target)
            self.assertEqual(bak1, target.with_suffix(".docx.bak"))
            self.assertEqual(bak1.read_bytes(), orig_bytes)

            # Second --append MUST NOT overwrite the original .bak!
            els2 = tab2word.build_table_elements(tab2word.detect_and_parse(md2, "markdown"), cfg)
            bak2 = tab2word.append_to_existing_docx(els2, target)
            self.assertEqual(bak2, bak1)
            self.assertEqual(bak2.read_bytes(), orig_bytes)

            with zipfile.ZipFile(target, "r") as zf:
                doc_xml = zf.read("word/document.xml").decode("utf-8")
                img_info = zf.getinfo("word/media/img.bin")
                doc_info = zf.getinfo("word/document.xml")

            # ZipInfo compression types preserved
            self.assertEqual(img_info.compress_type, zipfile.ZIP_STORED)
            self.assertEqual(doc_info.compress_type, zipfile.ZIP_DEFLATED)

            # Exact Word namespaces and mc:Ignorable preserved untouched (no ns0/ns1 mangling)
            self.assertIn('mc:Ignorable="w14 w15"', doc_xml)
            self.assertIn('xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"', doc_xml)
            self.assertIn('xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"', doc_xml)
            self.assertIn('w14:paraId="1A2B3C4D"', doc_xml)
            self.assertNotIn("ns0:", doc_xml)
            self.assertNotIn("ns1:", doc_xml)

            # Valid XML with 2 appended tables placed BEFORE top-level <w:sectPr w:rsidR="00123456">
            # and AFTER the nested <w:pPr><w:sectPr>
            root = ET.fromstring(doc_xml.encode("utf-8"))
            body = root.find(tab2word._w("body"))
            assert body is not None
            body_children = [el.tag for el in body]
            self.assertEqual(body_children[-1], tab2word._w("sectPr"))
            self.assertEqual(body_children[0], tab2word._w("p"))
            self.assertEqual(tab2word.verify_docx(target)["table_count"], 2)
            self.assertEqual(tab2word.verify_docx(target)["status"], "PASS")

            # Also verify --append works on a docx without top-level w:sectPr
            no_sect_target = Path(tmp) / "no_sect.docx"
            no_sect_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                "<w:body><w:p><w:r><w:t>Body only</w:t></w:r></w:p></w:body></w:document>"
            )
            with zipfile.ZipFile(no_sect_target, "w") as zf:
                zf.writestr("[Content_Types].xml", tab2word.CONTENT_TYPES_XML)
                zf.writestr("_rels/.rels", tab2word.RELS_XML)
                zf.writestr("word/document.xml", no_sect_xml.encode("utf-8"))
            tab2word.append_to_existing_docx(els1, no_sect_target)
            self.assertEqual(tab2word.verify_docx(no_sect_target)["status"], "PASS")

    def test_ooxml_xsd_element_order_indent_reset_control_chars_and_bom(self) -> None:
        payload = {
            "caption": "表 1 含控制字符\x00\x07\x0b\x0c\x1f标题",
            "headers": [
                [
                    {"text": "Method", "rowspan": 2},
                    {"text": "Metrics", "colspan": 2},
                ],
                [
                    {"text": "Acc"},
                    {"text": "F1"},
                ],
            ],
            "rows": [
                ["*Italic* & **__0.45^*^__**", "H~2~O\x00test", "__0.88__"],
            ],
            "notes": ["注：测试首行缩进归零。"],
        }

        def assert_order(tags: list[str], expected_order: list[str]) -> None:
            positions = [expected_order.index(t) for t in tags]
            self.assertEqual(positions, sorted(positions), f"Out-of-order children: {tags}")

        with tempfile.TemporaryDirectory() as tmp:
            in_file = Path(tmp) / "bom.json"
            out_file = Path(tmp) / "xsd.docx"
            # Write with UTF-8 BOM
            in_file.write_bytes(b"\xef\xbb\xbf" + json.dumps(payload, ensure_ascii=False).encode("utf-8"))

            rc = tab2word.main(["--file", str(in_file), "-o", str(out_file)])
            self.assertEqual(rc, 0)
            self.assertEqual(tab2word.verify_docx(out_file)["status"], "PASS")

            with zipfile.ZipFile(out_file, "r") as zf:
                raw_bytes = zf.read("word/document.xml")
            # Must be valid XML with no illegal control chars
            root = ET.fromstring(raw_bytes)
            all_text = "".join(t.text or "" for t in root.findall(f".//{tab2word._w('t')}"))
            self.assertIn("表 1 含控制字符标题", all_text)
            self.assertIn("H2Otest", all_text)

            rpr_order = ["rFonts", "b", "bCs", "i", "iCs", "sz", "szCs", "u", "vertAlign"]
            for rpr in root.findall(f".//{tab2word._w('rPr')}"):
                tags = [ch.tag.split("}")[-1] for ch in rpr]
                assert_order(tags, rpr_order)

            ppr_order = ["keepNext", "spacing", "ind", "jc"]
            pprs = root.findall(f".//{tab2word._w('pPr')}")
            self.assertTrue(len(pprs) > 0)
            for ppr in pprs:
                tags = [ch.tag.split("}")[-1] for ch in ppr]
                assert_order(tags, ppr_order)
                ind = ppr.find(tab2word._w("ind"))
                self.assertIsNotNone(ind)
                assert ind is not None
                self.assertEqual(ind.get(tab2word._w("left")), "0")
                self.assertEqual(ind.get(tab2word._w("right")), "0")
                self.assertEqual(ind.get(tab2word._w("firstLine")), "0")
                self.assertEqual(ind.get(tab2word._w("firstLineChars")), "0")

            tcpr_order = ["tcW", "gridSpan", "vMerge", "tcBorders", "vAlign"]
            for tcpr in root.findall(f".//{tab2word._w('tcPr')}"):
                tags = [ch.tag.split("}")[-1] for ch in tcpr]
                assert_order(tags, tcpr_order)

            tbl_borders = root.find(f".//{tab2word._w('tblBorders')}")
            assert tbl_borders is not None
            self.assertEqual(
                [ch.tag.split("}")[-1] for ch in tbl_borders],
                ["top", "left", "bottom", "right", "insideH", "insideV"],
            )

            cell_mar = root.find(f".//{tab2word._w('tblCellMar')}")
            assert cell_mar is not None
            self.assertEqual(
                [ch.tag.split("}")[-1] for ch in cell_mar],
                ["top", "left", "bottom", "right"],
            )

    def test_latex_multirow_placeholder_preserves_all_columns(self) -> None:
        tex = r"""
\begin{tabular}{lcc}
\toprule
\multirow{2}{*}{Method} & \multicolumn{2}{c}{Metrics} \\
 & Acc & F1 \\
\midrule
Baseline & 85.2 & 84.1 \\
Proposed & 92.4 & 91.8 \\
\bottomrule
\end{tabular}
"""
        model = tab2word.detect_and_parse(tex, input_type="latex")
        self.assertEqual(model.num_cols, 3)
        self.assertEqual([c.text for c in model.headers[0]], ["Method", "Metrics"])
        self.assertEqual([c.text for c in model.headers[1]], ["Acc", "F1"])

        with tempfile.TemporaryDirectory() as tmp:
            out_file = Path(tmp) / "multirow.docx"
            tab2word.write_new_docx(
                tab2word.build_table_elements(model, tab2word.TableStyleConfig()),
                out_file,
            )
            report = tab2word.verify_docx(out_file)
            self.assertEqual(report["status"], "PASS")

            with zipfile.ZipFile(out_file, "r") as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
            tbl = root.find(f".//{tab2word._w('tbl')}")
            assert tbl is not None
            trs = tbl.findall(tab2word._w("tr"))
            row0_texts = ["".join(t.text or "" for t in tc.findall(f".//{tab2word._w('t')}")) for tc in trs[0].findall(tab2word._w("tc"))]
            row1_texts = ["".join(t.text or "" for t in tc.findall(f".//{tab2word._w('t')}")) for tc in trs[1].findall(tab2word._w("tc"))]
            self.assertEqual(row0_texts, ["Method", "Metrics"])
            self.assertEqual(row1_texts, ["", "Acc", "F1"])

    def test_multilevel_rowspan_header_bottom_rule_and_no_stray_line(self) -> None:
        payload = {
            "headers": [
                [
                    {"text": "Method", "rowspan": 2},
                    {"text": "MergedGroup", "rowspan": 2, "colspan": 2},
                    {"text": "Metrics", "colspan": 2},
                ],
                [
                    {"text": "Acc"},
                    {"text": "F1"},
                ],
            ],
            "rows": [
                ["Ours", "A", "B", "95.0", "94.5"],
            ],
        }
        model = tab2word.parse_json_table(json.dumps(payload))
        cfg = tab2word.TableStyleConfig()

        with tempfile.TemporaryDirectory() as tmp:
            out_file = Path(tmp) / "header_rules.docx"
            tab2word.write_new_docx(tab2word.build_table_elements(model, cfg), out_file)
            report = tab2word.verify_docx(out_file)
            self.assertEqual(report["status"], "PASS")
            self.assertTrue(report["three_line_ok"])

            with zipfile.ZipFile(out_file, "r") as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
            tbl = root.find(f".//{tab2word._w('tbl')}")
            assert tbl is not None
            trs = tbl.findall(tab2word._w("tr"))

            def has_bottom(tc: ET.Element) -> bool:
                b = tc.find(f"{tab2word._w('tcPr')}/{tab2word._w('tcBorders')}/{tab2word._w('bottom')}")
                return b is not None and b.get(tab2word._w("val")) == "single"

            # Row 0: Method (rowspan=2) & MergedGroup (rowspan=2, colspan=2) MUST NOT have bottom rule;
            # Metrics (rowspan=1, colspan=2) MUST have cmidrule bottom border.
            r0_tcs = trs[0].findall(tab2word._w("tc"))
            self.assertEqual([has_bottom(tc) for tc in r0_tcs], [False, False, True])

            # Row 1 (bottom-most header row): ALL cells (including rowspan=2 continuations) MUST have 0.5pt bottom mid-rule!
            r1_tcs = trs[1].findall(tab2word._w("tc"))
            self.assertEqual([has_bottom(tc) for tc in r1_tcs], [True, True, True, True])

            # verify_docx MUST FAIL if insideH is single or if a last-header cell loses its bottom rule
            broken_inside_h = Path(tmp) / "broken_insideh.docx"
            with zipfile.ZipFile(out_file, "r") as zin:
                xml_str = zin.read("word/document.xml").decode("utf-8")
            xml_bad_h = xml_str.replace('<w:insideH w:val="none" />', '<w:insideH w:val="single" />').replace(
                '<w:insideH w:val="none"/>', '<w:insideH w:val="single"/>'
            )
            with zipfile.ZipFile(broken_inside_h, "w") as zout:
                zout.writestr("[Content_Types].xml", tab2word.CONTENT_TYPES_XML)
                zout.writestr("_rels/.rels", tab2word.RELS_XML)
                zout.writestr("word/document.xml", xml_bad_h.encode("utf-8"))
            self.assertEqual(tab2word.verify_docx(broken_inside_h)["status"], "FAIL")
            self.assertFalse(tab2word.verify_docx(broken_inside_h)["three_line_ok"])

            # Also verify verify_docx FAILS when a last-header cell is missing its bottom mid-rule
            broken_mid = Path(tmp) / "broken_mid.docx"
            root_bad = ET.fromstring(xml_str.encode("utf-8"))
            tbl_bad = root_bad.find(f".//{tab2word._w('tbl')}")
            assert tbl_bad is not None
            last_hdr_tr = [
                tr for tr in tbl_bad.findall(tab2word._w("tr")) if tr.find(f"{tab2word._w('trPr')}/{tab2word._w('tblHeader')}") is not None
            ][-1]
            first_tc_pr = last_hdr_tr.findall(tab2word._w("tc"))[0].find(tab2word._w("tcPr"))
            assert first_tc_pr is not None
            first_tc_borders = first_tc_pr.find(tab2word._w("tcBorders"))
            assert first_tc_borders is not None
            first_tc_pr.remove(first_tc_borders)
            with zipfile.ZipFile(broken_mid, "w") as zout:
                zout.writestr("[Content_Types].xml", tab2word.CONTENT_TYPES_XML)
                zout.writestr("_rels/.rels", tab2word.RELS_XML)
                zout.writestr("word/document.xml", ET.tostring(root_bad, encoding="utf-8", xml_declaration=True))
            self.assertEqual(tab2word.verify_docx(broken_mid)["status"], "FAIL")
            self.assertFalse(tab2word.verify_docx(broken_mid)["three_line_ok"])

        # HTML must also apply border-bottom to rowspan=2 cells reaching the last header row
        html_out = tab2word.render_html(model, cfg)
        self.assertRegex(html_out, r'<th rowspan="2"[^>]*border-bottom:0\.5pt solid #000;[^>]*>Method</th>')
        self.assertRegex(
            html_out,
            r'<th colspan="2" rowspan="2"[^>]*border-bottom:0\.5pt solid #000;[^>]*>MergedGroup</th>',
        )
        self.assertRegex(html_out, r'<th colspan="2"[^>]*border-bottom:0\.5pt solid #000;[^>]*>Metrics</th>')
        self.assertRegex(html_out, r'<th[^>]*border-bottom:0\.5pt solid #000;[^>]*>Acc</th>')

    def test_latex_parser_hardening_envs_colspec_booktabs_and_comments(self) -> None:
        tex_star = r"""
\begin{table*}[t]
\caption[Short]{Hardened \textbf{LaTeX} ($90^{\circ}$)}
\begin{tabular*}{\textwidth}{@{\extracolsep{\fill}}l p{3cm} m{2cm} >{\centering\arraybackslash}p{2cm} *{2}{c}}
\toprule[1.5pt]
Method & Description & Notes & Angle & Acc (\%) $\uparrow$ & Loss $\downarrow$ \\% row 1 comment
\midrule[0.5pt]
Baseline & Fast method & 50\% load & $90^{\circ}$ & 82.0 & 1.2e-2 \\% data 1 comment
Proposed & Accurate & 100\% load & $45^\circ$ & 94.5 & 3.4e-3 \\% data 2 comment
\bottomrule[1.5pt]
\end{tabular*}
\end{table*}
"""
        m_star = tab2word.detect_and_parse(tex_star)
        self.assertEqual(m_star.caption, "Hardened **LaTeX** (90°)")
        # Crucial: 'c' in p{3cm}, m{2cm}, \extracolsep MUST NOT be misread as center alignment!
        self.assertEqual(m_star.alignments, ["left", "left", "left", "center", "center", "center"])
        self.assertEqual(len(m_star.headers), 1)
        self.assertEqual(len(m_star.rows), 2)
        self.assertEqual(m_star.rows[0][2].text, "50% load")
        self.assertEqual(m_star.rows[0][3].text, "90°")
        self.assertEqual(m_star.rows[1][3].text, "45°")

        tex_x = r"""
\begin{tabularx}{\linewidth}{l >{\raggedleft\arraybackslash}X r}
\toprule[1.2pt]
A & B & C \\
\cmidrule[0.5pt](lr){2-3}
\midrule[0.4pt]
1 & 2 & 3 \\
\bottomrule[1.2pt]
\end{tabularx}
"""
        m_x = tab2word.detect_and_parse(tex_x)
        self.assertEqual(m_x.alignments, ["left", "right", "right"])
        self.assertEqual(len(m_x.rows), 1)

        tex_y = r"""
\begin{tabulary}{\linewidth}{LCR}
\toprule
A & B & C \\
\midrule
1 & 2 & 3 \\
\bottomrule
\end{tabulary}
"""
        m_y = tab2word.detect_and_parse(tex_y)
        self.assertEqual(m_y.alignments, ["left", "center", "right"])
        self.assertEqual(len(m_y.rows), 1)

        tex_long = r"""
\begin{longtable}{lcc}
\caption{Long Results} \label{tab:long} \\
\toprule
Method & Acc & F1 \\
\midrule
\endfirsthead
\toprule
Method & Acc & F1 \\
\midrule
\endhead
\bottomrule
\endfoot
\bottomrule
\endlastfoot
M1 & 90.0 & 89.0 \\
M2 & 93.0 & 92.5 \\
\end{longtable}
"""
        m_long = tab2word.detect_and_parse(tex_long)
        self.assertEqual(m_long.caption, "Long Results")
        self.assertEqual(len(m_long.headers), 1)
        self.assertEqual([c.text for c in m_long.headers[0]], ["Method", "Acc", "F1"])
        self.assertEqual(len(m_long.rows), 2)
        self.assertEqual([c.text for c in m_long.rows[1]], ["M2", "93.0", "92.5"])

    def test_build_cf_html_byte_offsets_and_clipboard_dispatch(self) -> None:
        frag = '<div><table><tr><th>表 1 性能对比</th><td>0.14 ± 0.02 ↑</td></tr></table></div>'
        cf = tab2word.build_cf_html(frag)
        cf_bytes = cf.encode("utf-8")

        def get_offset(name: str) -> int:
            m = re.search(rf"{name}:(\d+)\r\n", cf)
            self.assertIsNotNone(m, f"Missing {name} header")
            assert m is not None
            return int(m.group(1))

        s_html = get_offset("StartHTML")
        e_html = get_offset("EndHTML")
        s_frag = get_offset("StartFragment")
        e_frag = get_offset("EndFragment")

        self.assertTrue(cf_bytes[s_html:e_html].startswith(b"<html>"))
        self.assertTrue(cf_bytes[s_html:e_html].endswith(b"</html>"))
        self.assertEqual(cf_bytes[s_frag:e_frag].decode("utf-8"), frag)

        # Verify macOS HTML clipboard uses osascript hex HTML + utf8 fallback
        with mock.patch("tab2word.platform.system", return_value="Darwin"), mock.patch(
            "tab2word.subprocess.run"
        ) as m_run:
            self.assertTrue(tab2word.copy_to_clipboard(frag, is_html=True))
            cmd = m_run.call_args.args[0]
            stdin_script = m_run.call_args.kwargs["input"].decode("utf-8")
            self.assertEqual(cmd, ["osascript", "-"])
            self.assertIn("«class HTML»:«data HTML", stdin_script)
            self.assertIn("«class utf8»:«data utf8", stdin_script)

        # Verify macOS HTML clipboard falls back to pbcopy if osascript fails
        def fake_darwin_run(cmd: list[str], **kwargs: object) -> None:
            if cmd[0] == "osascript":
                raise subprocess.CalledProcessError(1, cmd)

        with mock.patch("tab2word.platform.system", return_value="Darwin"), mock.patch(
            "tab2word.subprocess.run", side_effect=fake_darwin_run
        ) as m_run:
            self.assertTrue(tab2word.copy_to_clipboard(frag, is_html=True))
            self.assertEqual(m_run.call_count, 2)
            self.assertEqual(m_run.call_args_list[1].args[0], ["pbcopy"])

        # Verify Windows HTML clipboard uses powershell -STA + CF_HTML
        with mock.patch("tab2word.platform.system", return_value="Windows"), mock.patch(
            "tab2word.subprocess.run"
        ) as m_run:
            self.assertTrue(tab2word.copy_to_clipboard(frag, is_html=True))
            cmd = m_run.call_args.args[0]
            self.assertIn("-STA", cmd)
            self.assertIn("TextDataFormat]::Html", cmd[-1])
            self.assertTrue(m_run.call_args.kwargs["input"].startswith(b"Version:0.9\r\n"))

        # Verify Linux HTML clipboard uses wl-copy --type text/html or xclip -t text/html with DEVNULL & timeout
        with mock.patch("tab2word.platform.system", return_value="Linux"), mock.patch(
            "tab2word.shutil.which", side_effect=lambda x: "/usr/bin/wl-copy" if x == "wl-copy" else None
        ), mock.patch("tab2word.subprocess.run") as m_run:
            self.assertTrue(tab2word.copy_to_clipboard(frag, is_html=True))
            self.assertEqual(m_run.call_args.args[0], ["wl-copy", "--type", "text/html"])
            self.assertEqual(m_run.call_args.kwargs["stdout"], subprocess.DEVNULL)
            self.assertEqual(m_run.call_args.kwargs["stderr"], subprocess.DEVNULL)
            self.assertEqual(m_run.call_args.kwargs["timeout"], 5)

        with mock.patch("tab2word.platform.system", return_value="Linux"), mock.patch(
            "tab2word.shutil.which", side_effect=lambda x: "/usr/bin/xclip" if x == "xclip" else None
        ), mock.patch("tab2word.subprocess.run") as m_run:
            self.assertTrue(tab2word.copy_to_clipboard(frag, is_html=True))
            self.assertEqual(m_run.call_args.args[0], ["xclip", "-selection", "clipboard", "-t", "text/html"])
            self.assertEqual(m_run.call_args.kwargs["stdout"], subprocess.DEVNULL)
            self.assertEqual(m_run.call_args.kwargs["stderr"], subprocess.DEVNULL)
            self.assertEqual(m_run.call_args.kwargs["timeout"], 5)

        # Verify CLI --format html --clipboard passes is_html=True
        with tempfile.TemporaryDirectory() as tmp:
            md_path = Path(tmp) / "t.md"
            md_path.write_text("| A | B |\n| :--- | :---: |\n| x | 1 |\n", encoding="utf-8")
            with mock.patch("tab2word.copy_to_clipboard", return_value=True) as m_clip:
                rc = tab2word.main(["--file", str(md_path), "--format", "html", "--clipboard", "-o", str(Path(tmp) / "t.html")])
                self.assertEqual(rc, 0)
                m_clip.assert_called_once()
                self.assertTrue(m_clip.call_args.kwargs.get("is_html"))

    def test_auto_highlight_multilevel_headers_and_numeric_formats(self) -> None:
        payload = {
            "headers": [
                [
                    {"text": "Method", "rowspan": 2},
                    {"text": "Metrics", "colspan": 4},
                ],
                [
                    {"text": "Loss ↓"},
                    {"text": "Score ↑"},
                    {"text": "Delta ↓"},
                    {"text": "Ops ↑"},
                ],
            ],
            "rows": [
                ["M1", "1.2e-2", ".85", "−3.5", "1,200"],
                ["M2", "8.5e-4", ".98", "−12.4", "2,450.5"],
                ["M3", "2.3e-3", ".91", "−7.1", "1,850"],
            ],
        }
        model = tab2word.parse_json_table(json.dumps(payload))
        tab2word.apply_auto_highlight(model, "header-arrow")

        # Col 1 (Loss ↓): best = 8.5e-4 (M2), second = 2.3e-3 (M3)
        self.assertTrue(model.rows[1][1].bold)
        self.assertTrue(model.rows[2][1].underline)
        self.assertFalse(model.rows[0][1].bold or model.rows[0][1].underline)

        # Col 2 (Score ↑): best = .98 (M2), second = .91 (M3)
        self.assertTrue(model.rows[1][2].bold)
        self.assertTrue(model.rows[2][2].underline)

        # Col 3 (Delta ↓ with Unicode minus −): best (lowest) = −12.4 (M2), second = −7.1 (M3)
        self.assertTrue(model.rows[1][3].bold)
        self.assertTrue(model.rows[2][3].underline)

        # Col 4 (Ops ↑ with thousands commas): best = 2,450.5 (M2), second = 1,850 (M3)
        self.assertTrue(model.rows[1][4].bold)
        self.assertTrue(model.rows[2][4].underline)

        # Parent-header arrow propagation (Error ↓ spanning Mean & Std) + LaTeX sci notation
        parent_arrow_payload = {
            "headers": [
                [
                    {"text": "Method", "rowspan": 2},
                    {"text": "Error ↓", "colspan": 2},
                ],
                [
                    {"text": "Mean"},
                    {"text": "Std"},
                ],
            ],
            "rows": [
                ["A", "1.2 × 10^-2^", "0.05"],
                ["B", "3.4 × 10^-3^", "0.01"],
                ["C", "9.0 × 10^-3^", "0.02"],
            ],
        }
        m2 = tab2word.parse_json_table(json.dumps(parent_arrow_payload))
        tab2word.apply_auto_highlight(m2, "header-arrow")
        self.assertTrue(m2.rows[1][1].bold)
        self.assertTrue(m2.rows[2][1].underline)
        self.assertTrue(m2.rows[1][2].bold)
        self.assertTrue(m2.rows[2][2].underline)

    def test_inline_degree_and_bold_superscript_star(self) -> None:
        self.assertEqual(tab2word.clean_latex_inline(r"$90^{\circ}$"), "90°")
        self.assertEqual(tab2word.clean_latex_inline(r"$90^\circ$"), "90°")
        self.assertEqual(tab2word.clean_latex_inline(r"\textbf{0.45$^{*}$}"), "**0.45^*^**")
        self.assertEqual(tab2word.clean_latex_inline(r"\textbf{0.45$^*$}"), "**0.45^*^**")

        toks1 = tab2word.tokenize_inline("**0.45^*^**")
        self.assertEqual(
            toks1,
            [
                {"text": "0.45", "bold": True},
                {"text": "*", "bold": True, "vert": "superscript"},
            ],
        )

        toks2 = tab2word.tokenize_inline("**0.32^**^**")
        self.assertEqual(
            toks2,
            [
                {"text": "0.32", "bold": True},
                {"text": "**", "bold": True, "vert": "superscript"},
            ],
        )

        # Verify both HTML and DOCX render bold + superscript star cleanly
        html_inline = tab2word._render_html_inline("**0.45^*^**")
        self.assertEqual(html_inline, "<strong>0.45</strong><sup><strong>*</strong></sup>")

        p = tab2word._build_paragraph("**0.45^*^**", tab2word.TableStyleConfig(), size_pt=10.5)
        runs = p.findall(tab2word._w("r"))
        self.assertEqual(len(runs), 2)
        self.assertEqual(runs[0].find(tab2word._w("t")).text, "0.45")  # type: ignore[union-attr]
        self.assertIsNotNone(runs[0].find(f"{tab2word._w('rPr')}/{tab2word._w('b')}"))
        self.assertEqual(runs[1].find(tab2word._w("t")).text, "*")  # type: ignore[union-attr]
        self.assertIsNotNone(runs[1].find(f"{tab2word._w('rPr')}/{tab2word._w('b')}"))
        va = runs[1].find(f"{tab2word._w('rPr')}/{tab2word._w('vertAlign')}")
        self.assertIsNotNone(va)
        assert va is not None
        self.assertEqual(va.get(tab2word._w("val")), "superscript")


if __name__ == "__main__":
    unittest.main()
