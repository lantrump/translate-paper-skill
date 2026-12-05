# -*- coding: utf-8 -*-
import copy
import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import build_docx  # noqa: E402
from docx import Document  # noqa: E402

SPEC = {
    "config": {
        "page_width_cm": 21.0,
        "page_height_cm": 29.7,
        "margin_tb": 2.54,
        "margin_lr": 3.0,
        "body_east": "宋体",
        "body_ascii": "Times New Roman",
        "body_size": 12,
        "line_spacing": 1.0,
        "first_line_indent_chars": 2,
        "heading_east": "黑体",
        "heading_bold": True,
        "h1_size": 14,
        "h2_size": 12,
        "h3_size": 12,
        "title_size": 18,
        "title_bold": True,
        "author_size": 14,
        "author_bold": False,
        "header": "测试页眉",
        "header_size": 10.5,
        "footer_size": 10.5,
        "page_start": 1,
        "table_style": "three_line",
        "table_size": 10,
        "table_header_bold": True,
        "figure_width_cm": 15.0,
        "caption_size": 10.5,
        "caption_bold": True,
        "note_size": 10.5,
        "reference_size": 10.5,
        "reference_hang_cm": 0.74,
    },
    "meta": {"title": "示例标题", "authors": "Author A", "affiliations": "（单位）"},
    "blocks": [
        {"type": "paragraph", "text": "左对齐段落。", "align": "left", "indent": False},
        {"type": "table", "caption": "表1 测试表",
         "header": ["因素", "指标", "组1", "组2"],
         "rows": [["A", "N", "25", "25"],
                  ["", "长标签\n（第二行）", "9/16", "14/11"]],
         "widths_cm": [2.5, 4.2, 3.0, 3.0]},
        {"type": "note", "text": "注：N为样本量。"},
        {"type": "reference", "heading": "参考文献",
         "items": ["Author A, Author B. A sample reference[J]. Journal, 2022, 1: 1-10."]},
    ],
}


class TestBuildDocx(unittest.TestCase):
    def _build(self, with_equation=False):
        spec = copy.deepcopy(SPEC)
        if with_equation:
            spec["blocks"].insert(
                1, {"type": "equation", "latex": "\\mathrm{Sen}=\\frac{TP}{TP+FN}",
                    "number": "（1）"})
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        spec["out"] = os.path.join(tmp.name, "out.docx")
        build_docx.build(spec)
        return Document(spec["out"])

    def test_structure_and_new_features(self):
        doc = self._build()
        text = "\n".join(p.text for p in doc.paragraphs)
        self.assertIn("示例标题", text)
        self.assertIn("参考文献", text)
        self.assertIn("Author A", text)

        self.assertEqual(len(doc.tables), 1)
        table = doc.tables[0]
        self.assertEqual(len(table.rows), 3)
        self.assertIn("第二行", table.rows[2].cells[1].text)
        self.assertIn("tblLayout", table._tbl.xml)

        ref_p = next(p for p in doc.paragraphs if "sample reference" in p.text)
        self.assertLess(ref_p.paragraph_format.first_line_indent.cm, 0)

        note_p = next(p for p in doc.paragraphs if p.text.startswith("注："))
        self.assertAlmostEqual(note_p.runs[0].font.size.pt, 10.5)

        left_p = next(p for p in doc.paragraphs if p.text.startswith("左对齐段落"))
        fli = left_p.paragraph_format.first_line_indent
        self.assertTrue(fli is None or fli.cm == 0)

    def test_missing_format_key_raises(self):
        spec = copy.deepcopy(SPEC)
        del spec["config"]["body_size"]
        with self.assertRaises(ValueError) as ctx:
            build_docx.build(spec)
        self.assertIn("body_size", str(ctx.exception))

    def test_equation_omml_if_pandoc(self):
        try:
            build_docx.find_pandoc()
        except RuntimeError:
            self.skipTest("pandoc 不可用")
        doc = self._build(with_equation=True)
        self.assertTrue(any("oMath" in p._p.xml for p in doc.paragraphs))


if __name__ == "__main__":
    unittest.main()
