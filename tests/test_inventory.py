# -*- coding: utf-8 -*-
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import pymupdf  # noqa: E402
from inventory import inventory  # noqa: E402


class TestInventory(unittest.TestCase):
    def test_text_pdf(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        pdf = str(Path(tmp.name) / "sample.pdf")
        doc = pymupdf.open()
        page = doc.new_page()
        for i in range(4):
            page.insert_text((72, 72 + 16 * i),
                             f"Figure {i + 1} example caption text " + "x" * 60)
        doc.save(pdf)
        doc.close()

        data = inventory(pdf)
        self.assertEqual(data["pages"], 1)
        self.assertGreater(data["total_chars"], 0)
        self.assertFalse(data["scanned_or_image_based"])


if __name__ == "__main__":
    unittest.main()
