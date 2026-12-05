# -*- coding: utf-8 -*-
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "scripts" / "probe_figure.py"


class TestProbeFigure(unittest.TestCase):
    def test_reports_axes_and_color_rows(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        img_path = str(Path(tmp.name) / "fig.png")
        img = Image.new("RGB", (300, 200), (255, 255, 255))
        d = ImageDraw.Draw(img)
        d.line([(20, 100), (280, 100)], fill=(0, 0, 0), width=2)
        d.line([(150, 10), (150, 190)], fill=(0, 0, 0), width=2)
        d.rectangle([30, 30, 60, 50], fill=(190, 76, 234))
        img.save(img_path)

        out = subprocess.run(
            [sys.executable, str(SCRIPT), img_path, "--colors", "190,76,234"],
            capture_output=True, text=True, encoding="utf-8", check=True).stdout
        self.assertIn("size: 300 x 200", out)
        self.assertIn("axes rows", out)
        self.assertIn("rows 30-50", out)


if __name__ == "__main__":
    unittest.main()
