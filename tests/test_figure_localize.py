# -*- coding: utf-8 -*-
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image, ImageDraw

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))

import figure_localize  # noqa: E402


class TestFigureLocalize(unittest.TestCase):
    def test_replacements_and_legend_rows(self):
        try:
            figure_localize.font_path("simhei")
        except RuntimeError as e:
            self.skipTest(str(e))

        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        src = str(Path(tmp.name) / "src.png")
        out = str(Path(tmp.name) / "out.png")

        img = Image.new("RGB", (400, 300), (255, 255, 255))
        d = ImageDraw.Draw(img)
        d.text((40, 40), "Sensitivity", font=figure_localize.font("arial", 20),
               fill=(0, 0, 0))
        d.rectangle([40, 90, 70, 110], fill=(190, 76, 234))
        img.save(src)

        plan = {
            "src": src, "out": out,
            "replacements": [{"bbox": [20, 20, 220, 70], "text": "灵敏度", "size": 20}],
            "legend_rows": [{
                "x": 200, "cover": [190, 80, 360, 130],
                "rows": [
                    {"y": 95, "items": [{"color": [190, 76, 234], "label": "组1"}],
                     "line": {"color": [0, 0, 0], "label": "均值"}},
                    {"y": 115, "items": [{"color": [242, 91, 172], "label": "组2"}],
                     "line": {"color": [255, 0, 0], "label": "中位数"}},
                ],
            }],
        }
        figure_localize.run(plan)

        res = Image.open(out).convert("RGB")
        self.assertEqual(res.getpixel((210, 95)), (190, 76, 234))
        self.assertEqual(res.getpixel((210, 115)), (242, 91, 172))
        self.assertEqual(res.getpixel((200, 30)), (255, 255, 255))


if __name__ == "__main__":
    unittest.main()
