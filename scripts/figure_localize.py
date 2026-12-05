# -*- coding: utf-8 -*-
"""按计划本地化图片：覆盖、重排文字、旋转标签、重画图例、补画刻度。

用法：
  python figure_localize.py plan.json

plan.json:
{
  "src": "fig.png",
  "out": "fig_zh.png",
  "compare": "fig_cmp.png",
  "covers": [[x0,y0,x1,y1], ...],
  "replacements": [
    {"bbox":[x0,y0,x1,y1], "text":"组1", "size":22,
     "mode":"center|left|right|rotated", "pad":1, "font":"simhei"}
  ],
  "legends": [
    {"x":629,"y1":44,"y2":68,"xr":835,
     "labels":["组1","均值","组2","中位数"],
     "colors":[[190,76,234],[242,91,172]]}
  ],
  "redraw_ticks": [
    {"cover":[x0,y0,x1,y1], "text":"0.9", "x":64, "y":188,
     "size":20, "anchor":"rm", "font":"arial"}
  ]
}
"""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")
from functools import lru_cache
from PIL import Image, ImageDraw, ImageFont

FONT_FILES = {
    "simhei": ["simhei.ttf", "SimHei.ttf", "NotoSansCJK-Regular.ttc",
               "NotoSansSC-Regular.otf", "SourceHanSansSC-Regular.otf",
               "wqy-zenhei.ttc", "DejaVuSans.ttf"],
    "msyh": ["msyh.ttc", "msyhbd.ttc", "NotoSansCJK-Regular.ttc",
             "NotoSansSC-Regular.otf", "SourceHanSansSC-Regular.otf"],
    "simsun": ["simsun.ttc", "SimSun.ttf", "NotoSerifCJK-Regular.ttc",
               "SourceHanSerifSC-Regular.otf", "DejaVuSerif.ttf"],
    "arial": ["arial.ttf", "Arial.ttf", "LiberationSans-Regular.ttf",
              "DejaVuSans.ttf"],
}


def _font_dirs():
    dirs = []
    env = os.environ.get("TRANSLATE_PAPER_FONTS")
    if env:
        dirs.append(env)
    if os.name == "nt":
        dirs.append(r"C:\Windows\Fonts")
    elif sys.platform == "darwin":
        dirs += ["/System/Library/Fonts", "/Library/Fonts",
                 os.path.expanduser("~/Library/Fonts")]
    else:
        dirs += ["/usr/share/fonts", "/usr/local/share/fonts",
                 os.path.expanduser("~/.fonts"),
                 os.path.expanduser("~/.local/share/fonts")]
    return [d for d in dirs if d and os.path.isdir(d)]


@lru_cache(maxsize=1)
def _font_index():
    index = {}
    for root in _font_dirs():
        for dirpath, _, files in os.walk(root):
            for fn in files:
                index.setdefault(fn.lower(), os.path.join(dirpath, fn))
    return index


@lru_cache(maxsize=None)
def font_path(name):
    index = _font_index()
    for fn in FONT_FILES.get(name, []):
        p = index.get(fn.lower())
        if p:
            return p
    raise RuntimeError(
        f"未找到字体 {name}。请安装中文字体，或设置 TRANSLATE_PAPER_FONTS "
        f"指向字体目录（当前查找：{', '.join(_font_dirs())}）")


def font(name, size):
    return ImageFont.truetype(font_path(name), size)


class Localizer:
    def __init__(self, path):
        self.img = Image.open(path).convert("RGB")
        self.draw = ImageDraw.Draw(self.img)

    def cover(self, b, pad=1):
        self.draw.rectangle([b[0] - pad, b[1] - pad, b[2] + pad, b[3] + pad],
                            fill=(255, 255, 255))

    def put(self, b, text, size=22, mode="center", pad=1, fname="simhei"):
        self.cover(b, pad)
        f = font(fname, size)
        if mode == "center":
            x, y, anchor = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2, "mm"
        elif mode == "left":
            x, y, anchor = b[0], (b[1] + b[3]) / 2, "lm"
        elif mode == "right":
            x, y, anchor = b[2], (b[1] + b[3]) / 2, "rm"
        elif mode == "rotated":
            self._rotated(b, text, size, fname)
            return
        else:
            raise ValueError(mode)
        self.draw.text((x, y), text, font=f, fill=(0, 0, 0), anchor=anchor)

    def _rotated(self, b, text, size, fname):
        f = font(fname, size)
        bb = f.getbbox(text)
        tw, th = bb[2] - bb[0], bb[3] - bb[1]
        layer = Image.new("RGBA", (tw + 6, th + 6), (0, 0, 0, 0))
        d = ImageDraw.Draw(layer)
        d.text((3 - bb[0], 3 - bb[1]), text, font=f, fill=(0, 0, 0, 255))
        layer = layer.rotate(90, expand=True)
        cx, cy = (b[0] + b[2]) / 2, (b[1] + b[3]) / 2
        self.img.paste(layer, (int(cx - layer.width / 2),
                               int(cy - layer.height / 2)), layer)

    def legend(self, spec):
        x = spec["x"]; y1 = spec["y1"]; y2 = spec["y2"]; xr = spec["xr"]
        g1, mean, g2, median = spec.get("labels", ["组1", "均值", "组2", "中位数"])
        c1 = tuple(spec.get("colors", [[190, 76, 234], [242, 91, 172]])[0])
        c2 = tuple(spec.get("colors", [[190, 76, 234], [242, 91, 172]])[1])
        f20, f18 = font("simhei", 20), font("simhei", 18)
        self.draw.rectangle([x - 2, y1 - 3, xr, y2 + 18], fill=(255, 255, 255))
        self.draw.rectangle([x, y1, x + 29, y1 + 17], fill=c1, outline=(0, 0, 0), width=1)
        self.draw.text((x + 34, y1 + 9), g1, font=f20, fill=(0, 0, 0), anchor="lm")
        self.draw.line([(x + 100, y1 + 9), (x + 125, y1 + 9)], fill=(0, 0, 0), width=2)
        self.draw.text((x + 132, y1 + 9), mean, font=f18, fill=(0, 0, 0), anchor="lm")
        self.draw.rectangle([x, y2, x + 29, y2 + 16], fill=c2, outline=(0, 0, 0), width=1)
        self.draw.text((x + 34, y2 + 8), g2, font=f20, fill=(0, 0, 0), anchor="lm")
        self.draw.line([(x + 100, y2 + 8), (x + 125, y2 + 8)], fill=(255, 0, 0), width=2)
        self.draw.text((x + 132, y2 + 8), median, font=f18, fill=(0, 0, 0), anchor="lm")

    def legend_rows(self, spec):
        """通用多行图例：每行若干色块 + 可选均值/中位数线。

        spec:
        {"x":108, "cover":[x0,y0,x1,y1],
         "rows":[{"y":53,
                  "items":[{"color":[190,76,234],"label":"组1"},
                           {"color":[243,90,172],"label":"组3"}],
                  "line":{"color":[0,0,0],"label":"均值"}},
                 ...],
         "layout":{"swatch_w":26,"swatch_h":17,"text_dx":31,"item_gap":92,
                   "line_dx":196,"line_len":23,"label_dx":5,"font_size":19}}
        """
        if spec.get("cover"):
            self.draw.rectangle(spec["cover"], fill=(255, 255, 255))
        lay = spec.get("layout", {})
        sw = lay.get("swatch_w", 26)
        sh = lay.get("swatch_h", 17)
        text_dx = lay.get("text_dx", 31)
        item_gap = lay.get("item_gap", 92)
        line_dx = lay.get("line_dx", 196)
        line_len = lay.get("line_len", 23)
        label_dx = lay.get("label_dx", 5)
        f = font("simhei", lay.get("font_size", 19))
        x = spec["x"]
        for row in spec["rows"]:
            y = row["y"]
            for k, item in enumerate(row.get("items", [])):
                ix = x + k * item_gap
                self.draw.rectangle([ix, y - sh // 2, ix + sw, y + sh // 2],
                                    fill=tuple(item["color"]), outline=(0, 0, 0), width=1)
                self.draw.text((ix + text_dx, y), item["label"], font=f,
                               fill=(0, 0, 0), anchor="lm")
            line = row.get("line")
            if line:
                self.draw.line([(x + line_dx, y), (x + line_dx + line_len, y)],
                               fill=tuple(line.get("color", [0, 0, 0])), width=2)
                self.draw.text((x + line_dx + line_len + label_dx, y), line["label"],
                               font=f, fill=(0, 0, 0), anchor="lm")

    def tick(self, spec):
        self.cover(spec["cover"])
        f = font(spec.get("font", "arial"), spec.get("size", 20))
        self.draw.text((spec["x"], spec["y"]), spec["text"], font=f,
                       fill=(0, 0, 0), anchor=spec.get("anchor", "rm"))

    def save(self, out, compare=None, src=None):
        self.img.save(out)
        if compare and src:
            orig = Image.open(src).convert("RGB")
            w, h = orig.size
            gap = 24
            cmp = Image.new("RGB", (w, h * 2 + gap), (255, 255, 255))
            cmp.paste(orig, (0, 0))
            cmp.paste(self.img, (0, h + gap))
            d = ImageDraw.Draw(cmp)
            d.text((10, h + 2), "↑ 原文    ↓ 译文",
                   font=font("simhei", 30), fill=(180, 0, 0))
            cmp.save(compare)


def run(plan):
    loc = Localizer(plan["src"])
    for b in plan.get("covers", []):
        loc.cover(b)
    for r in plan.get("replacements", []):
        loc.put(r["bbox"], r["text"], r.get("size", 22), r.get("mode", "center"),
                r.get("pad", 1), r.get("font", "simhei"))
    for spec in plan.get("legends", []):
        loc.legend(spec)
    for spec in plan.get("legend_rows", []):
        loc.legend_rows(spec)
    for spec in plan.get("redraw_ticks", []):
        loc.tick(spec)
    loc.save(plan["out"], plan.get("compare"), plan["src"])


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("usage: figure_localize.py plan.json")
    run(json.load(open(sys.argv[1], encoding="utf-8")))
    print("done")
