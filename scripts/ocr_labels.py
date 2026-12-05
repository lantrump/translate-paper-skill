# -*- coding: utf-8 -*-
"""图内文字定位：输出 [x0,y0,x1,y1] + 文本 + 置信度，供 localize_figure 使用。

依赖 rapidocr_onnxruntime。若不在当前环境，可：
  pip install --target <临时目录> rapidocr_onnxruntime
并设置 OCR_LIBS 环境变量指向该目录。
"""
import sys, os, json
sys.stdout.reconfigure(encoding="utf-8")

libs = os.environ.get("OCR_LIBS")
if libs:
    sys.path.insert(0, libs)

try:
    from rapidocr_onnxruntime import RapidOCR
except ImportError as e:
    raise SystemExit("缺少 rapidocr_onnxruntime；见脚本顶部说明") from e


def ocr(image_path):
    engine = RapidOCR()
    result, _ = engine(image_path)
    out = []
    for box, text, score in result or []:
        xs = [p[0] for p in box]
        ys = [p[1] for p in box]
        out.append({
            "bbox": [round(min(xs)), round(min(ys)), round(max(xs)), round(max(ys))],
            "text": text,
            "score": round(float(score), 3),
        })
    out.sort(key=lambda d: (d["bbox"][1], d["bbox"][0]))
    return out


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("usage: ocr_labels.py <image> [out.json]")
    data = ocr(sys.argv[1])
    out = sys.argv[2] if len(sys.argv) > 2 else None
    if out:
        open(out, "w", encoding="utf-8").write(json.dumps(data, ensure_ascii=False, indent=2))
        print("saved", out)
    else:
        print(json.dumps(data, ensure_ascii=False, indent=2))
