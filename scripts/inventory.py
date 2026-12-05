# -*- coding: utf-8 -*-
"""文献盘点：页数、文本量、图片、图注、扫描版判断。"""
import sys, os, json, re
sys.stdout.reconfigure(encoding="utf-8")
import pymupdf


def inventory(path):
    doc = pymupdf.open(path)
    pages = []
    total_chars = 0
    for i, page in enumerate(doc):
        text = page.get_text()
        total_chars += len(text)
        caps = re.findall(r"(?:Fig\.?|Figure|Table)\s*\d+[^\n]{0,100}", text)
        pages.append({
            "page": i + 1,
            "chars": len(text),
            "images": len(page.get_images(full=True)),
            "captions": [c.strip() for c in caps[:8]],
        })
    scanned = total_chars < 200 * len(doc)
    return {
        "file": os.path.abspath(path),
        "pages": len(doc),
        "total_chars": total_chars,
        "scanned_or_image_based": scanned,
        "page_details": pages,
    }


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("usage: inventory.py <pdf> [out.json]")
    data = inventory(sys.argv[1])
    out = sys.argv[2] if len(sys.argv) > 2 else None
    if out:
        open(out, "w", encoding="utf-8").write(json.dumps(data, ensure_ascii=False, indent=2))
        print("saved", out)
    else:
        print(json.dumps(data, ensure_ascii=False, indent=2))
