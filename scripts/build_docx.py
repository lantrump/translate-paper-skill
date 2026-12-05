# -*- coding: utf-8 -*-
"""按 JSON 规格生成译文 Word。格式全部来自 spec.config，无内置默认。

缺少任何格式项都会报错——格式必须先由用户提供或确认。
用法：python build_docx.py spec.json

spec.json 结构见 examples/spec-minimal.json。支持：
title / authors / heading / paragraph / abstract / keywords /
figure / table / note / equation / reference / source / pagebreak
"""
import sys, os, json, re, subprocess, tempfile, zipfile, shutil
sys.stdout.reconfigure(encoding="utf-8")
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree

CJK = r"\u4e00-\u9fff\u3000-\u303f"

REQUIRED_CONFIG = {
    "page_width_cm": "纸张宽度（cm）",
    "page_height_cm": "纸张高度（cm）",
    "margin_tb": "上下页边距（cm）",
    "margin_lr": "左右页边距（cm）",
    "body_east": "正文中文字体",
    "body_ascii": "正文西文字体",
    "body_size": "正文字号（pt）",
    "line_spacing": "正文行距（倍数）",
    "first_line_indent_chars": "首行缩进（字符数，0 为不缩进）",
    "heading_east": "标题中文字体",
    "heading_bold": "标题是否加粗",
    "h1_size": "一级标题字号（pt）",
    "h2_size": "二级标题字号（pt）",
    "h3_size": "三级标题字号（pt）",
    "title_size": "论文标题字号（pt）",
    "title_bold": "论文标题是否加粗",
    "author_size": "作者字号（pt）",
    "author_bold": "作者是否加粗",
    "header": "页眉文字（可为空字符串）",
    "header_size": "页眉字号（pt）",
    "footer_size": "页码字号（pt）",
    "page_start": "页码起始值",
    "table_style": "表格线样式（three_line / grid）",
    "table_size": "表格文字字号（pt）",
    "table_header_bold": "表头是否加粗",
    "figure_width_cm": "图片默认宽度（cm）",
    "caption_size": "图题表题字号（pt）",
    "caption_bold": "图题表题是否加粗",
    "note_size": "表注字号（pt）",
    "reference_size": "参考文献字号（pt）",
    "reference_hang_cm": "参考文献悬挂缩进（cm）",
}


def validate_config(cfg):
    missing = [f"{k}（{desc}）" for k, desc in REQUIRED_CONFIG.items()
               if k not in cfg]
    if missing:
        raise ValueError(
            "spec.config 缺少格式项，未生成 Word：\n  - "
            + "\n  - ".join(missing)
            + "\n格式必须先由用户提供或确认（模板 / 格式要求 / 我方提案经确认）。"
        )
    if cfg["table_style"] not in ("three_line", "grid"):
        raise ValueError("table_style 只支持 three_line / grid")


def norm(s):
    """删除中文与英文/数字之间的半角空格；纯英文内部空格保留。"""
    s = re.sub(rf"(?<=[{CJK}])\s+(?=[A-Za-z0-9])", "", s)
    s = re.sub(rf"(?<=[A-Za-z0-9])\s+(?=[{CJK}])", "", s)
    return s


def no_autospace(p):
    pPr = p._p.get_or_add_pPr()
    for tag in ("w:autoSpaceDE", "w:autoSpaceDN"):
        el = pPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            pPr.append(el)
        el.set(qn("w:val"), "0")


def set_font(run, east, ascii_font, size, bold=False):
    run.font.name = ascii_font
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), ascii_font)
    rFonts.set(qn("w:hAnsi"), ascii_font)
    rFonts.set(qn("w:eastAsia"), east)
    run.font.size = Pt(size)
    run.font.bold = bold


def add_page_field(paragraph, east, ascii_font, size):
    run = paragraph.add_run()
    set_font(run, east, ascii_font, size)
    b = OxmlElement("w:fldChar"); b.set(qn("w:fldCharType"), "begin")
    i = OxmlElement("w:instrText"); i.set(qn("xml:space"), "preserve"); i.text = " PAGE "
    e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), "end")
    run._r.append(b); run._r.append(i); run._r.append(e)


def find_pandoc():
    """查找 pandoc：PANDOC_PATH > PATH > 常见安装位置。"""
    env = os.environ.get("PANDOC_PATH")
    if env and os.path.exists(env):
        return env
    p = shutil.which("pandoc")
    if p:
        return p
    candidates = [
        r"C:\Program Files\Pandoc\pandoc.exe",
        "/usr/local/bin/pandoc",
        "/opt/homebrew/bin/pandoc",
        "/usr/bin/pandoc",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    raise RuntimeError("未找到 pandoc：请安装并加入 PATH，或设置 PANDOC_PATH")


def latex_to_omml(latex):
    """用 pandoc 生成含公式的 docx，抽出 m:oMath。"""
    pandoc = find_pandoc()
    with tempfile.TemporaryDirectory() as d:
        md = os.path.join(d, "eq.md")
        dx = os.path.join(d, "eq.docx")
        with open(md, "w", encoding="utf-8") as f:
            f.write("$$" + latex + "$$")
        subprocess.run([pandoc, md, "-o", dx], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        with zipfile.ZipFile(dx) as z:
            root = etree.fromstring(z.read("word/document.xml"))
    ns = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
    node = root.find(".//m:oMath", ns)
    if node is None:
        raise RuntimeError("no oMath generated")
    return etree.fromstring(etree.tostring(node))


def para(doc, text, cfg, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent=True,
         before=0, after=0, normalize=True):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = cfg["line_spacing"]
    if indent and cfg["first_line_indent_chars"]:
        pf.first_line_indent = Pt(cfg["body_size"] * cfg["first_line_indent_chars"])
    no_autospace(p)
    r = p.add_run(norm(text) if normalize else text)
    set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["body_size"])
    return p


def heading(doc, text, level, cfg):
    sizes = {1: cfg["h1_size"], 2: cfg["h2_size"], 3: cfg["h3_size"]}
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.space_before = Pt(12)
    pf.space_after = Pt(0)
    pf.line_spacing = cfg["line_spacing"]
    no_autospace(p)
    r = p.add_run(text)  # 标题编号后的空格保留
    set_font(r, cfg["heading_east"], cfg["body_ascii"],
             sizes.get(level, cfg["h3_size"]), cfg["heading_bold"])
    return p


def add_cell_text(p, text, cfg, size, bold=False):
    """单元格文字；支持 \n 手动换行。"""
    parts = str(text).split("\n")
    for i, part in enumerate(parts):
        r = p.add_run(norm(part))
        set_font(r, cfg["body_east"], cfg["body_ascii"], size, bold)
        if i < len(parts) - 1:
            r.add_break()


def write_table(doc, header, rows, widths_cm, cfg):
    table = doc.add_table(rows=1 + len(rows), cols=len(header))
    table.alignment = 1
    tblPr = table._tbl.tblPr

    if cfg["table_style"] == "three_line":
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "nil")
            borders.append(el)
        tblPr.append(borders)
    else:  # grid
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "4")
            el.set(qn("w:color"), "000000")
            borders.append(el)
        tblPr.append(borders)

    def cell_border(cell, edge, sz):
        tcPr = cell._tc.get_or_add_tcPr()
        tcB = tcPr.find(qn("w:tcBorders"))
        if tcB is None:
            tcB = OxmlElement("w:tcBorders")
            tcPr.append(tcB)
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:color"), "000000")
        tcB.append(el)

    for j, h in enumerate(header):
        cell = table.rows[0].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        add_cell_text(p, h, cfg, cfg["table_size"], cfg["table_header_bold"])
        if cfg["table_style"] == "three_line":
            cell_border(cell, "top", 12)
            cell_border(cell, "bottom", 8)
    for i, row in enumerate(rows, 1):
        for j, val in enumerate(row):
            cell = table.rows[i].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            add_cell_text(p, val, cfg, cfg["table_size"])
            if cfg["table_style"] == "three_line" and i == len(rows):
                cell_border(cell, "bottom", 12)
    if widths_cm:
        table.autofit = False  # 固定列宽，否则 Word 会按内容重排
        for j, w in enumerate(widths_cm):
            table.columns[j].width = Cm(w)
            for row in table.rows:
                row.cells[j].width = Cm(w)
    return table


def build(spec):
    cfg = spec.get("config")
    if not isinstance(cfg, dict):
        raise ValueError("spec 缺少 config：格式必须先由用户提供或确认。")
    validate_config(cfg)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(cfg["page_width_cm"]), Cm(cfg["page_height_cm"])
    sec.top_margin = sec.bottom_margin = Cm(cfg["margin_tb"])
    sec.left_margin = sec.right_margin = Cm(cfg["margin_lr"])

    # 页码起点
    pgn = OxmlElement("w:pgNumType")
    pgn.set(qn("w:start"), str(cfg["page_start"]))
    sec._sectPr.append(pgn)

    # 页眉
    hp = sec.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    no_autospace(hp)
    r = hp.add_run(norm(cfg["header"]))
    set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["header_size"])

    # 页脚页码
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_field(fp, cfg["body_east"], cfg["body_ascii"], cfg["footer_size"])

    meta = spec.get("meta", {})
    if meta.get("title"):
        p = para(doc, meta["title"], cfg, WD_ALIGN_PARAGRAPH.CENTER, False,
                 before=12, after=0)
        r = p.runs[0]
        set_font(r, cfg["heading_east"], cfg["body_ascii"],
                 cfg["title_size"], cfg["title_bold"])

    if meta.get("authors"):
        p = para(doc, meta["authors"], cfg, WD_ALIGN_PARAGRAPH.CENTER, False,
                 before=0, after=0)
        set_font(p.runs[0], cfg["heading_east"], cfg["body_ascii"],
                 cfg["author_size"], cfg["author_bold"])
        if meta.get("affiliations"):
            p.runs[0].add_break()
            r2 = p.add_run(norm(meta["affiliations"]))
            set_font(r2, cfg["heading_east"], cfg["body_ascii"],
                     cfg["author_size"], cfg["author_bold"])

    for b in spec.get("blocks", []):
        t = b["type"]
        if t == "heading":
            heading(doc, b["text"], b.get("level", 1), cfg)
        elif t == "paragraph":
            al = (WD_ALIGN_PARAGRAPH.LEFT if b.get("align") == "left"
                  else WD_ALIGN_PARAGRAPH.JUSTIFY)
            para(doc, b["text"], cfg, align=al, indent=b.get("indent", True))
        elif t == "abstract":
            p = doc.add_paragraph()
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            if cfg["first_line_indent_chars"]:
                p.paragraph_format.first_line_indent = Pt(
                    cfg["body_size"] * cfg["first_line_indent_chars"])
            p.paragraph_format.line_spacing = cfg["line_spacing"]
            no_autospace(p)
            r = p.add_run(norm(b.get("label", "")))
            set_font(r, cfg["heading_east"], cfg["body_ascii"], cfg["body_size"])
            r = p.add_run(norm(b["text"]))
            set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["body_size"])
        elif t == "keywords":
            p = doc.add_paragraph()
            if cfg["first_line_indent_chars"]:
                p.paragraph_format.first_line_indent = Pt(
                    cfg["body_size"] * cfg["first_line_indent_chars"])
            p.paragraph_format.line_spacing = cfg["line_spacing"]
            no_autospace(p)
            r = p.add_run(b.get("label", "关键词："))
            set_font(r, cfg["heading_east"], cfg["body_ascii"], cfg["body_size"])
            r = p.add_run(norm(b["text"]))
            set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["body_size"])
        elif t == "figure":
            p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(0)
            p.add_run().add_picture(
                b["path"], width=Cm(b.get("width_cm", cfg["figure_width_cm"])))
            if b.get("caption"):
                cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.paragraph_format.space_after = Pt(6)
                no_autospace(cp)
                r = cp.add_run(b["caption"])
                set_font(r, cfg["body_east"], cfg["body_ascii"],
                         cfg["caption_size"], cfg["caption_bold"])
        elif t == "table":
            if b.get("page_break_before"):
                doc.add_page_break()
            if b.get("caption"):
                cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.paragraph_format.keep_with_next = True
                no_autospace(cp)
                r = cp.add_run(b["caption"])
                set_font(r, cfg["body_east"], cfg["body_ascii"],
                         cfg["caption_size"], cfg["caption_bold"])
            t1 = write_table(doc, b["header"], b["rows"], b.get("widths_cm"), cfg)
            for ri, row in enumerate(t1.rows):
                trPr = row._tr.get_or_add_trPr()
                cs = OxmlElement("w:cantSplit")
                trPr.append(cs)
                if ri < len(t1.rows) - 1:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            p.paragraph_format.keep_with_next = True
        elif t == "note":
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.first_line_indent = Pt(0)
            pf.space_before = Pt(2)
            pf.space_after = Pt(6)
            pf.line_spacing = cfg["line_spacing"]
            no_autospace(p)
            r = p.add_run(b["text"])
            set_font(r, cfg["body_east"], cfg["body_ascii"],
                     b.get("size", cfg["note_size"]))
        elif t == "reference":
            if b.get("heading"):
                hp = doc.add_paragraph()
                hp.paragraph_format.space_before = Pt(12)
                hp.paragraph_format.space_after = Pt(6)
                hp.paragraph_format.line_spacing = cfg["line_spacing"]
                no_autospace(hp)
                hr = hp.add_run(b["heading"])
                set_font(hr, cfg["heading_east"], cfg["body_ascii"],
                         cfg["h1_size"], cfg["heading_bold"])
            hang = b.get("left_indent_cm", cfg["reference_hang_cm"])
            for item in (b.get("items") or [b.get("text", "")]):
                p = doc.add_paragraph()
                pf = p.paragraph_format
                pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.space_before = Pt(0)
                pf.space_after = Pt(0)
                pf.line_spacing = cfg["line_spacing"]
                pf.left_indent = Cm(hang)
                pf.first_line_indent = Cm(-hang)
                no_autospace(p)
                r = p.add_run(item)
                set_font(r, cfg["body_east"], cfg["body_ascii"],
                         b.get("size", cfg["reference_size"]))
        elif t == "equation":
            p = doc.add_paragraph()
            p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            if cfg["first_line_indent_chars"]:
                p.paragraph_format.first_line_indent = Pt(
                    cfg["body_size"] * cfg["first_line_indent_chars"])
            p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(0)
            no_autospace(p)
            try:
                omml = latex_to_omml(b["latex"])
                p._p.append(omml)
            except Exception as e:
                r = p.add_run(b["latex"])
                set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["body_size"])
                print("WARN equation OMML failed:", e, file=sys.stderr)
            # 编号靠右，对齐到版心右边界（随页边距变化）
            content_width = cfg["page_width_cm"] - 2 * cfg["margin_lr"]
            p.paragraph_format.tab_stops.add_tab_stop(
                Cm(content_width), WD_TAB_ALIGNMENT.RIGHT)
            r = p.add_run("\t" + b.get("number", ""))
            set_font(r, cfg["body_east"], cfg["body_ascii"], cfg["body_size"])
        elif t == "source":
            para(doc, b["text"], cfg, indent=False, before=12, after=0)
        elif t == "pagebreak":
            doc.add_page_break()

    doc.save(spec["out"])
    print("saved", spec["out"])


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit("usage: build_docx.py spec.json")
    spec = json.load(open(sys.argv[1], encoding="utf-8"))
    build(spec)
