#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""体检 Word 文档：输出 JSON，供 AI 提问前掌握客观情况。

用法：
    python inspect_docx.py <file.docx> [--json]

输出字段：
    path, ok, error, kind, paragraphs, chars, tables, tableRows, images, math,
    fonts{名称:次数}, sizes{字号:次数}, lineSpacings{}, aligns{},
    margins{top,bottom,left,right},
    headings[{index,text,style}], captions[{index,text}],
    coverEndIndex, tocIndex, refsIndex, appendixIndex, imageOnly
"""
import json
import os
import re
import sys
import zipfile
from collections import Counter

try:
    from docx import Document
    from docx.shared import Pt
except Exception as e:  # pragma: no cover
    print(json.dumps({"ok": False, "error": "python-docx 不可用: %s" % e}, ensure_ascii=False))
    sys.exit(2)

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

HEADING_RE = re.compile(
    r"^\s*(?:"
    r"第[一二三四五六七八九十百零〇\d]+[章节篇]"
    r"|[一二三四五六七八九十]+[、.．]"
    r"|（[一二三四五六七八九十]+）"
    r"|\d+(?:\.\d+)*[、.．]?\s*\S"
    r")\s*\S"
)
CAPTION_RE = re.compile(r"^\s*(图|表|Figure|Table|Fig\.)\s*[\d一二三四五六七八九十]")
TOC_WORDS = ("目录", "目 录", "Contents", "CONTENTS")
REFS_WORDS = ("参考文献", "References", "REFERENCES", "文献引用")
APPENDIX_WORDS = ("附录", "致谢", "Appendix", "Acknowledgements", "声明")


def norm_font(v):
    return (v or "").strip() or "(未设置)"


def para_text(p):
    return "".join(r.text or "" for r in p.runs)


def style_name(p):
    try:
        return (p.style.name or "") if p.style is not None else ""
    except Exception:
        return ""


def is_style_heading(p):
    s = style_name(p).lower()
    return ("heading" in s) or ("标题" in s)


def count_images(doc):
    """统计 document.xml 里的 drawing/pict 数量。"""
    n = 0
    try:
        body = doc.element.body
        n = len(body.findall(".//" + W_NS + "drawing")) + len(body.findall(".//" + W_NS + "pict"))
    except Exception:
        pass
    return n


def count_math(doc):
    try:
        return len(doc.element.body.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"))
    except Exception:
        return 0


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    if not args:
        print(json.dumps({"ok": False, "error": "用法: inspect_docx.py <file.docx>"}, ensure_ascii=False))
        sys.exit(2)
    path = os.path.abspath(args[0])

    if not os.path.isfile(path):
        print(json.dumps({"ok": False, "error": "文件不存在: %s" % path}, ensure_ascii=False))
        sys.exit(2)
    ext = os.path.splitext(path)[1].lower()
    if ext == ".doc":
        print(json.dumps({"ok": False, "kind": "legacy-doc",
                          "error": "这是旧版 .doc，请先用 LibreOffice 转成 .docx 再体检",
                          "hint": 'soffice --headless --convert-to docx "%s"' % path}, ensure_ascii=False))
        sys.exit(0)
    if ext != ".docx":
        print(json.dumps({"ok": False, "error": "只支持 .docx（当前 %s）" % ext}, ensure_ascii=False))
        sys.exit(2)

    try:
        doc = Document(path)
    except Exception as e:
        print(json.dumps({"ok": False, "error": "无法打开文档: %s" % e}, ensure_ascii=False))
        sys.exit(2)

    fonts = Counter()
    sizes = Counter()
    lines = Counter()
    aligns = Counter()
    chars = 0
    paras = list(doc.paragraphs)
    headings, captions = [], []
    cover_end = None
    toc_index = None
    refs_index = None
    appendix_index = None

    for idx, p in enumerate(paras):
        txt = para_text(p).strip()
        chars += len(txt)
        pf = p.paragraph_format
        if pf.line_spacing is not None:
            lines[str(pf.line_spacing)] += 1
        if pf.alignment is not None:
            aligns[str(pf.alignment).split(".")[-1]] += 1
        for r in p.runs:
            if not (r.text or "").strip():
                continue
            fonts[norm_font(r.font.name)] += 1
            try:
                ea = r._element.rPr.rFonts.get(W_NS + "eastAsia")
            except Exception:
                ea = None
            if ea:
                fonts[norm_font(ea)] += 1
            if r.font.size is not None:
                sizes[str(round(r.font.size.pt, 2))] += 1
        if not txt:
            continue
        if is_style_heading(p) or (len(txt) <= 40 and HEADING_RE.match(txt)):
            headings.append({"index": idx, "text": txt[:40], "style": style_name(p)})
            if cover_end is None and (is_style_heading(p) or re.match(r"^\s*(第[一二三四五六七八九十]+[章节]|[一二三四五六七八九十]+、)", txt)):
                cover_end = idx
        # 参考文献 / 附录 与标题判定解耦（普通段落也可能命中）
        if refs_index is None and any(txt.startswith(w) for w in REFS_WORDS):
            refs_index = idx
        if appendix_index is None and any(txt.startswith(w) for w in APPENDIX_WORDS):
            appendix_index = idx
        if toc_index is None and txt.replace(" ", "") in [w.replace(" ", "") for w in TOC_WORDS]:
            toc_index = idx
        if CAPTION_RE.match(txt) or (len(txt) <= 60 and txt.startswith(("图", "表")) and "。" not in txt):
            captions.append({"index": idx, "text": txt[:50]})

    margins = {}
    try:
        sec = doc.sections[0]
        margins = {
            "top": round(sec.top_margin.cm, 2) if sec.top_margin else None,
            "bottom": round(sec.bottom_margin.cm, 2) if sec.bottom_margin else None,
            "left": round(sec.left_margin.cm, 2) if sec.left_margin else None,
            "right": round(sec.right_margin.cm, 2) if sec.right_margin else None,
        }
    except Exception:
        pass

    tables = []
    for t in doc.tables:
        try:
            tables.append({"rows": len(t.rows), "cols": len(t.columns),
                           "paras": sum(len(c.paragraphs) for row in t.rows for c in row.cells)})
        except Exception:
            tables.append({"rows": -1, "cols": -1, "paras": -1})

    images = count_images(doc)
    mathn = count_math(doc)
    image_only = (chars < 30 and images > 0)

    # ---- 样式汇总（对话提问时用来报"现状"）----
    def _style_of(p):
        r = next((x for x in p.runs if (x.text or "").strip()), None)
        d = {"font": None, "size": None, "bold": None}
        if r is not None:
            d["font"] = norm_font(r.font.name)
            try:
                ea = r._element.rPr.rFonts.get(W_NS + "eastAsia")
                if ea:
                    d["font"] = norm_font(ea)
            except Exception:
                pass
            d["size"] = round(r.font.size.pt, 1) if r.font.size else None
            d["bold"] = bool(r.font.bold)
        return d

    b_fonts, b_sizes, b_lines, b_aligns, b_indents = Counter(), Counter(), Counter(), Counter(), Counter()
    h_sizes, h_bold, h_aligns, h_fonts = Counter(), 0, Counter(), Counter()
    c_sizes, c_bold, c_aligns = Counter(), 0, Counter()
    heading_idx = {h["index"] for h in headings}
    caption_idx = {c["index"] for c in captions}

    for idx, p in enumerate(paras):
        txt = para_text(p).strip()
        if not txt:
            continue
        st = _style_of(p)
        pf = p.paragraph_format
        al = str(p.alignment).split(".")[-1] if p.alignment is not None else None
        if idx in heading_idx:
            if st["size"]:
                h_sizes[str(st["size"])] += 1
            if st["bold"]:
                h_bold += 1
            if st["font"]:
                h_fonts[st["font"]] += 1
            if al:
                h_aligns[al] += 1
        elif idx in caption_idx:
            if st["size"]:
                c_sizes[str(st["size"])] += 1
            if st["bold"]:
                c_bold += 1
            if al:
                c_aligns[al] += 1
        else:
            if st["font"]:
                b_fonts[st["font"]] += 1
            if st["size"]:
                b_sizes[str(st["size"])] += 1
            if pf.line_spacing is not None:
                b_lines[str(pf.line_spacing)] += 1
            if al:
                b_aligns[al] += 1
            try:
                ind = pf.first_line_indent
                if ind is not None:
                    b_indents[str(round(ind.pt / float(st["size"]), 1)) if st["size"] else "unknown"] += 1
            except Exception:
                pass

    result = {
        "ok": True,
        "path": path,
        "kind": "docx",
        "paragraphs": len(paras),
        "chars": chars,
        "tables": len(tables),
        "tableRows": [x["rows"] for x in tables],
        "tableDetail": tables,
        "images": images,
        "math": mathn,
        "fonts": dict(fonts.most_common(12)),
        "sizes": dict(sizes.most_common(12)),
        "lineSpacings": dict(lines.most_common(8)),
        "aligns": dict(aligns.most_common(6)),
        "margins": margins,
        "headings": headings[:40],
        "headingCount": len(headings),
        "captions": captions[:20],
        "captionCount": len(captions),
        "coverEndIndex": cover_end,
        "tocIndex": toc_index,
        "refsIndex": refs_index,
        "appendixIndex": appendix_index,
        "imageOnly": image_only,
        "bodyStyles": {
            "fonts": dict(b_fonts.most_common(5)),
            "sizes": dict(b_sizes.most_common(5)),
            "lineSpacing": dict(b_lines.most_common(4)),
            "align": dict(b_aligns.most_common(3)),
            "indentChars": dict(b_indents.most_common(3)),
        },
        "headingStyles": {
            "count": len(headings),
            "sizes": dict(h_sizes.most_common(5)),
            "bold": h_bold,
            "fonts": dict(h_fonts.most_common(4)),
            "align": dict(h_aligns.most_common(3)),
        },
        "captionStyles": {
            "count": len(captions),
            "sizes": dict(c_sizes.most_common(5)),
            "bold": c_bold,
            "align": dict(c_aligns.most_common(3)),
        },
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
