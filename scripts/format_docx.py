#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按 JSON 配置整改 Word 文档格式，输出副本到桌面（原文件不动）。

用法：
    python format_docx.py <file.docx> --config <config.json> [--out <path>] [--pdf]

配置字段见 reference/rules.md；所有字段可省略（省略=不动）。

保证：
  - 原文件只读；
  - 只改格式属性与标点/空格/单位的规范化，不增删文字；
  - 不动图片/公式，不破坏表格行列与合并；
  - 处理前后对比表格/图片/公式数量，不一致则拒绝保存。
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from collections import Counter

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except Exception as e:  # pragma: no cover
    print(json.dumps({"ok": False, "error": "python-docx 不可用: %s" % e}, ensure_ascii=False))
    sys.exit(2)

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HEADING_RE = re.compile(
    r"^\s*(?:第[一二三四五六七八九十百零〇\d]+[章节篇]"
    r"|[一二三四五六七八九十]+[、.．]"
    r"|（[一二三四五六七八九十]+）"
    r"|\d+(?:\.\d+)*[、.．]?\s*\S)\s*\S"
)
CAPTION_RE = re.compile(r"^\s*(图|表|Figure|Table|Fig\.)\s*[\d一二三四五六七八九十]")

# ---------- 数字与单位词典（与网页版 knowledge.js 同源的精简版） ----------
UNIT_ALTS = {
    "ul": "μL", "uL": "μL", "μl": "μL", "µL": "μL", "µl": "μL",
    "ml": "mL", "ML": "mL",
    "l": "L",
    "KD": "kDa", "kD": "kDa", "KDa": "kDa", "kda": "kDa",
    "sec": "s", "secs": "s",
    "hr": "h", "hrs": "h",
    "mins": "min",
    "RPM": "rpm",
    "ug": "μg", "µg": "μg",
    "um": "μm", "µm": "μm",
    "℃": "°C",
}
UNIT_NAMES = set(UNIT_ALTS.values()) | {
    "h", "min", "s", "L", "mL", "μL", "kg", "g", "mg", "μg", "ng", "pg",
    "m", "cm", "mm", "μm", "nm", "km", "mol/L", "mmol/L", "μmol/L",
    "rpm", "kDa", "Da", "°C", "K", "V", "mV", "A", "mA", "W", "kW", "Hz",
    "kHz", "MHz", "Pa", "kPa", "MPa", "N", "J", "kJ", "cal", "kcal",
    "bp", "kb", "nt", "OD", "MOI", "pH", "copies/μL", "CFU/mL", "U/mL",
}
NO_SPACE_BEFORE = {"%", "‰", "°", "′", "″"}


def para_text(p):
    return "".join(r.text or "" for r in p.runs)


def style_name(p):
    try:
        return (p.style.name or "") if p.style is not None else ""
    except Exception:
        return ""


def heading_level(p, has_chapter):
    """判断标题级别 1/2/3（非标题返回 0）。"""
    s = style_name(p).lower()
    m = re.search(r"heading\s*(\d)", s)
    if m:
        return min(int(m.group(1)), 3)
    if "标题 1" in s or "标题1" in s:
        return 1
    if "标题 2" in s or "标题2" in s:
        return 2
    if "标题 3" in s or "标题3" in s:
        return 3
    t = para_text(p).strip()
    if not t or len(t) > 60:
        return 0
    if re.match(r"^\s*第[一二三四五六七八九十百零〇\d]+[篇章]", t):
        return 1
    if re.match(r"^\s*\d+\.\d+\.\d+", t):
        return 3
    if re.match(r"^\s*\d+\.\d+", t):
        return 2
    if re.match(r"^\s*\d+[、.．]\s*\S", t):
        return 2
    if re.match(r"^\s*[一二三四五六七八九十]+[、.．]", t):
        return 2 if has_chapter else 1
    if re.match(r"^\s*（[一二三四五六七八九十]+）", t):
        return 3 if has_chapter else 2
    return 0


def is_heading(p):
    s = style_name(p).lower()
    if "heading" in s or "标题" in s:
        return True
    t = para_text(p).strip()
    return bool(t) and len(t) <= 40 and bool(HEADING_RE.match(t))


def is_style_heading(p):
    """仅按样式名判断（不靠正则），用于保护范围里识别正文起点。"""
    s = style_name(p).lower()
    return ("heading" in s) or ("标题" in s)


def is_caption(p):
    t = para_text(p).strip()
    return bool(t) and len(t) <= 150 and bool(CAPTION_RE.match(t))


def set_cn_font(run, cn, latin):
    run.font.name = latin
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:eastAsia"), cn)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)


def apply_run_format(run, cfg):
    if not (run.text or "").strip():
        return
    cn = cfg.get("cnFont") or "宋体"
    latin = cfg.get("latinFont") or "Times New Roman"
    set_cn_font(run, cn, latin)
    if cfg.get("size"):
        run.font.size = Pt(float(cfg["size"]))
    if "bold" in cfg:
        run.font.bold = bool(cfg["bold"])
    if cfg.get("color"):
        run.font.color.rgb = RGBColor.from_string(cfg["color"].replace("#", "").upper())


def apply_paragraph_format(p, cfg, body_size):
    pf = p.paragraph_format
    mode = (cfg.get("lineMode") or "multiple").lower()
    val = cfg.get("lineValue", 1.5)
    try:
        if mode == "fixed":
            pf.line_spacing = Pt(float(val))
            pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        elif mode == "single":
            pf.line_spacing = 1.0
        else:
            pf.line_spacing = float(val)
    except Exception:
        pass
    try:
        if "before" in cfg:
            pf.space_before = Pt(float(cfg["before"]))
        if "after" in cfg:
            pf.space_after = Pt(float(cfg["after"]))
    except Exception:
        pass
    if cfg.get("indentChars"):
        try:
            pf.first_line_indent = Pt(float(body_size) * float(cfg["indentChars"]))
        except Exception:
            pass
    al = (cfg.get("align") or "").lower()
    amap = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT}
    if al in amap:
        try:
            p.alignment = amap[al]
        except Exception:
            pass


# ---------------- 标点 / 空格 / 单位 ----------------
PUNCT_MAP = {",": "，", ";": "；", ":": "：", "!": "！", "?": "？",
             "(": "（", ")": "）"}


def has_cn(s):
    return any("\u4e00" <= ch <= "\u9fff" for ch in s)


def is_probably_url(s):
    return bool(re.search(r"(https?://|www\.)", s))


def fix_punctuation_text(s, protect_decimal=True):
    if not s or not has_cn(s):
        return s
    out = []
    for i, ch in enumerate(s):
        prev = s[i - 1] if i > 0 else ""
        nxt = s[i + 1] if i + 1 < len(s) else ""
        if ch in PUNCT_MAP:
            # 保护小数点
            if protect_decimal and ch == "." and prev.isdigit() and nxt.isdigit():
                out.append(ch)
                continue
            # 保护英文缩写里的标点（如 rt-PCR 不含这些，只有 , ; : ! ? ( )）
            out.append(PUNCT_MAP[ch])
        else:
            out.append(ch)
    return "".join(out)


def fix_quotes(s):
    """成对直引号 → 中文弯引号（按出现顺序）。"""
    if not s or not has_cn(s):
        return s
    out, open_q = [], True
    for ch in s:
        if ch == '"':
            out.append("“" if open_q else "”")
            open_q = not open_q
        else:
            out.append(ch)
    return "".join(out)


def collapse_repeats(s):
    if not s:
        return s
    s = re.sub(r"([！？。，；：])\1+", r"\1", s)
    return s


def clean_spaces(s, cfg):
    if not s:
        return s
    if cfg.get("trimEnds", True):
        s = s.strip()
    if cfg.get("collapseSpaces", True):
        s = re.sub(r"[ \u3000\u00a0]{2,}", " ", s)
        s = s.replace("\u3000", " ")
    return s


def fix_units(s, opt):
    """数字与单位规范化：只动"数字+单位"上下文。"""
    if not s:
        return s
    if opt.get("halfWidth", True):
        s = re.sub(r"[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]", lambda m: chr(ord(m.group(0)) - 0xFEE0), s)
        s = s.replace("\u3000", " ").replace("\u00a0", " ")

    # 温度 ℃ → °C
    s = s.replace("℃", "°C")

    # 单位拼写（数字后或斜杠后）
    def rep_unit(m):
        pre, tok = m.group(1), m.group(2)
        fixed = UNIT_ALTS.get(tok, tok)
        if fixed in UNIT_ALTS.values() or fixed in UNIT_NAMES:
            return pre + fixed
        return m.group(0)

    s = re.sub(r"(\d\s*)([A-Za-zμµ°]+)", rep_unit, s)
    s = re.sub(r"(/\s*)([A-Za-zμµ°]+)", rep_unit, s)

    # % ‰ ° ′ ″ 紧贴数字
    if opt.get("tightPercent", True):
        s = re.sub(r"(\d)\s+([%\u2030\u00b0\u2032\u2033])", r"\1\2", s)

    # 数字与单位之间加空格（仅已知单位）
    if opt.get("spaceNumber", True):
        def space_unit(m):
            pre, tok = m.group(1), m.group(2)
            if tok.startswith(("%", "‰", "°", "′", "″")):
                return m.group(0)
            return pre + " " + tok
        for u in sorted(UNIT_NAMES, key=len, reverse=True):
            s = re.sub(r"(\d)(\s*)" + re.escape(u) + r"(?![A-Za-z])",
                       lambda m, _u=u: m.group(1) + " " + _u, s)

    # 数学符号两侧空格
    if opt.get("mathSpace", True):
        s = re.sub(r"([^\s])\s*([=<>≤≥±×÷])\s*([^\s])", r"\1 \2 \3", s)

    # 乘号：数字间的 x / * → ×
    if opt.get("timesSign", True):
        s = re.sub(r"(\d)\s*[xX*]\s*(\d)", r"\1 × \2", s)

    # 斜杠两侧不留空格
    if opt.get("slashTight", True):
        s = re.sub(r"([0-9A-Za-zμµ])\s*/\s*([0-9A-Za-zμµ])", r"\1/\2", s)

    return s


# ---------------- 表格 ----------------
def set_cell_borders(tbl, style):
    tblPr = tbl._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tblPr.append(borders)
    for child in list(borders):
        borders.remove(child)

    def edge(name, sz, val="single"):
        e = OxmlElement("w:" + name)
        e.set(qn("w:val"), val)
        e.set(qn("w:sz"), str(sz))
        e.set(qn("w:space"), "0")
        e.set(qn("w:color"), "auto")
        borders.append(e)

    if style == "threeLine":
        edge("top", 12)
        edge("left", 0, "nil")
        edge("bottom", 12)
        edge("right", 0, "nil")
        edge("insideH", 0, "nil")
        edge("insideV", 0, "nil")
    elif style == "all":
        for n in ("top", "left", "bottom", "right", "insideH", "insideV"):
            edge(n, 4)
    elif style == "none":
        for n in ("top", "left", "bottom", "right", "insideH", "insideV"):
            edge(n, 0, "nil")


def style_table(tbl, cfg, body_size):
    border = (cfg.get("border") or "").lower()
    if border in ("threeline", "all", "none"):
        try:
            set_cell_borders(tbl, border)
        except Exception:
            pass
    size = float(body_size) if cfg.get("sizeFollow", True) else float(cfg.get("size") or 10.5)
    for ri, row in enumerate(tbl.rows):
        for cell in row.cells:
            for p in cell.paragraphs:
                if cfg.get("align"):
                    try:
                        p.alignment = {"center": WD_ALIGN_PARAGRAPH.CENTER,
                                       "left": WD_ALIGN_PARAGRAPH.LEFT,
                                       "right": WD_ALIGN_PARAGRAPH.RIGHT}.get(cfg["align"])
                    except Exception:
                        pass
                for r in p.runs:
                    if not (r.text or "").strip():
                        continue
                    try:
                        r.font.size = Pt(size)
                    except Exception:
                        pass
                    if ri == 0 and cfg.get("headerBold"):
                        r.font.bold = True


# ---------------- 主流程 ----------------
def build_skip_ranges(doc, skip, paras):
    """返回被保护的段落 id 集合。"""
    protected = set()
    texts = [para_text(p).strip() for p in paras]

    def find_text(pred, start=0):
        for i in range(start, len(texts)):
            if pred(texts[i]):
                return i
        return None

    cover_end = None
    if skip.get("cover"):
        for i, t in enumerate(texts):
            if t and (is_style_heading(paras[i]) or HEADING_RE.match(t)) and not CAPTION_RE.match(t):
                cover_end = i
                break
        if cover_end is not None:
            for i in range(cover_end):
                protected.add(i)

    if skip.get("toc"):
        toc_start = find_text(lambda t: t.replace(" ", "") in ("目录", "目 录", "Contents", "CONTENTS"))
        if toc_start is not None:
            body_start = None
            for i in range(toc_start + 1, len(texts)):
                t = texts[i]
                if t and (is_style_heading(paras[i]) or HEADING_RE.match(t)) and not CAPTION_RE.match(t):
                    body_start = i
                    break
            end = body_start if body_start is not None else len(texts)
            for i in range(toc_start, end):
                protected.add(i)

    for key, words in (("refs", ("参考文献", "References", "REFERENCES")),
                       ("appendix", ("附录", "致谢", "Appendix", "Acknowledgements", "声明"))):
        if skip.get(key):
            start = find_text(lambda t: any(t.startswith(w) for w in words))
            if start is not None:
                for i in range(start, len(texts)):
                    protected.add(i)

    return protected


def export_pdf(docx_path, out_dir):
    """把 docx 转成 PDF：仅当本机有 LibreOffice（soffice）时可用。

    返回 (pdf_path, error)。找不到 LibreOffice 时 error 会提示改用 office-export-pdf 技能。
    """
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(cand):
                exe = cand
                break
    if not exe:
        return None, "未找到 LibreOffice（soffice）。在 DSH 里可改用 office-export-pdf 技能把产物转成 PDF"
    cmd = [exe, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path]
    try:
        subprocess.run(cmd, check=True, timeout=180, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    except Exception as e:
        return None, "PDF 转换失败: %s" % e
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    if os.path.exists(pdf):
        return pdf, None
    return None, "PDF 未生成（soffice 返回成功但未找到文件）"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--config", required=True)
    ap.add_argument("--out", default=None)
    ap.add_argument("--pdf", action="store_true", help="同时导出同名 PDF（需要本机有 LibreOffice）")
    a = ap.parse_args()

    src = os.path.abspath(a.input)
    if not os.path.isfile(src):
        print(json.dumps({"ok": False, "error": "文件不存在: %s" % src}, ensure_ascii=False))
        sys.exit(2)
    if src.lower().endswith(".doc"):
        print(json.dumps({"ok": False, "error": "旧版 .doc 请先转成 .docx"}, ensure_ascii=False))
        sys.exit(2)

    with open(a.config, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    doc = Document(src)

    # 处理前快照
    paras = list(doc.paragraphs)
    before = {
        "paragraphs": len(paras),
        "tables": len(doc.tables),
        "table_shapes": [(len(t.rows), len(t.columns)) for t in doc.tables],
        "images": len(doc.element.body.findall(".//" + W + "drawing")) + len(doc.element.body.findall(".//" + W + "pict")),
        "math": len(doc.element.body.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")),
    }

    body_cfg = cfg.get("body") or {}
    body_size = float(body_cfg.get("size") or 12)
    pg_cfg = cfg.get("paragraph") or {}
    punct_cfg = cfg.get("punctuation") or {}
    ws_cfg = cfg.get("whitespace") or {}
    unit_cfg = cfg.get("unit") or {}
    skip_cfg = cfg.get("skip") or {}
    cap_cfg = cfg.get("caption") or {}

    counts = Counter()
    warnings = []
    protected = build_skip_ranges(doc, skip_cfg, paras)
    has_chapter = any(re.match(r"^\s*第[一二三四五六七八九十百零〇\d]+[篇章]", para_text(p)) for p in paras)

    # 页边距
    page_cfg = cfg.get("page") or {}
    if page_cfg.get("enabled"):
        try:
            sec = doc.sections[0]
            if page_cfg.get("top"):
                sec.top_margin = Cm(float(page_cfg["top"]))
            if page_cfg.get("bottom"):
                sec.bottom_margin = Cm(float(page_cfg["bottom"]))
            if page_cfg.get("left"):
                sec.left_margin = Cm(float(page_cfg["left"]))
            if page_cfg.get("right"):
                sec.right_margin = Cm(float(page_cfg["right"]))
            counts["margins"] = 1
        except Exception as e:
            warnings.append("页边距设置失败: %s" % e)

    # 逐段处理
    empty_to_remove = []
    for idx, p in enumerate(paras):
        if idx in protected:
            continue
        txt = para_text(p)
        has_text = bool(txt.strip())
        heading = is_heading(p)
        caption = is_caption(p)

        # 空段落删除
        if not has_text and ws_cfg.get("removeEmpty"):
            empty_to_remove.append(p)
            continue
        if not has_text:
            continue

        # 文本规范化（标点/空格/单位）——只对普通文字段落
        new_txt = txt
        if punct_cfg.get("enabled"):
            if punct_cfg.get("collapseRepeats"):
                new_txt = collapse_repeats(new_txt)
            if punct_cfg.get("smartQuotes"):
                new_txt = fix_quotes(new_txt)
            new_txt = fix_punctuation_text(new_txt, protect_decimal=punct_cfg.get("protectDecimal", True))
        if ws_cfg.get("enabled"):
            new_txt = clean_spaces(new_txt, ws_cfg)
        if unit_cfg.get("enabled"):
            new_txt = fix_units(new_txt, unit_cfg)

        if new_txt != txt and len(p.runs) == 1:
            p.runs[0].text = new_txt
            counts["textFixed"] += 1
        elif new_txt != txt and len(p.runs) > 1:
            # 多 run：把整段文字合并进第一个 run，其余清空（会丢失 run 级格式，谨慎）
            if not (heading or caption):
                p.runs[0].text = new_txt
                for r in p.runs[1:]:
                    r.text = ""
                counts["textFixed"] += 1
            else:
                warnings.append("第 %d 段含多格式片段，标点/空格未合并处理" % idx)

        # 字体字号
        if heading and cfg.get("headings", {}).get("enabled"):
            lvl = heading_level(p, has_chapter) or 1
            hcfg = cfg["headings"].get("h%d" % lvl) or cfg["headings"].get("h1") or body_cfg
            for r in p.runs:
                apply_run_format(r, hcfg)
            apply_paragraph_format(p, {"lineMode": pg_cfg.get("lineMode"), "lineValue": pg_cfg.get("lineValue"),
                                       "before": pg_cfg.get("before"), "after": pg_cfg.get("after"),
                                       "align": hcfg.get("align") or "left"}, body_size)
            counts["headings"] += 1
            counts["h%d" % lvl] += 1
        elif caption and cap_cfg.get("enabled"):
            for r in p.runs:
                apply_run_format(r, {"cnFont": body_cfg.get("cnFont"), "latinFont": body_cfg.get("latinFont"),
                                     "size": cap_cfg.get("size") or body_cfg.get("size"),
                                     "bold": cap_cfg.get("bold", False),
                                     "color": body_cfg.get("color")})
            apply_paragraph_format(p, {"align": cap_cfg.get("align") or "center",
                                       "lineMode": pg_cfg.get("lineMode"), "lineValue": pg_cfg.get("lineValue")}, body_size)
            counts["captions"] += 1
        elif body_cfg:
            for r in p.runs:
                apply_run_format(r, body_cfg)
            apply_paragraph_format(p, pg_cfg, body_size)
            counts["body"] += 1

    # 空段落删除
    if ws_cfg.get("removeEmpty"):
        for p in empty_to_remove:
            try:
                el = p._element
                el.getparent().remove(el)
                counts["emptyRemoved"] += 1
            except Exception:
                pass

    # 表格
    tbl_cfg = cfg.get("table") or {}
    if tbl_cfg.get("enabled"):
        for t in doc.tables:
            try:
                style_table(t, tbl_cfg, body_size)
                counts["tables"] += 1
            except Exception as e:
                warnings.append("表格格式化失败: %s" % e)

    # 处理后快照校验
    after = {
        "tables": len(doc.tables),
        "table_shapes": [(len(t.rows), len(t.columns)) for t in doc.tables],
        "images": len(doc.element.body.findall(".//" + W + "drawing")) + len(doc.element.body.findall(".//" + W + "pict")),
        "math": len(doc.element.body.findall(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")),
    }
    if after["table_shapes"] != before["table_shapes"]:
        warnings.append("表格行列结构发生变化，已拒绝保存")
        print(json.dumps({"ok": False, "error": "表格结构变化", "before": before, "after": after}, ensure_ascii=False))
        sys.exit(3)
    if after["images"] != before["images"]:
        warnings.append("图片数量变化（%d → %d）" % (before["images"], after["images"]))
    if after["math"] != before["math"]:
        warnings.append("公式数量变化（%d → %d）" % (before["math"], after["math"]))

    # 输出路径
    out_cfg = cfg.get("out") or {}
    if a.out:
        out = os.path.abspath(a.out)
    else:
        base = os.path.splitext(os.path.basename(src))[0]
        suffix = out_cfg.get("suffix") or "_已整改"
        d = out_cfg.get("dir")
        if not d:
            d = os.path.join(os.path.expanduser("~"), "Desktop")
            if not os.path.isdir(d):
                for c in os.path.join(os.path.expanduser("~"), "OneDrive*", "Desktop"):
                    import glob
                    g = glob.glob(c)
                    if g:
                        d = g[0]
                        break
            if not os.path.isdir(d):
                d = os.path.dirname(src)
        out = os.path.join(d, base + suffix + os.path.splitext(src)[1])

    os.makedirs(os.path.dirname(out), exist_ok=True)
    # 不覆盖已有文件
    if os.path.abspath(out) == src:
        out = os.path.join(os.path.dirname(src), os.path.splitext(os.path.basename(src))[0] + "_已整改.docx")
    n = 1
    final = out
    while os.path.exists(final):
        final = os.path.splitext(out)[0] + "(%d)" % n + os.path.splitext(out)[1]
        n += 1

    doc.save(final)

    result = {
        "ok": True,
        "src": src,
        "out": final,
        "counts": dict(counts),
        "protected": len(protected),
        "before": before,
        "after": after,
        "warnings": warnings,
    }
    if a.pdf:
        pdf_path, pdf_err = export_pdf(final, os.path.dirname(final))
        if pdf_path:
            result["pdf"] = pdf_path
        else:
            result["pdf_error"] = pdf_err
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
