# -*- coding: utf-8 -*-
"""生成一份"格式很乱"的演示文档，用来试跑 docx-format-coach。

用法：
    python examples/make_demo_docx.py [输出路径]

默认输出到当前目录的 demo-messy.docx。
"""
import os
import sys

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

W_EAST = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia"


def build(out_path):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(3.8)
    sec.bottom_margin = Cm(3.5)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.6)

    # 封面
    for text, size, bold in [
        ("本科毕业论文", 22, True),
        ("题目:一种基于丝素蛋白的水凝胶研究", 16, True),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = "楷体"
    doc.add_page_break()

    # 目录
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("目录")
    r.font.size = Pt(16)
    r.font.bold = True
    doc.add_page_break()

    # 正文：混用字体字号、无缩进、半角标点、单位不规范
    paras = [
        ("第一章 研究背景", 16, "黑体", True),
        ("本文研究,内容包括(三个方面):数据治理、流程再造与组织变革。"
         "2023年营业收入为 3.14 亿元,同比增长 1,000 万元。", 11, "宋体", False),
        ("取 10μL 样品,加入 15KD 蛋白,抑制率 95 %,P<0.05,"
         "转速 12000 RPM,37℃ 孵育 30 sec。", 11, "仿宋", False),
        ("1.1 国内外研究现状", 14, "黑体", True),
        ("国内关于数字化转型的研究起步较晚 ,但发展迅速 。", 10.5, "楷体", False),
        ("第二章 技术路线", 16, "黑体", True),
        ("本章介绍技术路线,编号为 1 2 3 4 5,温度 25℃ 时误差 ±0.5%。", 11, "宋体", False),
    ]
    for text, size, font, bold in paras:
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.name = font
        r._element.get_or_add_rPr().rFonts.set(W_EAST, font)

    # 图题（演示当前是 9 磅、不加粗、左对齐）
    p = doc.add_paragraph()
    r = p.add_run("图1 水凝胶制备流程示意图")
    r.font.size = Pt(9)
    r.font.name = "宋体"

    # 无框线表格
    doc.add_paragraph()
    tbl = doc.add_table(rows=3, cols=3)
    for i, row in enumerate([["指标", "2022", "2023"],
                             ["营业收入", "2.85", "3.14"],
                             ["增长率", "12%", "10%"]]):
        for j, value in enumerate(row):
            cell = tbl.cell(i, j)
            cell.text = ""
            run = cell.paragraphs[0].add_run(value)
            run.font.size = Pt(9)
            run.font.name = "宋体"

    # 表题
    p = doc.add_paragraph()
    r = p.add_run("表1 2022—2023 年营业收入与增长率")
    r.font.size = Pt(9)
    r.font.name = "宋体"

    # 参考文献
    doc.add_paragraph()
    p = doc.add_paragraph()
    r = p.add_run("参考文献")
    r.font.size = Pt(16)
    r.font.bold = True
    for text in [
        "[1] 张三．水凝胶研究【J】．材料学报，2020，34（2）：1-10．",
        "[2] Zhang  Y , Li  X . J  Biol Chem . 2020 ; 295 : 1-10 .",
    ]:
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(9)

    doc.save(out_path)
    return out_path


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.abspath("demo-messy.docx")
    path = build(out)
    print("已生成:", path)
    print("下一步: python scripts/inspect_docx.py \"%s\"" % path)
