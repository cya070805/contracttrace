# -*- coding: utf-8 -*-
"""把 docs/*.md 转成排版可用的 Word 文档（标题/段落/列表/表格/代码块/加粗）。

统一宋体：正文 10.5pt、各级标题宋体加粗，不让 Word 内置 Heading 样式
把标题渲染成 Calibri Light 那种浅蓝细体（那正是"字体奇怪、粗细不一致"的来源）。
"""
import re
import sys
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

BODY = "宋体"
MONO = "Consolas"
BLACK = RGBColor(0x00, 0x00, 0x00)


def set_font(run, name=BODY, size=10.5, bold=None, color=BLACK):
    """同时设置西文与中文字体，避免 Word 里中文回退成别的字体。"""
    run.font.name = name
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
        rfonts.set(qn(attr), name)


def add_runs(p, text, base_size=10.5, bold=False, color=BLACK, font=BODY):
    """支持 **加粗** 行内标记。"""
    for i, seg in enumerate(re.split(r"\*\*(.+?)\*\*", text)):
        if not seg:
            continue
        r = p.add_run(seg)
        set_font(r, font, base_size, bold or (i % 2 == 1), color)


def heading(doc, text, size, space_before=12, center=False):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(6)
    pf.keep_with_next = True
    add_runs(p, text, size, bold=True)
    return p


def convert(md_path, docx_path, title=None):
    lines = open(md_path, encoding="utf-8").read().split("\n")
    doc = Document()

    st = doc.styles["Normal"]
    st.font.name = BODY
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), BODY)
    st.paragraph_format.line_spacing = 1.5
    st.paragraph_format.space_after = Pt(4)

    i = 0
    in_code = False
    code_buf = []
    first_h1 = True

    while i < len(lines):
        line = lines[i].rstrip()

        # 代码块
        if line.startswith("```"):
            if in_code:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Cm(0.6)
                r = p.add_run("\n".join(code_buf))
                set_font(r, MONO, 9, False, RGBColor(0x33, 0x33, 0x33))
                code_buf, in_code = [], False
            else:
                in_code = True
            i += 1
            continue
        if in_code:
            code_buf.append(line)
            i += 1
            continue

        if not line.strip():
            i += 1
            continue

        # 分隔线
        if re.match(r"^-{3,}$", line.strip()):
            i += 1
            continue

        # 表格
        if line.startswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s\-:|]+\|$", lines[i + 1].strip()):
            header = [c.strip() for c in line.strip().strip("|").split("|")]
            rows = []
            j = i + 2
            while j < len(lines) and lines[j].strip().startswith("|"):
                rows.append([c.strip() for c in lines[j].strip().strip("|").split("|")])
                j += 1
            t = doc.add_table(rows=len(rows) + 1, cols=len(header))
            t.style = "Table Grid"
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            for k, h in enumerate(header):
                cell = t.cell(0, k)
                cell.text = ""
                add_runs(cell.paragraphs[0], h, 9, bold=True)
            for r_i, row in enumerate(rows, 1):
                for c_i in range(len(header)):
                    cell = t.cell(r_i, c_i)
                    cell.text = ""
                    add_runs(cell.paragraphs[0], row[c_i] if c_i < len(row) else "", 9)
            doc.add_paragraph()
            i = j
            continue

        m = re.match(r"^(#{1,4})\s+(.*)$", line)
        if m:
            level, text = len(m.group(1)), m.group(2).strip()
            if level == 1 and first_h1:
                heading(doc, text, 18, space_before=0, center=True)
                first_h1 = False
            else:
                heading(doc, text, {2: 14, 3: 12.5, 4: 11.5}.get(level, 11.5))
            i += 1
            continue

        if line.startswith(">"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.6)
            add_runs(p, line.lstrip("> ").strip(), 9.5)
            i += 1
            continue

        mb = re.match(r"^(\s*)[-*]\s+(.*)$", line)
        if mb:
            p = doc.add_paragraph(style="List Bullet")
            add_runs(p, mb.group(2))
            i += 1
            continue

        mn = re.match(r"^(\s*)\d+[.)]\s+(.*)$", line)
        if mn:
            p = doc.add_paragraph(style="List Number")
            add_runs(p, mn.group(2))
            i += 1
            continue

        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0.74)
        add_runs(p, line)
        i += 1

    doc.save(docx_path)
    print("saved:", docx_path)


if __name__ == "__main__":
    convert(sys.argv[1], sys.argv[2])
