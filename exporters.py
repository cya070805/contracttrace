# -*- coding: utf-8 -*-
"""额外的导出格式：PDF（reportlab，内置中文 CID 字体）与 Word 兼容 .doc（RTF）。"""
import os
import re
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak

CN_FONT = "STSong-Light"
_registered = False


def _ensure_font():
    global _registered
    if not _registered:
        pdfmetrics.registerFont(UnicodeCIDFont(CN_FONT))
        _registered = True


def _p(text, style):
    return Paragraph(escape(str(text)).replace("\n", "<br/>"), style)


def to_pdf(path, clauses, facts, risks, meta):
    _ensure_font()
    doc = SimpleDocTemplate(path, pagesize=A4,
                            leftMargin=20 * mm, rightMargin=18 * mm,
                            topMargin=18 * mm, bottomMargin=16 * mm,
                            title="合同草稿", author="ContractTrace")
    body = ParagraphStyle("body", fontName=CN_FONT, fontSize=9.5, leading=16,
                          firstLineIndent=19, spaceAfter=4)
    title = ParagraphStyle("title", fontName=CN_FONT, fontSize=18, leading=26,
                           alignment=1, spaceAfter=6)
    meta_s = ParagraphStyle("meta", fontName=CN_FONT, fontSize=8, leading=12,
                            alignment=1, textColor=colors.HexColor("#6b6b6b"), spaceAfter=14)
    h = ParagraphStyle("h", fontName=CN_FONT, fontSize=12, leading=20,
                       spaceBefore=10, spaceAfter=4)
    small = ParagraphStyle("small", fontName=CN_FONT, fontSize=8, leading=13,
                           textColor=colors.HexColor("#444444"))
    cell = ParagraphStyle("cell", fontName=CN_FONT, fontSize=7.5, leading=11)

    flow = [_p("合同草稿", title),
            _p(f"ContractTrace 生成 · {meta.get('at', '')}", meta_s)]
    for c in clauses:
        flow.append(_p(c["title"], h))
        for line in c["text"].split("\n"):
            if line.strip():
                flow.append(_p(line, body))
        flow.append(_p("状态：" + c["status"] + "　｜　律师提示：" + c["note"], small))

    if risks:
        flow.append(PageBreak())
        flow.append(_p("风险清单", h))
        for r in risks:
            flow.append(_p(f"[{r['id']}·{r['level']}] {r['title']}", body))
            flow.append(_p("处理建议：" + r["suggest"], small))
            if r.get("detail"):
                flow.append(_p("判断依据：" + r["detail"], small))
            flow.append(Spacer(1, 4))

    if facts:
        flow.append(Spacer(1, 10))
        flow.append(_p("事实清单", h))
        rows = [[_p("事实", cell), _p("取值", cell), _p("状态", cell)]]
        for f in facts.values():
            unit = f.get("unit", "")
            val = str(f["value"])
            if unit and not val.endswith(unit):
                val += unit
            rows.append([_p(f["label"], cell), _p(val, cell), _p(f["status"], cell)])
        t = Table(rows, colWidths=[50 * mm, 70 * mm, 30 * mm], repeatRows=1)
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cfcfcf")),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#f2f2f2")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ]))
        flow.append(t)
    doc.build(flow)
    return path


# --------------------------------------------------------------------------
# Word 兼容 .doc（RTF 内核，Word/WPS 均可直接打开）
# --------------------------------------------------------------------------
def _rtf(s):
    out = []
    for ch in str(s):
        if ch == "\n":
            out.append("\\par\n")
        elif ch in "\\{}":
            out.append("\\" + ch)
        elif ord(ch) < 128:
            out.append(ch)
        else:
            out.append("\\u%d?" % ord(ch))
    return "".join(out)


RTF_HEAD = (r"{\rtf1\ansi\ansicpg936\deff0"
            r"{\fonttbl{\f0\fnil\fcharset134 SimSun;}{\f1\fnil\fcharset134 SimHei;}}"
            "\n")


def to_doc(path, clauses, facts, risks, meta):
    lines = [RTF_HEAD]
    lines.append(r"\pard\qc\f1\fs36 " + _rtf("合同草稿") + r"\par")
    lines.append(r"\pard\qc\f0\fs18\cf1 " + _rtf(f"ContractTrace 生成 · {meta.get('at', '')}") + r"\par\par")
    for c in clauses:
        lines.append(r"\pard\f1\fs26 " + _rtf(c["title"]) + r"\par")
        for ln in c["text"].split("\n"):
            if ln.strip():
                lines.append(r"\pard\fi360\f0\fs21 " + _rtf(ln) + r"\par")
        lines.append(r"\pard\f0\fs17\cf1 " + _rtf("状态：" + c["status"] + "　｜　" + c["note"]) + r"\par")
        lines.append(r"\pard\par")
    if risks:
        lines.append(r"\page\pard\f1\fs26 " + _rtf("风险清单") + r"\par")
        for r in risks:
            lines.append(r"\pard\f0\fs21 " + _rtf(f"[{r['id']}·{r['level']}] {r['title']}") + r"\par")
            lines.append(r"\pard\f0\fs18\cf1 " + _rtf("处理建议：" + r["suggest"]) + r"\par")
            if r.get("detail"):
                lines.append(r"\pard\f0\fs18\cf1 " + _rtf("判断依据：" + r["detail"]) + r"\par")
            lines.append(r"\pard\par")
    lines.append("}")
    with open(path, "w", encoding="ascii", errors="ignore") as f:
        f.write("".join(lines))
    return path
