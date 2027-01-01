"""Generate a fresh Chinese course template locally. Never reads student work."""
import argparse
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


def font(run, size, bold=False):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "宋体")


def paragraph(doc, text, kind="body", new_page=False):
    levels = {"chapter": 1, "section": 2, "subsection": 3}
    heading = kind in levels
    style = f"Heading {levels[kind]}" if heading else "Normal"
    p = doc.add_paragraph(style=style)
    fmt = p.paragraph_format
    fmt.page_break_before = new_page
    fmt.keep_with_next = heading or kind in ("title", "label")
    fmt.first_line_indent = Pt(24 if kind == "body" else 0)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(15 if kind in ("title", "chapter") else 0)
    fmt.line_spacing = 1.5 if heading or kind == "title" else Pt(22)
    center = kind in ("title", "chapter", "section", "meta")
    p.alignment = Align.CENTER if center else Align.LEFT
    size = 16 if kind in ("title", "chapter") else 14 if heading else 12
    run = p.add_run(text)
    font(run, size, heading or kind in ("title", "label"))
    run.font.color.rgb = RGBColor(0, 0, 0)
    return p


def build(mode):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.top_margin, section.bottom_margin = Cm(3), Cm(2.5)
    section.left_margin, section.right_margin = Cm(2.8), Cm(2.4)
    section.header_distance, section.footer_distance = Cm(2), Cm(1.5)
    if mode == "homework":
        paragraph(doc, "【课程名称】第【次】次作业", "title")
        paragraph(doc, "班级【填写】　姓名【填写】　日期【填写】", "meta")
        for i in (1, 2):
            paragraph(doc, f"{i}．【题目】", "label")
            paragraph(doc, "【写出思路、计算过程和答案】")
    elif mode == "report":
        footer = section.footer.paragraphs[0]
        footer.alignment = Align.CENTER
        field = OxmlElement("w:fldSimple")
        field.set(qn("w:instr"), "PAGE")
        r = footer.add_run("1")
        font(r, 9)
        field.append(r._r)
        footer._p.append(field)
        paragraph(doc, "第1章　引言", "chapter")
        paragraph(doc, "【说明要解决的问题、设计条件和评价依据】")
        paragraph(doc, "第2章　方案设计", "chapter", True)
        paragraph(doc, "2.1　方案选择", "section")
        paragraph(doc, "【对照任务要求列出选用理由】")
        paragraph(doc, "2.1.1　参数校核", "subsection")
        paragraph(doc, "【给出数据来源、计算过程、单位与结论】")
    else:
        raise ValueError(mode)
    return doc


def save(mode, target):
    if target.suffix.lower() != ".docx":
        raise ValueError("输出文件须以 .docx 结尾")
    doc = build(mode)
    with target.open("xb") as stream:
        doc.save(stream)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=("homework", "report"))
    parser.add_argument("target", type=Path)
    args = parser.parse_args()
    try:
        save(args.mode, args.target)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
