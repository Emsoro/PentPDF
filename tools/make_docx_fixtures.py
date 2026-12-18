"""Generates the DOCX selftest fixtures with python-docx 1.1.2.

Run from the repository root:  python tools/make_docx_fixtures.py
The fixtures are committed so --selftest has no Python dependency at build time.
"""

from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures"
OUT.mkdir(parents=True, exist_ok=True)


def add_hyperlink(paragraph, text, url):
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    link = OxmlElement("w:hyperlink")
    link.set(qn("r:id"), r_id)
    run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(color)
    r_pr.append(underline)
    run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    run.append(t)
    link.append(run)
    paragraph._p.append(link)


def shade(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_repeat_header(row):
    tr_pr = row._tr.get_or_add_trPr()
    header = OxmlElement("w:tblHeader")
    header.set(qn("w:val"), "true")
    tr_pr.append(header)


def add_field(paragraph, instr):
    run = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    code = OxmlElement("w:instrText")
    code.set(qn("xml:space"), "preserve")
    code.text = f" {instr} "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for node in (begin, code, separate, result, end):
        run._r.append(node)


def make_sample():
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)

    doc.add_heading("PentPdf DOCX Sample", level=1)
    doc.add_heading("基础排版 Basics", level=2)

    p = doc.add_paragraph()
    p.add_run("PentPdf DOCX ").bold = True
    italic = p.add_run("italic ")
    italic.italic = True
    underline = p.add_run("underline ")
    underline.underline = True
    strike = p.add_run("strike")
    strike.font.strike = True
    p.add_run(" — 中英文混排 with CJK text.")

    p = doc.add_paragraph("首行缩进段落：这是一段中文文本，用于验证首行缩进、字体回退与自动换行是否正确。")
    p.paragraph_format.first_line_indent = Inches(0.3)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("居中段落 Center aligned").font.size = Pt(14)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run("右对齐 Right aligned")
    run.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)

    p = doc.add_paragraph()
    highlight = OxmlElement("w:highlight")
    highlight.set(qn("w:val"), "yellow")
    p.add_run("高亮文本 highlighted")._r.get_or_add_rPr().append(highlight)

    doc.add_heading("列表 Lists", level=2)
    doc.add_paragraph("无序列表：", style="List Bullet")
    doc.add_paragraph("第二项", style="List Bullet")
    doc.add_paragraph("有序列表：", style="List Number")
    doc.add_paragraph("第二项", style="List Number")

    doc.add_heading("表格 Table", level=2)
    table = doc.add_table(rows=3, cols=2)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.cell(0, 0).text = "Header A"
    table.cell(0, 1).text = "Header B"
    table.cell(1, 0).text = "Merged cell"
    table.cell(1, 1).text = "Value"
    table.cell(2, 0).text = "Left"
    table.cell(2, 1).text = "Right"
    merged = table.cell(1, 0).merge(table.cell(1, 1))
    shade(merged, "FFF2CC")
    set_repeat_header(table.rows[0])

    doc.add_heading("图片与链接 Image & Link", level=2)
    icon = ROOT / "icon.png"
    if icon.exists():
        doc.add_picture(str(icon), width=Inches(1.1))
    p = doc.add_paragraph("A hyperlink: ")
    add_hyperlink(p, "PentPdf project", "https://example.com/pentpdf")

    doc.add_page_break()
    doc.add_heading("第二页 Page Two", level=1)
    doc.add_paragraph("This paragraph lives after an explicit page break and verifies pagination.")

    path = OUT / "sample.docx"
    doc.save(path)
    print(path)


def make_sample2():
    doc = Document()

    section = doc.sections[0]
    header = section.header.paragraphs[0]
    header.text = "PentPdf DOCX — header "
    add_field(header, "PAGE")
    footer = section.footer.paragraphs[0]
    footer.text = "Page "
    add_field(footer, "PAGE")
    footer.add_run(" / ")
    add_field(footer, "NUMPAGES")

    doc.add_heading("高级排版 Sample2", level=1)
    doc.add_heading("制表位与底纹", level=2)
    p = doc.add_paragraph()
    p.paragraph_format.tab_stops.add_tab_stop(Inches(2.5), WD_TAB_ALIGNMENT.LEFT, WD_TAB_LEADER.DOTS)
    p.add_run("Label").add_tab()
    p.add_run("Value with dot leader")

    p = doc.add_paragraph("段落底纹与下边框")
    p_pr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), "E2F0D9")
    p_pr.append(shd)
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:color"), "548235")
    borders.append(bottom)
    p_pr.append(borders)

    doc.add_heading("中文编号与长表格", level=2)
    doc.add_paragraph("中文编号示例", style="List Number")
    doc.add_paragraph("第二项", style="List Number")

    table = doc.add_table(rows=24, cols=3)
    table.style = "Table Grid"
    set_repeat_header(table.rows[0])
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            cell.text = f"R{r+1}C{c+1}"
        if r == 0:
            shade(row.cells[0], "D9E2F3")
    doc.add_paragraph("长表格跨页验证。")

    path = OUT / "sample2.docx"
    doc.save(path)
    print(path)


if __name__ == "__main__":
    make_sample()
    make_sample2()
