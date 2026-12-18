"""Generates the DOCX selftest fixtures with python-docx 1.1.2.

Run from the repository root:  python tools/make_docx_fixtures.py
The fixtures are committed so --selftest has no Python dependency at build time.
"""

from pathlib import Path

from docx import Document
from docx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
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

    # Empty paragraphs are real layout lines in Word. Keep a tight body pair
    # beside the "我的植物朋友" + blank + body pair so selftest can measure the
    # extra line contributed by the empty paragraph.
    doc.add_paragraph("空行对照标题")
    doc.add_paragraph("空行对照正文A")
    doc.add_paragraph("我的植物朋友")
    doc.add_paragraph()
    doc.add_paragraph("空行对照正文B")

    p = doc.add_paragraph("首行缩进段落：这是一段中文文本，用于验证首行缩进、字体回退与自动换行是否正确。")
    p.paragraph_format.first_line_indent = Inches(0.3)

    # Literal full-width spaces at the start of a Chinese paragraph are a very
    # common alternative to w:ind/@firstLine. Keep an identical plain paragraph
    # beside it so selftest can compare the rendered span widths directly.
    plain = "全角空格对照：同样文本用于比较段首宽度。"
    doc.add_paragraph(plain)
    doc.add_paragraph("\u3000\u3000" + plain)

    # Enough repeated Chinese clauses to force several wraps; a comma must
    # never become the first character of a rendered line.
    doc.add_paragraph("避头尾测试：" + "中文排版测试，" * 40)

    # A deliberately nonexistent family must resolve through the fallback
    # chain instead of leaving spans with a family no renderer can find.
    p = doc.add_paragraph()
    run = p.add_run("缺失字体回退测试 MissingFontFallback")
    rpr = run._r.get_or_add_rPr()
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:ascii"), "NoSuchFont-ZZ")
    rfonts.set(qn("w:hAnsi"), "NoSuchFont-ZZ")
    rfonts.set(qn("w:eastAsia"), "NoSuchFont-ZZ")
    rpr.append(rfonts)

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


def add_chinese_numbering(doc):
    """Appends a real chineseCounting list and returns its w:numId.

    python-docx default List Number style always generates decimal numbering,
    so the fixture needs a custom abstractNum to exercise PentPdf's Chinese
    numbering parser.
    """
    numbering = doc.part.numbering_part.element
    abstract_ids = [
        int(el.get(qn("w:abstractNumId")))
        for el in numbering.findall(qn("w:abstractNum"))
        if el.get(qn("w:abstractNumId")) is not None
    ]
    num_ids = [
        int(el.get(qn("w:numId")))
        for el in numbering.findall(qn("w:num"))
        if el.get(qn("w:numId")) is not None
    ]
    abstract_id = max(abstract_ids, default=-1) + 1
    num_id = max(num_ids, default=0) + 1

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    for tag, value in (("start", "1"), ("numFmt", "chineseCounting"),
                       ("lvlText", "第%1章"), ("lvlJc", "left")):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:val"), value)
        lvl.append(node)
    p_pr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "720")
    ind.set(qn("w:hanging"), "360")
    p_pr.append(ind)
    lvl.append(p_pr)
    abstract.append(lvl)

    # Keep abstractNum elements before num elements, as required by OOXML.
    existing_nums = numbering.findall(qn("w:num"))
    if existing_nums:
        numbering.insert(list(numbering).index(existing_nums[0]), abstract)
    else:
        numbering.append(abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def apply_numbering(paragraph, num_id):
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    num_id_node = OxmlElement("w:numId")
    num_id_node.set(qn("w:val"), str(num_id))
    num_pr.append(ilvl)
    num_pr.append(num_id_node)
    p_pr.append(num_pr)


def make_sample2():
    doc = Document()

    section = doc.sections[0]
    # A deliberately tall page (6x12in) makes the page-aspect regression test
    # unambiguous: a viewport-ratio page would be ~0.71, this must be 0.50.
    section.page_width = Inches(6)
    section.page_height = Inches(12)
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
    chinese_num_id = add_chinese_numbering(doc)
    apply_numbering(doc.add_paragraph("中文编号示例"), chinese_num_id)
    apply_numbering(doc.add_paragraph("第二项"), chinese_num_id)

    table = doc.add_table(rows=24, cols=3)
    table.style = "Table Grid"
    set_repeat_header(table.rows[0])
    for r, row in enumerate(table.rows):
        for c, cell in enumerate(row.cells):
            cell.text = f"R{r+1}C{c+1}"
        if r == 0:
            shade(row.cells[0], "D9E2F3")
    doc.add_paragraph("长表格跨页验证。")

    # Vertical alignment cells (top / center / bottom) for M2.
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    labels = ["valign top", "valign center", "valign bottom"]
    values = ["top", "center", "bottom"]
    for c in range(3):
        cell = table.cell(0, c)
        cell.text = f"{labels[c]}\n{values[c]}\nextra line"
        tc_pr = cell._tc.get_or_add_tcPr()
        va = OxmlElement("w:vAlign")
        va.set(qn("w:val"), ["top", "center", "bottom"][c])
        tc_pr.append(va)

    add_footnotes(doc)

    path = OUT / "sample2.docx"
    doc.save(path)
    print(path)


def add_footnotes(doc):
    """Adds a real footnotes part with two notes and references in the body.

    python-docx has no footnote API, so the OPC part is built by hand. The
    fixture only needs valid OOXML that the PentPdf parser consumes.
    """
    W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = f' xmlns:w="{W}"'
    notes = [
        (1, "Footnote separator"),
        (2, "First footnote body text."),
        (3, "Second footnote body text."),
    ]
    parts = []
    for ident, text in notes:
        if ident == 1:
            parts.append(
                f'<w:footnote{ns} w:id="1" w:type="separator"><w:p><w:r><w:t>-</w:t></w:r></w:p></w:footnote>'
            )
        else:
            parts.append(
                f'<w:footnote{ns} w:id="{ident}"><w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p></w:footnote>'
            )
    blob = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:footnotes{ns}>' + "".join(parts) + "</w:footnotes>").encode("utf-8")

    partname = PackURI("/word/footnotes.xml")
    part = Part(partname, CT.WML_FOOTNOTES, blob, doc.part.package)
    doc.part.relate_to(part, RT.FOOTNOTES)

    # Add a paragraph with two footnote references.
    p = doc.add_paragraph("Footnote references: ")
    for ident in (2, 3):
        run = p.add_run()
        ref = OxmlElement("w:footnoteReference")
        ref.set(qn("w:id"), str(ident))
        run._r.append(ref)
    return part


def make_big():
    """200-page DOCX used only for open/repage performance checks."""
    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.paragraph_format.space_after = Pt(0)
    for page in range(200):
        doc.add_heading(f"第 {page + 1} 页", level=2)
        for line in range(8):
            # Short single-line paragraphs keep each explicit-page section to
            # exactly one rendered page, so the fixture is a predictable 200p.
            doc.add_paragraph(f"第{page + 1}页 第{line + 1}行 性能测试文本。")
        if page < 199:
            doc.add_page_break()
    path = OUT / "big.docx"
    doc.save(path)
    print(path)


def make_error_fixtures():
    """Malformed inputs used by the M3 error-handling selftest."""
    empty = OUT / "empty.docx"
    Document().save(empty)
    print(empty)

    legacy = OUT / "legacy.docx"
    legacy.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"\x00" * 64)
    print(legacy)

    # Flip the encryption bit on the first central-directory entry of a real
    # DOCX. The archive bytes stay otherwise valid so the reader must reject
    # it specifically for encryption, not for a broken ZIP structure.
    encrypted = OUT / "encrypted.docx"
    data = bytearray((OUT / "sample2.docx").read_bytes())
    pos = data.find(b"PK\x01\x02")
    if pos < 0:
        raise RuntimeError("sample2.docx has no central directory")
    data[pos + 8] |= 0x01
    encrypted.write_bytes(data)
    print(encrypted)


if __name__ == "__main__":
    make_sample()
    make_sample2()
    make_big()
    make_error_fixtures()
