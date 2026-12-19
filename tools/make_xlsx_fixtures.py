"""Generates the XLSX selftest fixtures with openpyxl 3.1.x.

Run from the repository root:  python tools/make_xlsx_fixtures.py
The fixtures are committed so --selftest has no Python dependency at build time.

openpyxl writes formulas without cached results, so a small post-processing pass
injects <v> values into the worksheet XML for the formula cells we assert on.
"""

import re
import shutil
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    Rule,
    FormulaRule,
)
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "fixtures"
OUT.mkdir(parents=True, exist_ok=True)


def inject_cached_values(path: Path, values: dict):
    """Replace <v></v> for cells named in `values` with a concrete cached value."""
    tmp = path.with_suffix(".xlsx.tmp")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/sheet") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                for ref, value in values.items():
                    pattern = re.compile(
                        r'(<c r="%s"[^>]*>)(.*?)(</c>)' % re.escape(ref), re.S
                    )
                    def repl(m):
                        body = m.group(2)
                        if "<f>" in body and "<v>" in body:
                            body = re.sub(r"<v>.*?</v>", "<v>%s</v>" % value, body, count=1, flags=re.S)
                        elif "<f>" in body:
                            body = body.replace("</f>", "</f><v>%s</v>" % value, 1)
                        return m.group(1) + body + m.group(3)
                    text = pattern.sub(repl, text)
                data = text.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(str(tmp), str(path))


def make_small():
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws2 = wb.create_sheet("第二页")
    ws3 = wb.create_sheet("空白页")

    ws["A1"] = "编号"
    ws["B1"] = "名称"
    ws["C1"] = "金额"
    ws["A1"].font = Font(bold=True, color="FFFFFFFF", size=12)
    ws["A1"].fill = PatternFill("solid", fgColor="FF4472C4")
    ws["B1"].font = Font(italic=True, color="FFFF0000")
    ws["A2"] = 21
    ws["B2"] = "中文内容"
    ws["C2"] = "=A2*2"
    ws["A3"] = 7
    ws["B3"] = "second"
    ws["C3"] = "=A3*3"
    ws["A4"] = 0.15
    ws["A4"].number_format = "0%"
    ws["B4"] = 45292  # 2024-01-01 in the 1900 system
    ws["B4"].number_format = "yyyy-mm-dd"
    ws.merge_cells("A6:C6")
    ws["A6"] = "合并单元格"

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 20
    ws.row_dimensions[1].height = 24
    thin = Side(style="thin", color="FF000000")
    ws["C2"].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["C2"].alignment = Alignment(horizontal="right", vertical="center")

    ws2["A1"] = "第二张表"
    ws2["A2"] = "555"
    ws2["A3"] = "sheet2"

    path = OUT / "small.xlsx"
    wb.save(path)
    inject_cached_values(path, {"C2": "42", "C3": "21"})
    return path


def make_features():
    wb = Workbook()
    ws = wb.active
    ws.title = "功能"
    headers = ["值", "文本", "结果", "备注"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    for r in range(2, 12):
        ws.cell(row=r, column=1, value=r)
        ws.cell(row=r, column=2, value="row%d" % r)
        ws.cell(row=r, column=4, value="重要-%d" % r)
    ws["C2"] = "=A2*2"
    for r in (3, 5, 6, 7, 8, 9, 10, 11):
        ws.cell(row=r, column=3, value=r)

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:D11"
    ws.row_dimensions[5].hidden = True
    ws.column_dimensions["B"].hidden = False

    ws["C4"] = "#DIV/0!"
    ws["C4"].font = Font(color="FFFF0000")

    ws.conditional_formatting.add(
        "A2:A11", CellIsRule(operator="greaterThan", formula=["7"],
                             fill=PatternFill("solid", fgColor="FFFFC7CE"))
    )
    ws.conditional_formatting.add(
        "B2:B11", FormulaRule(formula=['ISNUMBER(SEARCH("row3",B2))'],
                              fill=PatternFill("solid", fgColor="FFC6EFCE"))
    )
    ws.conditional_formatting.add(
        "A2:A11", DataBarRule(start_type="num", start_value=0,
                              end_type="num", end_value=10, color="FF638EC6")
    )
    ws.conditional_formatting.add(
        "C2:C11", ColorScaleRule(start_type="min", start_color="FFF8696B",
                                 mid_type="percentile", mid_value=50,
                                 mid_color="FFFFEB84",
                                 end_type="max", end_color="FF63BE7B")
    )
    # A containsText rule with Chinese text also checks UTF-8 rule matching and
    # that a dxf containing only a fill keeps the base font/colour intact.
    ws.conditional_formatting.add(
        "D2:D11",
        Rule(type="containsText", operator="containsText", text="重要",
             formula=['NOT(ISERROR(SEARCH("重要",D2)))'],
             dxf=DifferentialStyle(fill=PatternFill("solid", fgColor="FFDDEBF7")))
    )

    dv = DataValidation(type="list", formula1='"a,b,c"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("C2:C11")

    path = OUT / "features.xlsx"
    wb.save(path)
    inject_cached_values(path, {"C2": "4"})
    return path


def make_freeze():
    wb = Workbook()
    ws = wb.active
    ws.title = "冻结"
    ws["A1"] = "HDR_A"
    ws["B1"] = "HDR_B"
    ws["C1"] = "HDR_C"
    for r in range(2, 202):
        ws.cell(row=r, column=1, value="ROW-%d" % r)
        ws.cell(row=r, column=2, value=r)
        ws.cell(row=r, column=3, value="C%d" % r)
        ws.cell(row=r, column=26, value="FAR%d" % r)
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 14
    for col in range(2, 27):
        ws.column_dimensions[get_column_letter(col)].width = 40
    path = OUT / "freeze.xlsx"
    wb.save(path)
    return path


def make_big():
    wb = Workbook()
    ws = wb.active
    ws.title = "百万行"
    # A handful of cells at the extreme corners make the declared dimension run
    # from A1 to XFD1048576 while keeping the file small and sparse.
    ws["A1"] = "first"
    ws["B1"] = 1
    ws["A2"] = "row2"
    last_col = get_column_letter(16384)  # XFD
    ws["%s1048576" % last_col] = "last"
    ws["A1048576"] = "bottom-left"
    path = OUT / "big.xlsx"
    wb.save(path)
    return path


def make_stream():
    """A >2 MB worksheet with 12,000 rows that exercises background indexing.

    Written as raw OOXML instead of openpyxl so generating the fixture is fast
    and the exact row count / metadata placement is deterministic.
    """
    path = OUT / "stream.xlsx"
    rows = 12000
    cols = 11
    parts = []
    parts.append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    parts.append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    parts.append('<dimension ref="A1:%s%d"/>' % (get_column_letter(cols), rows))
    parts.append('<sheetViews><sheetView workbookViewId="0">'
                 '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>'
                 '</sheetView></sheetViews>')
    parts.append('<sheetFormatPr defaultRowHeight="15"/>')
    parts.append('<cols><col min="1" max="1" width="16" customWidth="1"/>'
                 '<col min="2" max="11" width="10" customWidth="1"/></cols>')
    parts.append('<sheetData>')
    header = ["编号", "数值", "列C", "列D", "列E", "列F", "列G", "列H", "列I", "列J", "列K"]
    parts.append('<row r="1" ht="24" customHeight="1">')
    for c, title in enumerate(header, 1):
        ref = "%s1" % get_column_letter(c)
        parts.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, title))
    parts.append('</row>')
    for r in range(2, rows + 1):
        hidden = ' hidden="1"' if r == 6000 else ''
        parts.append('<row r="%d"%s>' % (r, hidden))
        label = "END-12000" if r == rows else ("行-%d" % r)
        parts.append('<c r="A%d" t="inlineStr"><is><t>%s</t></is></c>' % (r, label))
        for c in range(2, cols + 1):
            parts.append('<c r="%s%d"><v>%d</v></c>' % (get_column_letter(c), r, r))
        parts.append('</row>')
    parts.append('</sheetData>')
    parts.append('<autoFilter ref="A1:%s%d"/>' % (get_column_letter(cols), rows))
    parts.append('<mergeCells count="1"><mergeCell ref="A5000:B5000"/></mergeCells>')
    parts.append('<conditionalFormatting sqref="B2:B%d">'
                 '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">'
                 '<formula>11990</formula></cfRule></conditionalFormatting>' % rows)
    parts.append('</worksheet>')
    sheet = "".join(parts)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="大表" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '<dxfs count="1"><dxf><fill><patternFill><fgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>'
        '</styleSheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
    return path


def make_shared():
    """Shared strings, rich-text runs, CJK and a supplementary-plane emoji."""
    path = OUT / "shared.xlsx"
    shared = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="5" uniqueCount="5">'
        '<si><t>中文内容</t></si>'
        '<si><r><rPr><b/></rPr><t>富</t></r><r><t>文本</t></r></si>'
        '<si><t xml:space="preserve"> 前后空格 </t></si>'
        '<si><t>日本語 😀</t></si>'
        '<si><t>公式缓存</t></si>'
        '</sst>'
    )
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:B3"/>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<sheetData>'
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>'
        '<row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" t="s"><v>3</v></c></row>'
        '<row r="3"><c r="A3" t="s"><v>4</v></c><c r="B3"><f>1+1</f><v>2</v></c></row>'
        '</sheetData>'
        '</worksheet>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="共享" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '</Relationships>'
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '</styleSheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/sharedStrings.xml", shared)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
    return path


def make_formula():
    """Formulas without cached <v> values for the visible-cell evaluator."""
    path = OUT / "formula.xlsx"
    cells = {
        "A1": "10", "A2": "20", "A3": "30",
        "B1": "=SUM(A1:A3)", "B2": "=AVERAGE(A1:A3)", "B3": "=MIN(A1:A3)",
        "B4": "=MAX(A1:A3)", "B5": '=IF(A1>5,"big","small")',
        "B6": "=ROUND(10/3,2)", "B7": '=CONCAT("中",A1,"文")',
        "B8": "=A1+A2*2", "B9": "=SUM(A1:A3)/COUNT(A1:A3)",
        "B10": '=IFERROR(1/0,"safe")', "B11": '=IF(A1>100,"no",A2)',
        "B12": '=CONCAT("A","B")&"C"',
        "C1": "=A1/0", "C2": '=IF(A1>5,"ok",1/0)', "C3": "=A1+A2",
        "C4": "=CONCAT(A1:A3)", "C5": "=IFERROR(A1/0,SUM(A1:A3))",
        "C6": "=B1*2", "D1": "=SUM(A1:A3)/COUNT(A1:A3)", "D2": "=ROUND(10/3,2)",
    }
    rows = []
    for r in range(1, 13):
        parts = ['<row r="%d">' % r]
        for col in ("A", "B", "C", "D"):
            ref = "%s%d" % (col, r)
            value = cells.get(ref)
            if value is None:
                continue
            if value.startswith("="):
                parts.append('<c r="%s"><f>%s</f></c>' % (ref, value[1:]))
            else:
                parts.append('<c r="%s"><v>%s</v></c>' % (ref, value))
        parts.append('</row>')
        rows.append("".join(parts))
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<dimension ref="A1:D12"/><sheetFormatPr defaultRowHeight="15"/>'
        '<sheetData>' + "".join(rows) + '</sheetData></worksheet>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="公式" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '</styleSheet>'
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
    return path


def make_broken():
    (OUT / "broken.xlsx").write_bytes(b"this is not a zip file at all")


def make_encrypted():
    # Legacy OLE2 signature: the backend must name it clearly rather than
    # reporting a generic ZIP error.
    (OUT / "encrypted.xlsx").write_bytes(
        bytes.fromhex("d0cf11e0a1b11ae1") + b"\x00" * 128
    )


if __name__ == "__main__":
    make_small()
    make_features()
    make_freeze()
    make_big()
    make_stream()
    make_shared()
    make_formula()
    make_broken()
    make_encrypted()
    for name in ("small.xlsx", "features.xlsx", "freeze.xlsx", "stream.xlsx", "shared.xlsx",
                 "formula.xlsx",
                 "big.xlsx", "broken.xlsx", "encrypted.xlsx"):
        p = OUT / name
        print("%-16s %10d bytes" % (name, p.stat().st_size))
