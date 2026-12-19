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
    FormulaRule,
)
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
    headers = ["值", "文本", "结果"]
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    for r in range(2, 12):
        ws.cell(row=r, column=1, value=r)
        ws.cell(row=r, column=2, value="row%d" % r)
    ws["C2"] = "=A2*2"

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:C11"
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
    make_broken()
    make_encrypted()
    for name in ("small.xlsx", "features.xlsx", "freeze.xlsx",
                 "big.xlsx", "broken.xlsx", "encrypted.xlsx"):
        p = OUT / name
        print("%-16s %10d bytes" % (name, p.stat().st_size))
