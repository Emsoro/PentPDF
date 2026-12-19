#!/usr/bin/env python3
"""Generate the large XLSX stress files requested for manual testing.

The files are written as streaming OOXML so the 1,000,000 x 50 workbook does
not have to be held in memory by openpyxl/xlsxwriter.
"""

import argparse
import os
import sys
import time
import zipfile
from xml.sax.saxutils import escape


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def column_letter(index):
    """1-based column index -> Excel letters (1 -> A, 27 -> AA)."""
    out = ""
    while index:
        index, rem = divmod(index - 1, 26)
        out = chr(65 + rem) + out
    return out


def xml_escape(value):
    return escape(str(value))


def font_xml(name="Calibri", size=11, bold=False, italic=False,
             underline=False, strike=False, color="FF000000", family=2):
    parts = ["<font>"]
    if bold:
        parts.append("<b/>")
    if italic:
        parts.append("<i/>")
    if strike:
        parts.append("<strike/>")
    if underline:
        parts.append("<u/>")
    parts.append(f'<sz val="{size}"/>')
    parts.append(f'<color rgb="{color}"/>')
    parts.append(f'<name val="{xml_escape(name)}"/>')
    parts.append(f'<family val="{family}"/></font>')
    return "".join(parts)


def fill_xml(color=None):
    if color is None:
        return '<fill><patternFill patternType="none"/></fill>'
    return ('<fill><patternFill patternType="solid">'
            f'<fgColor rgb="{color}"/><bgColor indexed="64"/>'
            '</patternFill></fill>')


def border_xml_thin():
    edge = '<{0} style="thin"><color rgb="FFBFBFBF"/></{0}>'
    return ("<border>" + edge.format("left") + edge.format("right") +
            edge.format("top") + edge.format("bottom") +
            '<diagonal/></border>')


def style_xf(font=0, fill=0, border=0, apply=True):
    attrs = [f'fontId="{font}"', f'fillId="{fill}"', f'borderId="{border}"',
             'numFmtId="0"', 'xfId="0"']
    if apply:
        attrs += ['applyFont="1"', 'applyFill="1"', 'applyBorder="1"']
    return "<xf " + " ".join(attrs) + "/>"


def styles_xml(fonts, fills, xfs, borders=None):
    if borders is None:
        borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>',
                   border_xml_thin()]
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{MAIN_NS}">'
        f'<fonts count="{len(fonts)}">' + "".join(fonts) + '</fonts>'
        f'<fills count="{len(fills)}">' + "".join(fills) + '</fills>'
        f'<borders count="{len(borders)}">' + "".join(borders) + '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(xfs)}">' + "".join(xfs) + '</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '<dxfs count="0"/>'
        '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
        '</styleSheet>'
    )


def workbook_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
        '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
        '</workbook>'
    )


def package_parts(styles):
    return {
        "[Content_Types].xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            '</Types>',
        "_rels/.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            f'<Relationship Id="rId3" Type="{REL_NS}/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>',
        "docProps/core.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/">'
            '<dc:title>PentPdf XLSX stress test</dc:title>'
            '<dc:creator>PentPdf</dc:creator></cp:coreProperties>',
        "docProps/app.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
            '<Application>PentPdf test generator</Application></Properties>',
        "xl/workbook.xml": workbook_xml(),
        "xl/_rels/workbook.xml.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>'
            f'<Relationship Id="rId2" Type="{REL_NS}/styles" Target="styles.xml"/>'
            '</Relationships>',
        "xl/styles.xml": styles,
    }


def sheet_header(rows, cols):
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{MAIN_NS}">'
        f'<dimension ref="A1:{column_letter(cols)}{rows}"/>'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
        '</sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        '<cols><col min="1" max="1" width="10" customWidth="1"/>'
        '<col min="2" max="2" width="20" customWidth="1"/>'
        f'<col min="3" max="{cols}" width="14" customWidth="1"/></cols>'
        '<sheetData>'
    )


def inline_cell(ref, text, style=None):
    attr = f' s="{style}"' if style else ""
    return (f'<c r="{ref}" t="inlineStr"{attr}><is><t xml:space="preserve">'
            f'{xml_escape(text)}</t></is></c>')


def numeric_cell(ref, value, style=None):
    attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{attr}><v>{value}</v></c>'


def formula_string_cell(ref, formula, cached, style=None):
    attr = f' s="{style}"' if style else ""
    return (f'<c r="{ref}" t="str"{attr}><f>{xml_escape(formula)}</f>'
            f'<v>{xml_escape(cached)}</v></c>')


def rich_cell(ref, style, runs):
    """runs = [(text, rPr_xml), ...]; each run has independent character style."""
    pieces = []
    for text, rpr in runs:
        pieces.append(f'<r>{rpr}<t xml:space="preserve">{xml_escape(text)}</t></r>')
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is>' + "".join(pieces) + '</is></c>'


def write_row(stream, row_number, cells):
    stream.write((f'<row r="{row_number}">' + "".join(cells) + '</row>').encode("utf-8"))


def open_writer(path, styles):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    zf = zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED, allowZip64=True, compresslevel=4)
    for name, xml in package_parts(styles).items():
        zf.writestr(name, xml.encode("utf-8"))
    return zf


def base_styles():
    fonts = [font_xml(), font_xml(bold=True)]
    fills = [fill_xml(), fill_xml("FFE7E6E6")]  # only one explicit solid needed
    # Excel requires fills[0] = none and fills[1] = gray125.
    fills = [fill_xml(None), fill_xml("FFE7E6E6"), fill_xml("FFE7E6E6")]
    # Keep the standard gray125 placeholder at index 1 for strict readers.
    fills[1] = '<fill><patternFill patternType="gray125"/></fill>'
    xfs = [style_xf(0, 0, 0, False), style_xf(1, 2, 1)]
    return styles_xml(fonts, fills, xfs)


def generate_large(path, rows, cols, progress_every=100000):
    styles = base_styles()
    headers = ["ID", "Name", "Category"] + [f"Value {i}" for i in range(4, cols + 1)]
    letters = [column_letter(i) for i in range(1, cols + 1)]
    categories = ["Alpha", "Beta", "Gamma", "Delta", "Epsilon"]
    zf = open_writer(path, styles)
    t0 = time.time()
    with zf.open("xl/worksheets/sheet1.xml", "w", force_zip64=True) as ws:
        ws.write(sheet_header(rows + 1, cols).encode("utf-8"))
        write_row(ws, 1, [inline_cell(f"{letters[i]}1", headers[i], 1) for i in range(cols)])
        buf = []
        for r in range(2, rows + 2):
            rn = r - 1
            cells = [
                numeric_cell(f"A{r}", rn),
                inline_cell(f"B{r}", f"Name-{rn:07d}"),
                inline_cell(f"C{r}", categories[rn % len(categories)]),
            ]
            base = rn * cols
            cells.extend(numeric_cell(f"{letters[c]}{r}", base + c + 1) for c in range(3, cols))
            buf.append('<row r="%d">%s</row>' % (r, "".join(cells)))
            if len(buf) >= 2048:
                ws.write("".join(buf).encode("utf-8"))
                buf.clear()
            if rn % progress_every == 0:
                print(f"  {os.path.basename(path)}: {rn}/{rows} rows "
                      f"({time.time() - t0:.1f}s)", flush=True)
        if buf:
            ws.write("".join(buf).encode("utf-8"))
        ws.write(b"</sheetData></worksheet>")
    zf.close()
    print(f"  done {os.path.basename(path)} ({time.time() - t0:.1f}s)", flush=True)


def generate_formulas(path, rows=100000, cols=30):
    styles = base_styles()
    headers = ["First", "Last", "Dept", "Code", "Year",
               "Full Name", "Last (Dept)", "First-Code", "Dept / Year", "Summary"]
    headers += [f"Metric {i}" for i in range(1, cols - len(headers) + 1)]
    letters = [column_letter(i) for i in range(1, cols + 1)]
    depts = ["Engineering", "Sales", "Support", "Finance", "HR"]
    zf = open_writer(path, styles)
    t0 = time.time()
    with zf.open("xl/worksheets/sheet1.xml", "w", force_zip64=True) as ws:
        ws.write(sheet_header(rows + 1, cols).encode("utf-8"))
        write_row(ws, 1, [inline_cell(f"{letters[i]}1", headers[i], 1) for i in range(cols)])
        buf = []
        for r in range(2, rows + 2):
            rn = r - 1
            first = f"First{rn:05d}"
            last = f"Last{rn:05d}"
            dept = depts[rn % len(depts)]
            code = 100000 + rn
            year = 2019 + (rn % 7)
            cells = [
                inline_cell(f"A{r}", first),
                inline_cell(f"B{r}", last),
                inline_cell(f"C{r}", dept),
                numeric_cell(f"D{r}", code),
                numeric_cell(f"E{r}", year),
                formula_string_cell(f"F{r}", f'A{r}&" "&B{r}', f"{first} {last}"),
                formula_string_cell(f"G{r}", f'B{r}&" ("&C{r}&")"', f"{last} ({dept})"),
                formula_string_cell(f"H{r}", f'A{r}&"-"&D{r}', f"{first}-{code}"),
                formula_string_cell(f"I{r}", f'C{r}&" / "&E{r}', f"{dept} / {year}"),
                formula_string_cell(f"J{r}", f'B{r}&" #"&D{r}&" / "&E{r}',
                                    f"{last} #{code} / {year}"),
            ]
            for c in range(10, cols):
                cells.append(numeric_cell(f"{letters[c]}{r}", rn * 100 + c))
            buf.append('<row r="%d">%s</row>' % (r, "".join(cells)))
            if len(buf) >= 2048:
                ws.write("".join(buf).encode("utf-8"))
                buf.clear()
            if rn % 25000 == 0:
                print(f"  {os.path.basename(path)}: {rn}/{rows} rows "
                      f"({time.time() - t0:.1f}s)", flush=True)
        if buf:
            ws.write("".join(buf).encode("utf-8"))
        ws.write(b"</sheetData></worksheet>")
    zf.close()
    print(f"  done {os.path.basename(path)} ({time.time() - t0:.1f}s)", flush=True)


def rich_styles():
    fonts = [
        font_xml(),
        font_xml("Arial", 11, bold=True, color="FF1F4E79"),
        font_xml("Times New Roman", 12, italic=True, color="FFC00000"),
        font_xml("Courier New", 10),
        font_xml("Calibri", 14, bold=True, underline=True, color="FF008000"),
        font_xml("Arial", 12, italic=True, underline=True, strike=True,
                 color="FF7030A0"),
        font_xml("Segoe UI", 11, bold=True, color="FFFFFFFF"),
        font_xml("Georgia", 13, color="FF404040"),
    ]
    fills = [
        fill_xml(None),
        '<fill><patternFill patternType="gray125"/></fill>',
        fill_xml("FFFFF2CC"),
        fill_xml("FFDDEBF7"),
        fill_xml("FFE2EFDA"),
        fill_xml("FFFCE4D6"),
        fill_xml("FFE4DFEC"),
        fill_xml("FFFFD966"),
        fill_xml("FF4472C4"),
        fill_xml("FFC6EFCE"),
    ]
    xfs = [
        style_xf(0, 0, 0, False),
        style_xf(1, 3, 1),
        style_xf(2, 2, 1),
        style_xf(3, 3, 1),
        style_xf(4, 4, 1),
        style_xf(5, 5, 1),
        style_xf(6, 8, 0),
        style_xf(7, 6, 1),
        style_xf(1, 7, 1),
        style_xf(3, 9, 1),
        style_xf(2, 3, 1),
        style_xf(5, 7, 1),
    ]
    return styles_xml(fonts, fills, xfs)


def rich_text_runs(rn, c):
    return [
        (f"Bold {rn}-{c} ",
         '<rPr><rFonts ascii="Arial" hAnsi="Arial"/><b/><sz val="11"/>'
         '<color rgb="FF1F4E79"/></rPr>'),
        ("Italic ",
         '<rPr><rFonts ascii="Times New Roman" hAnsi="Times New Roman"/><i/>'
         '<sz val="12"/><color rgb="FFC00000"/></rPr>'),
        ("Underline ",
         '<rPr><rFonts ascii="Calibri" hAnsi="Calibri"/><u/><sz val="11"/>'
         '<color rgb="FF008000"/></rPr>'),
        (f"R{rn}C{c}",
         '<rPr><rFonts ascii="Calibri" hAnsi="Calibri"/><sz val="11"/>'
         '<color rgb="FF333333"/></rPr>'),
    ]


def generate_styles(path, rows=100000, cols=20):
    styles = rich_styles()
    letters = [column_letter(i) for i in range(1, cols + 1)]
    headers = ["ID"] + [f"Text {i}" for i in range(1, cols)]
    zf = open_writer(path, styles)
    t0 = time.time()
    with zf.open("xl/worksheets/sheet1.xml", "w", force_zip64=True) as ws:
        ws.write(sheet_header(rows + 1, cols).encode("utf-8"))
        write_row(ws, 1, [inline_cell(f"{letters[i]}1", headers[i], 1) for i in range(cols)])
        buf = []
        for r in range(2, rows + 2):
            rn = r - 1
            cells = [numeric_cell(f"A{r}", rn)]
            rich_all = rn <= 100 or rn % 1000 == 0
            for c in range(1, cols):
                ref = f"{letters[c]}{r}"
                style = 2 + ((rn + c) % 8)
                if rich_all:
                    cells.append(rich_cell(ref, style, rich_text_runs(rn, c)))
                elif c == 1:
                    # Every row still exercises per-cell mixed runs.
                    cells.append(rich_cell(ref, style, rich_text_runs(rn, c)[:2]))
                else:
                    cells.append(inline_cell(ref, f"Row {rn} Col {c + 1}", style))
            buf.append('<row r="%d">%s</row>' % (r, "".join(cells)))
            if len(buf) >= 1024:
                ws.write("".join(buf).encode("utf-8"))
                buf.clear()
            if rn % 25000 == 0:
                print(f"  {os.path.basename(path)}: {rn}/{rows} rows "
                      f"({time.time() - t0:.1f}s)", flush=True)
        if buf:
            ws.write("".join(buf).encode("utf-8"))
        ws.write(b"</sheetData></worksheet>")
    zf.close()
    print(f"  done {os.path.basename(path)} ({time.time() - t0:.1f}s)", flush=True)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--out", default=os.path.join("build", "xlsx-test"))
    parser.add_argument("--only", choices=["large", "formulas", "styles"], default=None)
    args = parser.parse_args()
    out = args.out
    os.makedirs(out, exist_ok=True)
    jobs = []
    if args.only in (None, "large"):
        jobs.append(("large_100k_rows_20_cols.xlsx", lambda p: generate_large(p, 100000, 20)))
        jobs.append(("large_1m_rows_50_cols.xlsx", lambda p: generate_large(p, 1000000, 50)))
    if args.only in (None, "formulas"):
        jobs.append(("formulas_100k_rows_30_cols.xlsx",
                     lambda p: generate_formulas(p, 100000, 30)))
    if args.only in (None, "styles"):
        jobs.append(("styles_100k_rows_20_cols.xlsx",
                     lambda p: generate_styles(p, 100000, 20)))
    for name, fn in jobs:
        print(f"generating {name}", flush=True)
        fn(os.path.join(out, name))
    return 0


if __name__ == "__main__":
    sys.exit(main())
