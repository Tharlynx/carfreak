from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "Bakım Takip.xlsx"


def inline_cell(ref, value, style=0):
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{escape(str(value))}</t></is></c>'


def formula_cell(ref, formula, style=0):
    return f'<c r="{ref}" s="{style}"><f>{escape(formula)}</f></c>'


def blank_cell(ref, style=0):
    return f'<c r="{ref}" s="{style}"/>'


def row_xml(number, cells, height=None):
    attrs = f' r="{number}"'
    if height is not None:
        attrs += f' ht="{height}" customHeight="1"'
    return f'<row{attrs}>' + "".join(cells) + "</row>"


def cols_xml(columns):
    items = []
    for index, width in enumerate(columns, start=1):
        items.append(f'<col min="{index}" max="{index}" width="{width}" customWidth="1"/>')
    return "<cols>" + "".join(items) + "</cols>"


def worksheet_xml(rows, columns, dimension, merges=None, auto_filter=None, freeze_rows=0, tab_color=None):
    merges = merges or []
    sheet_pr = f'<sheetPr><tabColor rgb="{tab_color}"/></sheetPr>' if tab_color else ""
    if freeze_rows:
        top_left = f"A{freeze_rows + 1}"
        view = (
            '<sheetViews><sheetView showGridLines="0" workbookViewId="0">'
            f'<pane ySplit="{freeze_rows}" topLeftCell="{top_left}" activePane="bottomLeft" state="frozen"/>'
            f'<selection pane="bottomLeft" activeCell="{top_left}" sqref="{top_left}"/>'
            '</sheetView></sheetViews>'
        )
    else:
        view = '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
    row_xml_items = [row_xml(number, rows[number]) for number in sorted(rows)]
    auto_filter_xml = f'<autoFilter ref="{auto_filter}"/>' if auto_filter else ""
    merge_xml = ""
    if merges:
        merge_xml = f'<mergeCells count="{len(merges)}">' + "".join(
            f'<mergeCell ref="{merge}"/>' for merge in merges
        ) + "</mergeCells>"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'{sheet_pr}<dimension ref="{dimension}"/>{view}'
        '<sheetFormatPr defaultRowHeight="18"/>'
        f'{cols_xml(columns)}<sheetData>{"".join(row_xml_items)}</sheetData>'
        f'{auto_filter_xml}{merge_xml}'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
        '</worksheet>'
    )


def dashboard_sheet():
    rows = {}
    rows[1] = [inline_cell("A1", "BAKIM TAKİP  |  ARAÇ BAKIM TAKİBİ", 1)]
    rows[2] = []
    rows[3] = [inline_cell("A3", "Plakaya tıklayın; aracın bakım geçmişi sağ panelde açılsın.", 2)]
    rows[5] = [
        inline_cell("A5", "Plaka", 3),
        inline_cell("B5", "Marka", 3),
        inline_cell("C5", "Model", 3),
        inline_cell("D5", "Yıl", 3),
        inline_cell("E5", "Kayıt Sayısı", 3),
        inline_cell("G5", "NASIL KULLANILIR?", 7),
    ]
    notes = {
        6: "1. Araçlar sayfasında yeni araç ekleyin.",
        7: "2. Bakım Kayıtları sayfasında bakım girin.",
        8: "3. Soldaki plakaya tıklayın.",
    }
    for number in range(6, 206):
        source = number - 4
        cells = [
            formula_cell(f"A{number}", f"IF('Araçlar'!A{source}=\"\",\"\",'Araçlar'!A{source})", 8),
            formula_cell(f"B{number}", f"IF('Araçlar'!B{source}=\"\",\"\",'Araçlar'!B{source})", 4),
            formula_cell(f"C{number}", f"IF('Araçlar'!C{source}=\"\",\"\",'Araçlar'!C{source})", 4),
            formula_cell(f"D{number}", f"IF('Araçlar'!D{source}=\"\",\"\",'Araçlar'!D{source})", 10),
            formula_cell(
                f"E{number}",
                f"IF(A{number}=\"\",\"\",COUNTIF('Bakım Kayıtları'!$B$2:$B$1000,A{number}))",
                10,
            ),
        ]
        if number in notes:
            cells.append(inline_cell(f"G{number}", notes[number], 9))
        rows[number] = cells
    rows[10] = [inline_cell("G10", "SEÇİLİ ARAÇ", 7), blank_cell("I10", 8)]
    rows[12] = [
        inline_cell("G12", "Tarih", 3),
        inline_cell("H12", "Bakım Türü", 3),
        inline_cell("I12", "Açıklama", 3),
        inline_cell("J12", "Kilometre", 3),
        inline_cell("K12", "Maliyet", 3),
        inline_cell("L12", "Servis", 3),
    ]
    for number in range(13, 213):
        rows.setdefault(number, []).extend(
            [
                blank_cell(f"G{number}", 5),
                blank_cell(f"H{number}", 4),
                blank_cell(f"I{number}", 4),
                blank_cell(f"J{number}", 10),
                blank_cell(f"K{number}", 6),
                blank_cell(f"L{number}", 4),
            ]
        )
    rows[214] = [inline_cell("G214", "Geçmişi görmek için soldaki plakaya tıklayın. En fazla 200 kayıt gösterilir.", 9)]
    merges = [
        "A1:L2",
        "A3:L3",
        "G5:L5",
        "G6:L6",
        "G7:L7",
        "G8:L8",
        "G10:H10",
        "I10:L10",
        "G214:L214",
    ]
    return worksheet_xml(
        rows,
        [16, 18, 18, 8, 14, 3, 14, 18, 36, 12, 12, 20],
        "A1:L214",
        merges=merges,
        auto_filter="A5:E205",
        freeze_rows=5,
        tab_color="FF17365D",
    )


def vehicles_sheet():
    rows = {1: [inline_cell(f"{column}1", value, 3) for column, value in zip("ABCDE", ["Plaka", "Marka", "Model", "Yıl", "Aktif"])]}
    for number in range(2, 202):
        rows[number] = [
            blank_cell(f"A{number}", 8),
            blank_cell(f"B{number}", 4),
            blank_cell(f"C{number}", 4),
            blank_cell(f"D{number}", 10),
            blank_cell(f"E{number}", 4),
        ]
    return worksheet_xml(
        rows,
        [16, 20, 20, 10, 10],
        "A1:E201",
        auto_filter="A1:E201",
        freeze_rows=1,
        tab_color="FF2F75B5",
    )


def maintenance_sheet():
    headers = ["Tarih", "Plaka", "Bakım Türü", "Açıklama", "Kilometre", "Maliyet", "Servis"]
    rows = {1: [inline_cell(f"{column}1", value, 3) for column, value in zip("ABCDEFG", headers)]}
    for number in range(2, 202):
        rows[number] = [
            blank_cell(f"A{number}", 5),
            blank_cell(f"B{number}", 8),
            blank_cell(f"C{number}", 4),
            blank_cell(f"D{number}", 4),
            blank_cell(f"E{number}", 10),
            blank_cell(f"F{number}", 6),
            blank_cell(f"G{number}", 4),
        ]
    return worksheet_xml(
        rows,
        [14, 16, 20, 40, 14, 14, 24],
        "A1:G201",
        auto_filter="A1:G201",
        freeze_rows=1,
        tab_color="FF70AD47",
    )


STYLES_XML = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>
    <numFmt numFmtId="165" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="6">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF666666"/><name val="Calibri"/></font>
    <font><b/><sz val="12"/><color rgb="FF17365D"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF2F75B5"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF17365D"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFD9EAF7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2F75B5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2F0D9"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9E1F2"/></left>
      <right style="thin"><color rgb="FFD9E1F2"/></right>
      <top style="thin"><color rgb="FFD9E1F2"/></top>
      <bottom style="thin"><color rgb="FFD9E1F2"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="11">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="3" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment wrapText="1" vertical="top"/></xf>
    <xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"""


def workbook_xml():
    sheets = [("Anasayfa", 1, "rId1"), ("Araçlar", 2, "rId2"), ("Bakım Kayıtları", 3, "rId3")]
    sheet_items = "".join(
        f'<sheet name="{escape(name)}" sheetId="{sheet_id}" r:id="{rel_id}"/>'
        for name, sheet_id, rel_id in sheets
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<bookViews><workbookView activeTab="0"/></bookViews>'
        f'<sheets>{sheet_items}</sheets>'
        '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
        '</workbook>'
    )


def build():
    content_types = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    for index in range(1, 4):
        content_types.append(
            f'<Override PartName="/xl/worksheets/sheet{index}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    content_types.append("</Types>")

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""
    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"""
    files = {
        "[Content_Types].xml": "".join(content_types),
        "_rels/.rels": root_rels,
        "xl/workbook.xml": workbook_xml(),
        "xl/_rels/workbook.xml.rels": workbook_rels,
        "xl/styles.xml": STYLES_XML,
        "xl/worksheets/sheet1.xml": dashboard_sheet(),
        "xl/worksheets/sheet2.xml": vehicles_sheet(),
        "xl/worksheets/sheet3.xml": maintenance_sheet(),
    }
    with ZipFile(OUTPUT, "w", ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content.encode("utf-8"))
    with ZipFile(OUTPUT) as archive:
        for name in archive.namelist():
            if name.endswith(".xml") or name.endswith(".rels"):
                ElementTree.fromstring(archive.read(name))
    print(f"{OUTPUT} ({OUTPUT.stat().st_size} bayt)")


if __name__ == "__main__":
    build()
