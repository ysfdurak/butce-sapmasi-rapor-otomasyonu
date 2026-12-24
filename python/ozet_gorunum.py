"""Yönetici Özeti sayfasının görünümü: kartlar, etiketli grafikler ve tablolar.

Python raporu (analiz.add_executive_sheet) ve Power Query şablonu (tools/pq_sablon.build_ozet) aynı düzeni buradan kurar;
makro (MakroAnaliz.WriteExecutive) aynı satır ve renkleri kendi yazar. İçeriği (değer ya da formül) çağıran verir.
Neden: sayfa iki sütunluk bir sayı listesiydi; yönetici ilk bakışta sonucu göremiyordu (kullanıcı geri bildirimi, 23 Aralık 2026).
"""

from __future__ import annotations

INK, MUTED, LINE, CARD = "1F2D3A", "66757F", "D5DDE3", "F4F7F9"
BLUE, GREY, RED, GREEN = "2F5D7C", "B4C2CC", "BE303A", "1B754C"
WIDTHS = {"A": 21, "B": 21, "C": 10, "D": 32, "E": 20, "F": 20, "G": 22, "H": 14}
HEAD, CARDS, MONTHLY, SPLIT, TABLES = 4, 6, 10, 26, 44   # bölümlerin ilk satırları
DATA = MONTHLY + 1                                         # gizli grafik verisinin başlık satırı (K:U)
TOP_BARS, GROUP_BARS = 10, 8
# Milyon üstü "3.449,4 mn TL", altı tam lira. Hücredeki değer değişmez.
BIG = '[>=1000000]#,##0.0,," mn TL";[<=-1000000]-#,##0.0,," mn TL";#,##0" TL"'
LABEL = "#,##0.0;-#,##0.0;;"      # grafik etiketi: sıfır yazılmaz
WHOLE = "#,##0;-#,##0;0"


def label_list(number_format, size, color):
    """Değer etiketi. sourceLinked="0" açıkça yazılır: openpyxl yazmıyor, o zaman LibreOffice hücrenin uzun biçimini kullanıyor."""
    from openpyxl.chart.label import DataLabelList
    from openpyxl.xml.functions import Element

    DataLabelList.numFmt.to_tree = lambda tagname=None, value=None, namespace=None: (
        None if value is None else Element(tagname, {"formatCode": value, "sourceLinked": "0"}))
    labels = DataLabelList()
    labels.showVal = True
    labels.showSerName = labels.showCatName = labels.showLegendKey = labels.showPercent = False
    labels.numFmt = number_format
    labels.txPr = _text(size, color)
    return labels


def _side(color=LINE, style="thin"):
    from openpyxl.styles import Side

    return Side(style=style, color=color)


def prepare(ws):
    from openpyxl.worksheet.properties import PageSetupProperties

    for column, width in WIDTHS.items():
        ws.column_dimensions[column].width = width
    for column in "IJKLMNOPQRSTU":
        ws.column_dimensions[column].hidden = column not in "I"
    ws.column_dimensions["I"].width = 3
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True


def heading(ws, title, subtitle):
    from openpyxl.styles import Alignment, Font

    ws["A1"], ws["A2"] = title, subtitle
    ws["A1"].font = Font(name="Calibri", size=20, bold=True, color=INK)
    ws["A2"].font = Font(name="Calibri", size=11, color=MUTED)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A{HEAD}:H{HEAD}")
    ws[f"A{HEAD}"].alignment = Alignment(wrap_text=True, vertical="center")
    ws[f"A{HEAD}"].font = Font(name="Calibri", size=12, color=INK)
    ws.row_dimensions[HEAD].height = 54


def card(ws, index, label, value, note, note_color=MUTED):
    """index 0–3: her kart iki sütun; üstte ince renkli çizgi, büyük sayı, altında karşılaştırma."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill

    first, second = "ACEG"[index], "BDFH"[index]
    fill = PatternFill("solid", fgColor=CARD)
    gap = _side("FFFFFF", "thick")
    for offset, (content, font, height) in enumerate((
        (label, Font(name="Calibri", size=10, color=MUTED), 22),
        (value, Font(name="Calibri", size=20, bold=True, color=INK), 32),
        (note, Font(name="Calibri", size=10, color=note_color, bold=note_color != MUTED), 22),
    )):
        row = CARDS + offset
        ws.row_dimensions[row].height = height
        for column in (first, second):
            ws[f"{column}{row}"].fill = fill
            ws[f"{column}{row}"].border = Border(
                top=_side(BLUE, "medium") if offset == 0 else None, right=gap if column == second and index < 3 else None)
        ws.merge_cells(f"{first}{row}:{second}{row}")
        cell = ws[f"{first}{row}"]
        cell.value, cell.font = content, font
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws[f"{first}{CARDS + 1}"].number_format = BIG


def section(ws, row, title):
    from openpyxl.styles import Font

    ws.cell(row, 1, title).font = Font(name="Calibri", size=12, bold=True, color=INK)
    ws.row_dimensions[row].height = 22


def table_header(ws, row, titles, numeric=()):
    from openpyxl.styles import Alignment, Border, Font

    for column, title in enumerate(titles, 1):
        cell = ws.cell(row, column, title)
        cell.font = Font(name="Calibri", size=10, bold=True, color=MUTED)
        cell.border = Border(bottom=_side("9FB0BC"))
        cell.alignment = Alignment(horizontal="right" if column in numeric else "left", vertical="bottom", wrap_text=True)
    ws.row_dimensions[row].height = 20


def table_row(ws, row, columns=8):
    from openpyxl.styles import Border, Font

    for column in range(1, columns + 1):
        if not ws.cell(row, column).font.b:
            ws.cell(row, column).font = Font(name="Calibri", size=11, color=INK)
        ws.cell(row, column).border = Border(bottom=_side("E8EDF0"))
    ws.row_dimensions[row].height = 18


def _text(size, color, bold=False):
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties

    props = CharacterProperties(sz=size * 100, b=bold, solidFill=color)
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)])


def _title(chart, text):
    """text: sabit başlık ya da (hazır metin, hücre): başlık hücreden okunur (Power Query şablonu; birim veriye göre değişir)."""
    from openpyxl.chart.layout import Layout, ManualLayout
    from openpyxl.chart.title import Title
    from openpyxl.chart.text import RichText, Text
    from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties, RegularTextRun

    props = CharacterProperties(sz=1200, b=True, solidFill=INK)
    if isinstance(text, tuple):
        from openpyxl.chart.data_source import StrData, StrRef, StrVal

        ready, cell = text
        chart.title = Title(tx=Text(strRef=StrRef(f=f"'Yönetici Özeti'!{cell}", strCache=StrData(ptCount=1, pt=[StrVal(idx=0, v=ready)]))),
                            txPr=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)]))
    else:
        chart.title = Title(tx=Text(rich=RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), r=[RegularTextRun(rPr=props, t=text)])])))
    chart.title.layout = Layout(manualLayout=ManualLayout(xMode="edge", yMode="edge", x=0.01, y=0.02))


def _finish(chart, width, height):
    """Eksen çizgisi ve kılavuz yok: sayı etikette yazar. Kategori adları okunur kalır."""
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from butce import grafik_yerlesimi

    grafik_yerlesimi(chart)
    chart.y_axis.delete = True
    chart.y_axis.majorGridlines = None
    chart.x_axis.majorTickMark = "none"
    chart.x_axis.txPr = _text(9, INK)
    chart.x_axis.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="C5CFD6", w=9525))
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    chart.visible_cells_only = False
    chart.roundedCorners = False
    chart.width, chart.height = width, height
    return chart


def _pinned(chart, first, top, last, bottom):
    """Grafik hücrelere sabitlenir: santimetreyle verilen genişlik Excel'de yandaki grafiğin üstüne biniyordu."""
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.utils import column_index_from_string as index

    chart.anchor = TwoCellAnchor(editAs="oneCell", _from=AnchorMarker(col=index(first) - 1, row=top - 1),
                                 to=AnchorMarker(col=index(last), row=bottom))
    return chart


def _series(chart, ref, color, label_color=INK):
    chart.add_data(ref, titles_from_data=True)
    series = chart.series[-1]
    series.graphicalProperties.solidFill = color
    series.graphicalProperties.line.noFill = True
    series.invertIfNegative = False
    series.dLbls = label_list(LABEL, 9, label_color)
    return series


def monthly_chart(ws, title, count, second=True, from_zero=True):
    """K:M: ay, gerçekleşen, karşılaştırma (milyon ya da tam TL)."""
    from openpyxl.chart import BarChart, Reference

    chart = BarChart()
    # Tek ayda iki sütun bütün sayfayı kaplamasın
    chart.type, chart.gapWidth, chart.overlap = "col", {1: 320, 2: 160}.get(count, 45), -4
    # Excel yakın değerlerde ekseni sıfırdan başlatmaz: 358, 393'ün üçte biri gibi görünüyordu (24 Aralık 2026)
    chart.y_axis.scaling.min = 0 if from_zero else None
    last = DATA + count
    _series(chart, Reference(ws, min_col=12, min_row=DATA, max_row=last), BLUE)
    if second:
        _series(chart, Reference(ws, min_col=13, min_row=DATA, max_row=last), GREY, MUTED)
    chart.set_categories(Reference(ws, min_col=11, min_row=DATA + 1, max_row=last))
    _title(chart, title)
    chart.legend.position = "t"
    ws.add_chart(_pinned(_finish(chart, 27.4, 7.9), "A", MONTHLY, "H", SPLIT - 2))


def variance_chart(ws, title, column, count, first, last_column):
    """column: ad sütunu; sağındaki iki sütun bütçe üstü (kırmızı) ve altı (yeşil). Aynı satırda yalnız biri dolu."""
    from openpyxl.chart import BarChart, Reference

    chart = BarChart()
    chart.type, chart.grouping, chart.gapWidth, chart.overlap = "bar", "clustered", 40, 100
    last = DATA + count
    _series(chart, Reference(ws, min_col=column + 1, min_row=DATA, max_row=last), RED)
    _series(chart, Reference(ws, min_col=column + 2, min_row=DATA, max_row=last), GREEN)
    chart.set_categories(Reference(ws, min_col=column, min_row=DATA + 1, max_row=last))
    _title(chart, title)
    chart.legend.position = "b"
    chart.x_axis.scaling.orientation = "maxMin"
    ws.add_chart(_pinned(_finish(chart, 14, 8.9), first, SPLIT, last_column, TABLES - 2))


# Pano ve Trend: tutar hücrede tam durur, etikette kısalır. Filtre küçük bir bölüme inince tam lira yazılır.
SHORT = '[>=1000000]#,##0.0,,;[<=-1000000]-#,##0.0,,;#,##0'
SHORT_MN = '[>=1000000]#,##0.0,," mn";[<=-1000000]-#,##0.0,," mn";#,##0'


def labelled(chart, width, height, colors=(BLUE, GREY), number_format=SHORT_MN, line_color="9A7B2F"):
    """Pano ve Trend grafikleri: her çubukta etiket, değer ekseni ve kılavuz yok; çizgi (önceki yıl) etiketsiz kalır."""
    from openpyxl.chart import LineChart
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from butce import grafik_yerlesimi

    title = "".join(r.t for p in chart.title.tx.rich.p for r in p.r or [])
    grafik_yerlesimi(chart)
    _title(chart, title)
    chart.title.overlay = False
    for part in getattr(chart, "_charts", None) or [chart]:
        part.y_axis.delete = True
        part.y_axis.majorGridlines = None
        part.x_axis.majorTickMark = "none"
        part.x_axis.txPr = _text(9, INK)
        part.x_axis.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="C5CFD6", w=9525))
        line = isinstance(part, LineChart)
        for i, series in enumerate(part.series):
            alone = len(getattr(chart, "_charts", None) or [chart]) == 1
            if line:
                series.graphicalProperties = GraphicalProperties(
                    ln=LineProperties(solidFill=BLUE if alone else line_color, w=22225))
                series.smooth = False
                if not alone:
                    continue
            else:
                series.graphicalProperties = GraphicalProperties(solidFill=colors[i % len(colors)])
                series.graphicalProperties.line.noFill = True
                series.invertIfNegative = False
            series.dLbls = label_list(number_format, 8, MUTED if i else INK)
            if line:
                series.dLbls.position = "t"
        if not line:
            if part.type == "col":  # sütunun boyu tutarla orantılı kalsın
                part.y_axis.scaling.min = 0
            part.gapWidth = 45
            part.overlap = -4 if len(part.series) > 1 else 0
    if chart.legend is not None:
        chart.legend.position = "t"
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    chart.roundedCorners = False
    chart.width, chart.height = width, height
    return chart
