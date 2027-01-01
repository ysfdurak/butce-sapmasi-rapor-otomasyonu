"""Power Query rapor şablonunu üretir: powerquery/Butce_Rapor_Sablonu.xlsx

Şablon makro içermez ve Excel 2016 ile uyumludur (yalnız SUMIFS, COUNTIFS, INDEX, MATCH, SUMPRODUCT, RANK gibi
klasik işlevler). Power Query sorgusu (powerquery/Butce_Veri.pq) tek tabloyu "Veri" sayfasının A1 hücresine
yükler; tüm rapor sayfaları bu tablodan formüllerle hesaplanır. Kapsam, rapor yılı, ay seçimi ve eşikler
Kontrol Paneli'nden değiştirilir ve yenileme gerektirmeden anında uygulanır.

Kullanım:
    python tools/pq_sablon.py                    # boş şablon (Veri sayfası sorgu yüklemesini bekler)
    python tools/pq_sablon.py --ornek CIKTI.xlsx # örnek veriyle dolu kopya (test ve tanıtım için)
"""

import argparse
import sys
from pathlib import Path

try:
    import openpyxl  # noqa: F401
except ImportError:  # tek başına çalıştırıldığında paketteki wheels'ten yükle (CI'da pip kurulumu yok)
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "python"))
    from bootstrap import dependencies
    dependencies()

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from pq_veri import COLUMNS  # noqa: E402
from butce import REVISION_GAP  # noqa: E402
import ozet_gorunum  # noqa: E402
from surum import CLOSING_FILE, PREVIOUS_FILE  # noqa: E402  (sütun adları Python raporuyla aynı)

MAXD, MAXL, MAXK, MAXI, MAXG, MAXR, MAXW, MAXM, MAXA = 60, 120, 2000, 80, 60, 1500, 1000, 500, 500
# İncelenecek uyarı sayısı: geçmiş kapanış dosyası olmadığını söyleyen bilgi satırları sayılmaz (butce.actionable)
WARNING_COUNT = (f"=COUNT('Uyarılar'!$A$2:$A${MAXW + MAXD + MAXG + 3})"
                 f"-COUNTIF('Uyarılar'!$E$2:$E${MAXW + MAXD + MAXG + 3},\"{REVISION_GAP}*\")")
BLOCKS = 40  # Giderler sayfasındaki bölüm bloğu sayısı
MAXO, MAXF = 2000, 200  # Açıklama Onayı satırı, girdi kaydı satırı
# Açıklama Onayı sayfası: Butce_Aciklama sorgusunun sütunları (A..W) ve sağındaki formül sütunları (Y..AA)
ONAY_COLS = ["Anahtar", "Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Açıklama", "Yazan", "Yazma tarihi",
             "Kapanış", "Aylar", "Gerçekleşen (dosyada)", "Bütçe (dosyada)", "Kaynak dosya", "Dosya tarihi",
             "Okuma notu", "Kaynakta", "Durum", "Onay notu", "Son işlem", "İşlemi yapan", "İşlem zamanı",
             "İşlem geçmişi", "Kayıtlı durum"]
OC = {name: L(i) for i, name in enumerate(ONAY_COLS, 1)}
ONAY = "'Açıklama Onayı'"
DURUMLAR = ["Bekliyor", "Onaylandı", "Reddedildi", "Bu döneme aktar"]
# _Bolum sayfasında aylık sütun blokları (1. ayın sütun numarası - 1)
RATIO0, DIP0, DIPMISS0 = 54, 66, 78  # BC..BN endeks oranları, BO..BZ aylık dip toplam, CA..CL dip eksik bayrağı
EXTRA0 = 91  # CM: bütçe sürümleri ve aylık fark sütunları
EXTRA2 = 119  # DO: bütçe tabloları ve bütçe değişimi sütunları (DO..EN)

# ----------------------------------------------------------------------------- Veri tablosu sütunları
V = {name: L(i) for i, name in enumerate(COLUMNS, 1)}
VKEY = "Veri!$A:$A"
VG = "Veri!$M:$X"  # G1..G12
VBO = "Veri!$Y:$AJ"  # B1..B12: kaynaktaki (orijinal) bütçe
VR = "Veri!$AK:$AV"  # R1..R12: ilk bütçe (bölümün yıl içindeki ilk kapanış dosyasındaki bütçe)
VB = "ButceAraligi"  # karşılaştırma bütçesi: Kontrol Paneli C7'ye göre güncel (VBO) veya ilk bütçe (VR)


def vcol(name):
    return f"Veri!${V[name]}:${V[name]}"


def find(key_expr):
    return f'IFERROR(MATCH({key_expr},{VKEY},0),"")'


# ----------------------------------------------------------------------------- Ortak hesap hücreleri ('_H')
H = "'_H'"
KAPYIL, KAPAY, YIL, BUTCEYILI, KAPSAM, SELCOUNT = (f"{H}!$B${r}" for r in (2, 3, 4, 5, 6, 7))
ESIK, ORAN, OZETN, TOLERANS = (f"{H}!$B${r}" for r in (8, 9, 10, 11))
FLAGS, YTDF, RESTF = f"{H}!$C$14:$N$14", f"{H}!$C$15:$N$15", f"{H}!$C$16:$N$16"
SELLIST = f"{H}!$C$18:$N$18"
P = "'Kontrol Paneli'"


def sel(r, rng=VG, flags=FLAGS):
    """Seçili ayların toplamı; seçili aylardan biri boşsa boş (Python 'total' kuralı)."""
    return (
        f'IF({r}="","",IF(SUMPRODUCT({flags}*ISNUMBER(INDEX({rng},{r},0)))<SUM({flags}),"",'
        f"SUMPRODUCT({flags}*INDEX({rng},{r},0))))"
    )


def pos(r, rng=VG, flags=FLAGS):
    """İşlem adedi gibi pozitif olması gereken toplam: seçili aylardan biri boş/sıfır/negatifse boş."""
    return (
        f'IF({r}="","",IF(SUMPRODUCT({flags}*(INDEX({rng},{r},0)>0))<SUM({flags}),"",'
        f"SUMPRODUCT({flags}*INDEX({rng},{r},0))))"
    )


def num(*cells):
    return "AND(" + ",".join(f"ISNUMBER({c})" for c in cells) + ")"


# ----------------------------------------------------------------------------- Biçimler
MONEY = "#,##0.00;-#,##0.00;0.00"
COUNT = "#,##0"
PCT = "0.00%"
HEADER_FILL = PatternFill("solid", fgColor="E7EEF2")
INPUT_FILL = PatternFill("solid", fgColor="FFF4DA")
TITLE = Font(size=16, bold=True, color="233C57")
NOTE = Font(italic=True, color="5B6B75")
BOLD = Font(bold=True, color="263746")
RED_FILL, GREEN_FILL = PatternFill("solid", fgColor="FFC7CE"), PatternFill("solid", fgColor="C6EFCE")
MONTHS = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"]


def header(ws, row, titles, col=1, height=34):
    for i, title in enumerate(titles):
        cell = ws.cell(row, col + i, title)
        cell.fill = HEADER_FILL
        cell.font = BOLD
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = height


def widths(ws, values):
    for col, width in values.items():
        ws.column_dimensions[col].width = width


def fmt(ws, cols, first, last, number_format):
    for c in cols:
        for r in range(first, last + 1):
            ws[f"{c}{r}"].number_format = number_format


def direction_colors(ws, ref):
    first = ref.split(":")[0]
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'{first}="Aleyhte"'], font=Font(color="BE303A", bold=True)))
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'{first}="Lehte"'], font=Font(color="1B754C", bold=True)))


def total_rows_style(ws, ref, level_cell):
    first_col = ref.split(":")[0]
    row = "".join(ch for ch in first_col if ch.isdigit())
    col = "".join(ch for ch in level_cell if ch.isalpha())
    ws.conditional_formatting.add(
        ref, FormulaRule(formula=[f'${col}{row}="Müdürlük toplamı"'], fill=PatternFill("solid", bgColor="EFF3F5"),
                         font=Font(bold=True))
    )
    ws.conditional_formatting.add(
        ref, FormulaRule(formula=[f'OR(${col}{row}="Direktörlük toplamı",${col}{row}="Genel toplam")'],
                         fill=PatternFill("solid", bgColor="D8E4E8"), font=Font(bold=True))
    )


# ============================================================================= Sayfalar
def build_panel(wb):
    ws = wb.active
    ws.title = "Kontrol Paneli"
    ws["A1"] = "Bütçe sapması raporu · Kontrol Paneli"
    ws["A1"].font = TITLE
    ws["A2"] = ("Kaynak dosyalar değiştiğinde: Veri › Tümünü Yenile. Aşağıdaki seçimler (sarı hücreler) değişince "
                "tüm sayfalar yenileme gerekmeden anında güncellenir.")
    ws["A2"].font = NOTE
    ws["B3"] = "Dosya"
    ws["B3"].font = BOLD
    ws["C3"] = (f'=IF({H}!$B$12="","Direktörlük raporu","Müdürlük dosyası: "&{H}!$B$12&" (yalnız bu müdürlüğün verisi)")')
    ws["B4"] = "Kaynak kapanış"
    ws["C4"] = (f'=IF({KAPYIL}="","Veri yok: önce sorguyu yükleyin (Veri › Tümünü Yenile)",'
                f'INDEX(\'_H\'!$C$19:$N$19,1,{KAPAY})&" "&{KAPYIL})')
    labels = {
        5: ("Rapor yılı", "Boş = kapanış yılı. Önceki bir yıl seçilirse bütçe karşılaştırması yapılmaz."),
        6: ("Kapsam", "Tümü = direktörlük raporu; bir müdürlük seçilirse o müdürlüğün raporu."),
        8: ("Ay seçimi", "Elle seçimde aşağıdaki satırda ayların altına 1 yazın."),
        13: ("Önemlilik tutarı (TL)", "Boş = Ayarlar.xlsx (Rapor › onemlilik_tutari) veya 1.000.000."),
        14: ("Önemlilik oranı", "Boş = Ayarlar.xlsx veya %10. Tutar VE oran birlikte aşılmalı."),
        15: ("Özet kalem sayısı", "Yönetici Özeti'nde gösterilecek en büyük aleyhte/lehte kalem sayısı (en çok 10)."),
    }
    for r, (label, note) in labels.items():
        ws.cell(r, 2, label).font = BOLD
        if r not in (8,):
            ws.cell(r, 3).fill = INPUT_FILL
        ws.cell(r, 16 if r == 8 else 4, note).font = NOTE
    ws["C6"] = "Tümü"
    ws["B7"] = "Karşılaştırma bütçesi"
    ws["B7"].font = BOLD
    # Varsayılan Ayarlar › Rapor › karsilastirma_butcesi; listeden seçilince formülün yerini değer alır.
    ilk = f'LEFT(IFERROR(INDEX({vcol("Metin")},MATCH("Ayar|karsilastirma_butcesi",{VKEY},0))&"",""),1)'
    ws["C7"] = f'=IF(OR({ilk}="i",{ilk}="İ"),"İlk bütçe (yıl başı)","Güncel bütçe")'
    ws["C7"].fill = INPUT_FILL
    ws["D7"] = "Güncel: kapanış dosyasındaki bütçe. İlk: yılın ilk kapanış dosyasındaki bütçe (revizyonlardan önce)."
    ws["D7"].font = NOTE
    butce_dv = DataValidation(type="list", formula1='"Güncel bütçe,İlk bütçe (yıl başı)"')
    ws.add_data_validation(butce_dv)
    butce_dv.add("C7")
    ws["C8"] = "Yıl başından kapanışa"
    ws["C8"].fill = INPUT_FILL
    dv = DataValidation(type="list", formula1='"Yıl başından kapanışa,Yalnız kapanış ayı,Elle seçim"')
    ws.add_data_validation(dv)
    dv.add("C8")
    scope = DataValidation(type="list", formula1=f"'_Liste'!$A$1:$A${MAXD + 1}")
    ws.add_data_validation(scope)
    scope.add("C6")
    ws["B9"] = "Ay"
    ws["B10"] = "Elle seçim (1)"
    ws["B11"] = "Uygulanan"
    for m in range(12):
        c = 3 + m
        ws.cell(9, c, MONTHS[m][:3]).font = BOLD
        ws.cell(10, c).fill = INPUT_FILL
        ws.cell(11, c, f'=IF(INDEX({FLAGS},1,{m + 1})=1,"✓","")').alignment = Alignment(horizontal="center")
    manual = DataValidation(type="list", formula1='"1"', allow_blank=True)
    ws.add_data_validation(manual)
    manual.add("C10:N10")
    ws["B16"] = "Onaylayan (adınız)"
    ws["B16"].font = BOLD
    ws["C16"].fill = INPUT_FILL
    ws["D16"] = "Açıklama Onayı'nda yaptığınız işlemler bu adla kaydedilir."
    ws["D16"].font = NOTE
    ws["C13"].number_format = COUNT
    ws["C14"].number_format = "0%"
    ws["B17"] = "Durum"
    ws["B17"].font = BOLD
    ws["B18"] = "Veri satırı"
    ws["C18"] = '=MAX(0,COUNTA(Veri!$A:$A)-1)'
    ws["B19"] = "Uyarı"
    ws["C19"] = WARNING_COUNT
    ws["B20"] = "Önemli sapma"
    ws["C20"] = "=COUNT('_Kalem'!$S$2:$S$2001)"
    ws["B21"] = "Açıklaması eksik önemli sapma"
    ws["C21"] = "=COUNTIF('Önemli Sapmalar'!$K$2:$K$501,\"Açıklama gerekli\")"
    ws["B22"] = "Doğrulanamayan kontrol"
    ws["C22"] = ("=COUNTIF('Veri Kontrolü'!$H$4:$H$723,\"?*\")-COUNTIF('Veri Kontrolü'!$H$4:$H$723,\"Doğrulandı\")")
    ws["B23"] = "Seçim uyarısı"
    ws["C23"] = (f'=IF({KAPYIL}="","",IF({YIL}>{KAPYIL},"Rapor yılı kapanıştan sonra olamaz",'
                 f'IF({SELCOUNT}=0,"En az bir ay seçin (kapanış ayından sonraki aylar seçilemez)",'
                 f'IF(AND($C$7="İlk bütçe (yıl başı)",COUNT({VR})=0),"İlk bütçe okunamadı: bütçe sütunları boş","Seçimler geçerli"))))')
    ws["B24"] = "Son yenileme"
    ws["C24"] = (f'=IFERROR(INDEX({vcol("Metin")},MATCH("Kimlik",{VKEY},0))&IF(INDEX({vcol("Grup")},MATCH("Kimlik",{VKEY},0))="Hızlı",'
                 f'" · hızlı mod (yalnız kapanış ve önceki ay; revizyon yalnız son ay)",""),"")')
    ws["B25"] = "Sayfalar"
    ws["B25"].font = BOLD
    guide = [
        ("Yönetici Özeti", "Toplamlar, yön, yıl sonu tahmini, kontrol durumu, en büyük önemli sapmalar"),
        ("Pano", "Müdürlük / bölüm / gider grubu açılır listeleri, tablolar ve grafikler"),
        ("Genel Özet", "Bölüm, müdürlük ve direktörlük toplamları; önceki yıl, bütçe, OPEX / ciro"),
        ("Giderler", "Gider grupları ve kalemleri × bölümler; açıklamalar Açıklamalar sayfasından"),
        ("Birim Maliyet", "İşlem başına maliyet, endekslenmiş önceki yıl, reel iyileşme ve ağırlıklar"),
        ("Önemli Sapmalar", "Eşiği aşan kalemler ve açıklama durumu"),
        ("Yıl Sonu Tahmini", "Gerçekleşen + kalan bütçe ve aylık ortalama gidiş"),
        ("Hacim ve Birim Maliyet", "Bütçe farkının hacim ve birim maliyet etkisine ayrıştırılması"),
        ("Veri Kontrolü", "Kontrol dosyasıyla dip toplam mutabakatı ve ciro"),
        ("Revizyonlar · Uyarılar", "Önceki kapanışa göre değişen tutarlar; okuma ve veri uyarıları"),
        ("Açıklamalar", "Açıklama girişi: müdürlük dosyasında müdürlük, ana raporda finans yazar"),
        ("Açıklama Onayı", "Müdürlüklerden dönen açıklamalar (Butce_Aciklama sorgusu), onay ve işlem geçmişi"),
        ("Dağıtım", "Müdürlük dosyalarını hazırlama listesi"),
        ("Girdi Kaydı", "Raporun okuduğu dosyalar, boyutları ve değiştirilme zamanları"),
        ("Bütçe Sürümleri", "İlk bütçe (yıl başı), güncel bütçe ve gerçekleşen"),
        ("Bütçe - Bölüm / Müdürlük / Direktörlük", "Güncel bütçe, ay ay ve yıl toplamı"),
        ("Bütçe Değişimi", "Önceki ay kapanış dosyasına göre bütçesi değişen satırlar ve kalemler"),
        ("Trend", "Aylık sapma trendi ve üst üste aleyhte giden kalemler"),
        ("Veri", "Butce_Veri sorgusunun yükleme yeri (A1). Elle bir şey yazmayın: tablonun yanındaki hücre formülleri kaydırır"),
    ]
    for i, (name, text) in enumerate(guide, 26):
        ws.cell(i, 2, name).font = Font(bold=True, color="233C57")
        ws.cell(i, 3, text)
    widths(ws, {"A": 2, "B": 30, "C": 22, "D": 14})
    for c in range(4, 16):
        ws.column_dimensions[L(c)].width = 6 if c < 15 else 6
    ws.column_dimensions["D"].width = 8
    ws.sheet_view.showGridLines = False
    for name, ref in (("Kullanici", "'Kontrol Paneli'!$C$16"), ("Rapor_Donemi", "'_H'!$B$21"),
                      ("Rapor_Aylari", "'_H'!$B$20"),
                      ("ButceAraligi", f"CHOOSE(IF('Kontrol Paneli'!$C$7=\"İlk bütçe (yıl başı)\",2,1),{VBO},{VR})")):
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    return ws


def build_helpers(wb):
    h = wb.create_sheet("_H")
    rows = {
        2: ("Kapanış yılı", f'=IFERROR(INDEX({vcol("Yıl")},MATCH("Kapanis",{VKEY},0)),"")'),
        3: ("Kapanış ayı", f'=IFERROR(INDEX({vcol("Sayı")},MATCH("Kapanis",{VKEY},0)),"")'),
        4: ("Rapor yılı", f'=IF({P}!$C$5="",B2,{P}!$C$5)'),
        5: ("Bütçe yılı", "=IF(B4=B2,1,0)"),
        6: ("Kapsam", f'=IF(B12<>"",B12,IF({P}!$C$6="","Tümü",{P}!$C$6))'),
        7: ("Seçili ay sayısı", "=SUM(C14:N14)"),
        8: ("Önemlilik tutarı", f'=IF({P}!$C$13<>"",{P}!$C$13,IFERROR(INDEX({vcol("Sayı")},MATCH("Ayar|onemlilik_tutari",{VKEY},0)),1000000))'),
        9: ("Önemlilik oranı", f'=IF({P}!$C$14<>"",{P}!$C$14,IFERROR(INDEX({vcol("Sayı")},MATCH("Ayar|onemlilik_orani",{VKEY},0)),0.1))'),
        10: ("Özet kalem sayısı", f'=MIN(10,IF({P}!$C$15<>"",{P}!$C$15,IFERROR(INDEX({vcol("Sayı")},MATCH("Ayar|ozet_kalem_sayisi",{VKEY},0)),5)))'),
        11: ("Tolerans", f'=IFERROR(INDEX({vcol("Sayı")},MATCH("Ayar|tolerans",{VKEY},0)),0.01)'),
        12: ("Müdürlük dosyası", f'=IFERROR(INDEX({vcol("Müdürlük")},MATCH("Kimlik",{VKEY},0))&"","")'),
    }
    for r, (label, formula) in rows.items():
        h.cell(r, 1, label)
        h.cell(r, 2, formula)
    h["A13"], h["A14"], h["A15"], h["A16"], h["A17"], h["A18"], h["A19"] = (
        "Ay", "Seçili", "Ocak–kapanış", "Kapanış sonrası", "Birikimli", "i. seçili ay", "Ay adı")
    for m in range(1, 13):
        c = L(2 + m)
        h[f"{c}13"] = m
        h[f"{c}14"] = (f'=IF($B$2="",0,IF(AND($B$4=$B$2,{c}$13>$B$3),0,IF({P}!$C$8="Elle seçim",'
                       f'IF({P}!{L(2 + m)}$10=1,1,0),IF({P}!$C$8="Yalnız kapanış ayı",IF({c}$13=$B$3,1,0),'
                       f'IF({c}$13<=$B$3,1,0)))))')
        h[f"{c}15"] = f'=IF($B$3="",0,IF({c}$13<=$B$3,1,0))'
        h[f"{c}16"] = f"=1-{c}15"
        h[f"{c}17"] = f"=IF({c}14=1,SUM($C$14:{c}14),0)"
        h[f"{c}18"] = f'=IFERROR(MATCH({m},$C$17:$N$17,0),"")'
        h[f"{c}19"] = MONTHS[m - 1]
    # Açıklama anahtarı: kapanış ve seçili aylar ("2026:1,2,3"). Açıklama yalnız aynı seçim için geçerlidir.
    h["A20"], h["A21"] = "Aylar imzası", "Kapanış etiketi"
    h["B20"] = ('=IF($B$2="","",$B$4&":"&SUBSTITUTE(TRIM(' + "&".join(f'IF({L(2 + m)}14=1,"{m} ","")' for m in range(1, 13))
                + ')," ",","))')
    h["B21"] = '=IF($B$2="","",$B$2&"-"&RIGHT("0"&$B$3,2))'
    h["A22"], h["A23"], h["A24"] = "Trend son ay", "Trend aylık eşik", "Trend en az seri"
    h["B22"] = '=IF(OR($B$2="",$B$5=0),"",$B$3)'  # yalnız bütçe yılında, kapanış ayına kadar
    ayar = lambda code: f'INDEX({vcol("Sayı")},MATCH("Ayar|{code}",{VKEY},0))'
    h["B23"] = f'=IF(Trend!$C$3="",IFERROR(IF(ISNUMBER({ayar("trend_aylik_esik")}),{ayar("trend_aylik_esik")},$B$8/12),$B$8/12),Trend!$C$3)'
    h["B24"] = f'=IF(Trend!$C$4="",IFERROR(IF(ISNUMBER({ayar("trend_en_az_ay")}),{ayar("trend_en_az_ay")},3),3),Trend!$C$4)'
    h.sheet_state = "hidden"

    lst = wb.create_sheet("_Liste")
    lst["A1"], lst["B1"], lst["C1"] = "Tümü", "Tümü", "Tümü"
    for i in range(1, MAXD + 1):
        lst[f"A{i + 1}"] = f'=IFERROR(INDEX({vcol("Müdürlük")},MATCH("Mudurluk|{i}",{VKEY},0)),"")'
        lst[f"B{i + 1}"] = f'=IFERROR(INDEX({vcol("Ad")},MATCH("GrupAd|{i}",{VKEY},0)),"")'
        lst[f"C{i + 1}"] = f"=IFERROR(INDEX('_Bolum'!$C$2:$C${MAXD + 1},MATCH({i},'_Bolum'!$J$2:$J${MAXD + 1},0)),\"\")"
    lst.sheet_state = "hidden"


BOLUM_COLS = {}


def build_bolum(wb):
    ws = wb.create_sheet("_Bolum")
    cols = [
        ("k", lambda r: f"=ROW()-1"),
        ("rB", lambda r: "=" + find(f'"Bolum|"&A{r}')),
        ("Bölüm", lambda r: f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r}))'),
        ("Müdürlük", lambda r: f'=IF(B{r}="","",INDEX({vcol("Müdürlük")},B{r}))'),
        ("Direktörlük", lambda r: f'=IF(B{r}="","",INDEX({vcol("Direktörlük")},B{r}))'),
        ("Endeks", lambda r: f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r})&"")'),
        ("KGrup", lambda r: f'=IF(B{r}="","",INDEX({vcol("Kod")},B{r}))'),
        ("Var", lambda r: f'=IF(B{r}="","",IF(INDEX({vcol("Kaynak")},B{r})&""="",0,1))'),
        ("Kapsamda", lambda r: f'=IF(C{r}="","",IF(OR({KAPSAM}="Tümü",D{r}={KAPSAM}),1,0))'),
        ("Sıra", lambda r: f'=IF(I{r}=1,COUNTIF($I$2:I{r},1),"")'),
        ("rTop", lambda r: f'=IF(C{r}="","",{find(chr(34) + "Toplam|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'),
        ("A", lambda r: "=" + sel(f"K{r}")),
        ("B", lambda r: f'=IF({BUTCEYILI}=1,{sel(f"K{r}", VB)},"")'),
        ("rTopP", lambda r: f'=IF(C{r}="","",{find(chr(34) + "Toplam|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&({YIL}-1)")})'),
        ("P", lambda r: "=" + sel(f"N{r}")),
        ("rAdet", lambda r: f'=IF(C{r}="","",{find(chr(34) + "Adet|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'),
        ("X", lambda r: "=" + pos(f"P{r}")),
        ("rAdetP", lambda r: f'=IF(C{r}="","",{find(chr(34) + "Adet|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&({YIL}-1)")})'),
        ("Y", lambda r: "=" + pos(f"R{r}")),
        ("Qb", lambda r: f'=IF({BUTCEYILI}=1,{pos(f"P{r}", VBO)},"")'),
        ("rEnd", lambda r: f'=IF(F{r}="","",{find(chr(34) + "Endeks|" + chr(34) + f"&F{r}&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'),
        ("rEndP", lambda r: f'=IF(F{r}="","",{find(chr(34) + "Endeks|" + chr(34) + f"&F{r}&" + chr(34) + "|" + chr(34) + f"&({YIL}-1)")})'),
        ("Endeks oranı", lambda r: f'=IF(OR(U{r}="",V{r}=""),"",IF(COUNT({L(RATIO0 + 1)}{r}:{L(RATIO0 + 12)}{r})<{SELCOUNT},"",SUM({L(RATIO0 + 1)}{r}:{L(RATIO0 + 12)}{r})/{SELCOUNT}))'),
        ("Endeks var", lambda r: f'=IF(F{r}="",0,IF(COUNTIF({VKEY},"Endeks|"&F{r}&"|*")>0,1,0))'),
        ("rTopK", lambda r: f'=IF(C{r}="","",{find(chr(34) + "Toplam|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&{KAPYIL}")})'),
        ("YTD", lambda r: "=" + sel(f"Y{r}", VG, YTDF)),
        ("YTD bütçe", lambda r: "=" + sel(f"Y{r}", VB, YTDF)),
        ("Kalan bütçe", lambda r: f'=IF(Y{r}="","",IF({KAPAY}=12,0,{sel(f"Y{r}", VB, RESTF)}))'),
        ("BM uygun", lambda r: (
            f'=IF(C{r}="",0,IF(AND(H{r}=1,X{r}=1),IF({BUTCEYILI}=1,IF({num(f"L{r}", f"Q{r}", f"O{r}", f"S{r}", f"W{r}")},'
            f'IF(AND(L{r}>=0,Q{r}>0,O{r}>0,S{r}>0),1,0),0),IF({num(f"L{r}", f"Q{r}")},IF(Q{r}>0,1,0),0)),0))')),
        ("Endekslenmiş", lambda r: f'=IF(AND(AC{r}=1,{num(f"O{r}", f"W{r}")}),O{r}*W{r},"")'),
        ("BM", lambda r: f'=IF(AC{r}=1,L{r}/Q{r},"")'),
        ("Baz BM", lambda r: f'=IF(AND(AC{r}=1,ISNUMBER(AD{r})),AD{r}/S{r},"")'),
        ("İyileşme", lambda r: f'=IF({num(f"AE{r}", f"AF{r}")},IF(AF{r}=0,"",(AF{r}-AE{r})/AF{r}),"")'),
        ("Bütçe BM", lambda r: f'=IF(AND(AC{r}=1,{BUTCEYILI}=1,{num(f"M{r}", f"T{r}")}),IF(T{r}>0,M{r}/T{r},""),"")'),
        ("Müd. maliyet", lambda r: f'=IF(AC{r}=1,SUMIFS($L$2:$L${MAXD + 1},$D$2:$D${MAXD + 1},D{r},$AC$2:$AC${MAXD + 1},1),"")'),
        ("Dir. maliyet", lambda r: f'=IF(AC{r}=1,SUMIFS($L$2:$L${MAXD + 1},$E$2:$E${MAXD + 1},E{r},$AC$2:$AC${MAXD + 1},1),"")'),
        ("Müd. ağırlık", lambda r: f'=IF(AC{r}=1,IF(AI{r}=0,"",L{r}/AI{r}),"")'),
        ("Müd. ağ.×iyil.", lambda r: f'=IF({num(f"AK{r}", f"AG{r}")},AK{r}*AG{r},"")'),
        ("Dir. ağırlık", lambda r: f'=IF(AC{r}=1,IF(AJ{r}=0,"",L{r}/AJ{r}),"")'),
        ("Dir. ağ.×iyil.", lambda r: f'=IF({num(f"AM{r}", f"AG{r}")},AM{r}*AG{r},"")'),
        ("A×iyil.", lambda r: f'=IF({num(f"L{r}", f"AG{r}")},L{r}*AG{r},"")'),
        ("Bütçe BM (hacim)", lambda r: f'=IF(AND({BUTCEYILI}=1,{num(f"M{r}", f"T{r}")}),IF(T{r}=0,"",M{r}/T{r}),"")'),
        ("Hacim etkisi", lambda r: f'=IF({num(f"L{r}", f"AP{r}", f"Q{r}")},(Q{r}-T{r})*AP{r},"")'),
        ("BM etkisi", lambda r: f'=IF({num(f"L{r}", f"AP{r}", f"Q{r}")},L{r}-AP{r}*Q{r},"")'),
    ]
    # AS..AW: eksik bayrakları (1 = sayı değil) toplamların katılığı için
    miss = [("eksik A", "L"), ("eksik P", "O"), ("eksik B", "M"), ("eksik YTD", "Z"), ("eksik YTDb", "AA")]
    miss += [("eksik Kalan", "AB"), ("eksik Hacim", "AQ"), ("eksik BMetkisi", "AR")]
    for i, (title, _) in enumerate(cols, 1):
        ws.cell(1, i, title)
    first_miss = len(cols) + 1  # AT
    for j, (title, src) in enumerate(miss):
        ws.cell(1, first_miss + j, title)
    assert first_miss + len(miss) - 1 < RATIO0 + 1
    for m in range(1, 13):
        ws.cell(1, RATIO0 + m, f"Endeks oranı {m}")
        ws.cell(1, DIP0 + m, f"Dip {m}")
        ws.cell(1, DIPMISS0 + m, f"Dip eksik {m}")
    for r in range(2, MAXD + 2):
        for i, (_, formula) in enumerate(cols, 1):
            ws.cell(r, i, formula(r))
        for j, (_, src) in enumerate(miss):
            ws.cell(r, first_miss + j, f'=IF(C{r}="",0,IF(ISNUMBER({src}{r}),0,1))')
        for m in range(1, 13):
            cur, prev = f"INDEX({VG},$U{r},{m})", f"INDEX({VG},$V{r},{m})"
            ws.cell(r, RATIO0 + m, f'=IF(OR($U{r}="",$V{r}=""),"",IF(INDEX({FLAGS},1,{m})=1,IF(AND({cur}>0,{prev}>0),{cur}/{prev},""),""))')
            ws.cell(r, DIP0 + m, f'=IF($K{r}="","",IF(ISNUMBER(INDEX({VG},$K{r},{m})),INDEX({VG},$K{r},{m}),""))')
            ws.cell(r, DIPMISS0 + m, f'=IF($C{r}="",0,IF(ISNUMBER({L(DIP0 + m)}{r}),0,1))')
    BOLUM_COLS.update({title: L(first_miss + j) for j, (title, _) in enumerate(miss)})
    # Bütçe sürümleri (CM, CN) ve eksik bayrakları (CO, CP); aylık gerçekleşen − karşılaştırma bütçesi (CQ..DB) ve
    # eksik bayrakları (DC..DN)
    extra = EXTRA0
    ws.cell(1, extra, "Güncel bütçe")
    ws.cell(1, extra + 1, "İlk bütçe")
    ws.cell(1, extra + 2, "eksik güncel")
    ws.cell(1, extra + 3, "eksik ilk")
    for m in range(1, 13):
        ws.cell(1, extra + 3 + m, f"Aylık fark {m}")
        ws.cell(1, extra + 15 + m, f"Aylık fark eksik {m}")
    for r in range(2, MAXD + 2):
        ws.cell(r, extra, f'=IF({BUTCEYILI}=1,{sel(f"K{r}", VBO)},"")')
        ws.cell(r, extra + 1, f'=IF({BUTCEYILI}=1,{sel(f"K{r}", VR)},"")')
        ws.cell(r, extra + 2, f'=IF(C{r}="",0,IF(ISNUMBER({L(extra)}{r}),0,1))')
        ws.cell(r, extra + 3, f'=IF(C{r}="",0,IF(ISNUMBER({L(extra + 1)}{r}),0,1))')
        for m in range(1, 13):
            g, b = f"INDEX({VG},$K{r},{m})", f"INDEX({VB},$K{r},{m})"
            ws.cell(r, extra + 3 + m, f'=IF(OR($K{r}="",{BUTCEYILI}=0),"",IF(AND(ISNUMBER({g}),ISNUMBER({b})),{g}-{b},""))')
            ws.cell(r, extra + 15 + m, f'=IF($C{r}="",0,IF(ISNUMBER({L(extra + 3 + m)}{r}),0,1))')
    BOLUM_COLS.update({"Güncel bütçe": L(extra), "İlk bütçe": L(extra + 1), "eksik güncel": L(extra + 2),
                       "eksik ilk": L(extra + 3)})
    # Bütçe tabloları ve bütçe değişimi (kapanış yılı, seçimden bağımsız): güncel ve önceki ay bütçesi, ilk bütçe yıl toplamı
    e2 = EXTRA2
    ws.cell(1, e2, "rB kapanış yılı")
    ws.cell(1, e2 + 1, "rP önceki ay")
    for r in range(2, MAXD + 2):
        ws.cell(r, e2, f'=IF(C{r}="","",' + find(f'"Toplam|"&C{r}&"|"&{KAPYIL}') + ")")
        ws.cell(r, e2 + 1, f'=IF(C{r}="","",' + find(f'"OncekiToplam|"&C{r}') + ")")
    for kind, row_col, src, base in (("Güncel", e2, VBO, e2 + 2), ("Önceki", e2 + 1, VBO, e2 + 26)):
        rc = L(row_col)
        for m in range(1, 13):
            ws.cell(1, base + m - 1, f"{kind} bütçe {m}")
            ws.cell(1, base + 12 + m - 1, f"eksik {kind.lower()} bütçe {m}")
            for r in range(2, MAXD + 2):
                v = f"INDEX({src},${rc}{r},{m})"
                ws.cell(r, base + m - 1, f'=IF(${rc}{r}="","",IF(ISNUMBER({v}),{v},""))')
                ws.cell(r, base + 12 + m - 1, f'=IF($C{r}="",0,IF(ISNUMBER({L(base + m - 1)}{r}),0,1))')
            BOLUM_COLS[f"{kind} bütçe {m}"] = L(base + m - 1)
            BOLUM_COLS[f"eksik {kind.lower()} bütçe {m}"] = L(base + 12 + m - 1)
    ilk = e2 + 50
    ws.cell(1, ilk, "İlk bütçe yıl")
    ws.cell(1, ilk + 1, "eksik ilk yıl")
    for r in range(2, MAXD + 2):
        rr = f"INDEX({VR},${L(e2)}{r},0)"
        ws.cell(r, ilk, f'=IF(${L(e2)}{r}="","",IF(COUNT({rr})=12,SUM({rr}),""))')
        ws.cell(r, ilk + 1, f'=IF($C{r}="",0,IF(ISNUMBER({L(ilk)}{r}),0,1))')
    BOLUM_COLS.update({"İlk bütçe yıl": L(ilk), "eksik ilk yıl": L(ilk + 1)})
    for m in range(1, 13):
        BOLUM_COLS[f"Aylık fark {m}"] = L(extra + 3 + m)
        BOLUM_COLS[f"Aylık fark eksik {m}"] = L(extra + 15 + m)
    ws.sheet_state = "hidden"


B = "'_Bolum'"


def brng(col):
    return f"{B}!${col}$2:${col}${MAXD + 1}"


def build_duzen(wb):
    ws = wb.create_sheet("_Duzen")
    titles = ["k", "rD", "Başlık", "Tür", "Müdürlük", "Direktörlük", "Bölüm", "Kapsamda", "Sıra",
              "ölçüt bölüm", "ölçüt müdürlük", "ölçüt direktörlük", "Bölüm sayısı"]
    crit = lambda r: f"{brng('C')},$J{r},{brng('D')},$K{r},{brng('E')},$L{r}"  # noqa: E731

    def strict(r, col, miss_title):
        return (f'=IF(OR($C{r}="",$M{r}=0),"",IF(SUMIFS({brng(BOLUM_COLS[miss_title])},{crit(r)})>0,"",'
                f"SUMIFS({brng(col)},{crit(r)})))")

    def strict_eligible(r, col):
        # BM uygun bölümler üzerinde toplam (uygunluk bu değerlerin sayı olmasını gerektirir); uygun bölüm yoksa boş
        return (f'=IF(OR($C{r}="",$N{r}=0),"",SUMIFS({brng(col)},{crit(r)},{brng("AC")},1))')

    values = [
        ("Uygun bölüm", lambda r: f'=IF($C{r}="",0,COUNTIFS({crit(r)},{brng("AC")},1))'),  # N
        ("A", lambda r: strict(r, "L", "eksik A")),  # O
        ("P", lambda r: strict(r, "O", "eksik P")),  # P
        ("B", lambda r: f'=IF({BUTCEYILI}=1,{strict(r, "M", "eksik B")[1:]},"")'),  # Q
        ("YTD", lambda r: strict(r, "Z", "eksik YTD")),  # R
        ("YTD bütçe", lambda r: strict(r, "AA", "eksik YTDb")),  # S
        ("Kalan", lambda r: strict(r, "AB", "eksik Kalan")),  # T
        ("Yıllık bütçe", lambda r: f'=IF({num(f"S{r}", f"T{r}")},S{r}+T{r},"")'),  # U
        ("Tahmin", lambda r: f'=IF({num(f"R{r}", f"T{r}")},R{r}+T{r},"")'),  # V
        ("Ortalama gidiş", lambda r: f'=IF(ISNUMBER(R{r}),R{r}*12/{KAPAY},"")'),  # W
        ("Hacim etkisi", lambda r: strict(r, "AQ", "eksik Hacim")),  # X
        ("BM etkisi", lambda r: strict(r, "AR", "eksik BMetkisi")),  # Y
        ("aE", lambda r: strict_eligible(r, "L")),  # Z
        ("xE", lambda r: strict_eligible(r, "Q")),  # AA
        ("bE", lambda r: f'=IF({BUTCEYILI}=1,{strict_eligible(r, "O")[1:]},"")'),  # AB
        ("yE", lambda r: f'=IF({BUTCEYILI}=1,{strict_eligible(r, "S")[1:]},"")'),  # AC
        ("adjE", lambda r: (f'=IF(OR($C{r}="",$N{r}=0,{BUTCEYILI}=0),"",IF(COUNTIFS({crit(r)},{brng("AC")},1,{brng("AD")},">-1E+307")<$N{r},"",'
                            f'SUMIFS({brng("AD")},{crit(r)},{brng("AC")},1)))')),  # AD
        ("mw", lambda r: strict_eligible(r, "AK")),  # AE
        ("mwr", lambda r: (f'=IF(OR($C{r}="",$N{r}=0),"",IF(COUNTIFS({crit(r)},{brng("AC")},1,{brng("AL")},">-1E+307")<$N{r},"",'
                           f'SUMIFS({brng("AL")},{crit(r)},{brng("AC")},1)))')),  # AF
        ("dw", lambda r: strict_eligible(r, "AM")),  # AG
        ("dwr", lambda r: (f'=IF(OR($C{r}="",$N{r}=0),"",IF(COUNTIFS({crit(r)},{brng("AC")},1,{brng("AN")},">-1E+307")<$N{r},"",'
                           f'SUMIFS({brng("AN")},{crit(r)},{brng("AC")},1)))')),  # AH
        ("a×r", lambda r: (f'=IF(OR($C{r}="",$N{r}=0),"",IF(COUNTIFS({crit(r)},{brng("AC")},1,{brng("AO")},">-1E+307")<$N{r},"",'
                           f'SUMIFS({brng("AO")},{crit(r)},{brng("AC")},1)))')),  # AI
        ("BM", lambda r: f'=IF(AND({num(f"Z{r}", f"AA{r}")}),IF(AA{r}=0,"",Z{r}/AA{r}),"")'),  # AJ
        ("BM sıra", lambda r: f'=IF(AND(H{r}=1,ISNUMBER(AJ{r})),COUNTIFS($H$2:H{r},1,$AJ$2:AJ{r},">-1E+307"),"")'),  # AK
        ("Opex", lambda r: f'=O{r}'),  # AL
        ("Güncel bütçe", lambda r: f'=IF({BUTCEYILI}=1,{strict(r, BOLUM_COLS["Güncel bütçe"], "eksik güncel")[1:]},"")'),  # AM
        ("İlk bütçe", lambda r: f'=IF({BUTCEYILI}=1,{strict(r, BOLUM_COLS["İlk bütçe"], "eksik ilk")[1:]},"")'),  # AN
    ] + [(f"Aylık fark {m}", (lambda m: lambda r: strict(r, BOLUM_COLS[f"Aylık fark {m}"], f"Aylık fark eksik {m}"))(m))
         for m in range(1, 13)]  # AO..AZ
    values += [(f"{kind} bütçe {m}", (lambda kind, m: lambda r: strict(r, BOLUM_COLS[f"{kind} bütçe {m}"],
                                                                     f"eksik {kind.lower()} bütçe {m}"))(kind, m))
               for kind in ("Güncel", "Önceki") for m in range(1, 13)]  # BA..BL güncel, BM..BX önceki
    values += [("İlk bütçe yıl", lambda r: strict(r, BOLUM_COLS["İlk bütçe yıl"], "eksik ilk yıl"))]  # BY
    values += [(f"Değişim {m}", (lambda m: lambda r: (f'=IF(AND(ISNUMBER({L(52 + m)}{r}),ISNUMBER({L(64 + m)}{r})),'
                                                       f'{L(52 + m)}{r}-{L(64 + m)}{r},"")'))(m)) for m in range(1, 13)]  # BZ..CK
    values += [
        ("Değişen ay", lambda r: f'=COUNTIF(BZ{r}:CK{r},">"&{TOLERANS})+COUNTIF(BZ{r}:CK{r},"<"&-{TOLERANS})'),  # CL
        ("Değişim sırası", lambda r: f'=IF(AND(H{r}=1,CL{r}>0),COUNTIFS($H$2:H{r},1,$CL$2:CL{r},">0"),"")'),  # CM
        ("Bölüm sırası", lambda r: f'=IF(AND(H{r}=1,D{r}="Bölüm"),COUNTIFS($H$2:H{r},1,$D$2:D{r},"Bölüm"),"")'),  # CN
        ("Müdürlük sırası", lambda r: f'=IF(AND(H{r}=1,D{r}="Müdürlük toplamı"),COUNTIFS($H$2:H{r},1,$D$2:D{r},"Müdürlük toplamı"),"")'),  # CO
        ("Direktörlük sırası", lambda r: (f'=IF(AND(H{r}=1,OR(D{r}="Direktörlük toplamı",D{r}="Genel toplam")),'
                                          f'COUNTIFS($H$2:H{r},1,$D$2:D{r},"Direktörlük toplamı")+COUNTIFS($H$2:H{r},1,$D$2:D{r},"Genel toplam"),"")')),  # CP
    ]
    for i, t in enumerate(titles + [t for t, _ in values], 1):
        ws.cell(1, i, t)
    for r in range(2, MAXL + 2):
        ws[f"A{r}"] = "=ROW()-1"
        ws[f"B{r}"] = "=" + find(f'"Duzen|"&A{r}')
        ws[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r}))'
        ws[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Grup")},B{r}))'
        ws[f"E{r}"] = f'=IF(B{r}="","",INDEX({vcol("Müdürlük")},B{r})&"")'
        ws[f"F{r}"] = f'=IF(B{r}="","",INDEX({vcol("Direktörlük")},B{r})&"")'
        ws[f"G{r}"] = f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r})&"")'
        ws[f"H{r}"] = (f'=IF(C{r}="","",IF({KAPSAM}="Tümü",1,IF(AND(OR(D{r}="Bölüm",D{r}="Müdürlük toplamı"),'
                       f'E{r}={KAPSAM}),1,0)))')
        ws[f"I{r}"] = f'=IF(H{r}=1,COUNTIF($H$2:H{r},1),"")'
        ws[f"J{r}"] = f'=IF(D{r}="Bölüm",G{r},"*")'
        ws[f"K{r}"] = f'=IF(D{r}="Müdürlük toplamı",E{r},"*")'
        ws[f"L{r}"] = f'=IF(D{r}="Direktörlük toplamı",F{r},"*")'
        ws[f"M{r}"] = f'=IF(C{r}="",0,COUNTIFS({crit(r)}))'
        for i, (_, formula) in enumerate(values, 14):
            ws.cell(r, i, formula(r))
    ws.sheet_state = "hidden"


def build_kalem(wb):
    ws = wb.create_sheet("_Kalem")
    titles = ["k", "rK", "Bölüm", "Müdürlük", "Kod", "Kalem", "Grup", "Anahtar", "Kapsamda", "rG", "A", "B", "rGP", "P",
              "Fark", "Oran", "Önemli", "|fark|", "Sıra", "|aleyhte|", "Aleyhte sıra", "|lehte|", "Lehte sıra", "Yön",
              "eksik A", "eksik B", "Açıklama", "Onay satırı", "Onay durumu", "Onay kontrolü", "Elle açıklama",
              "Üst üste aleyhte ay", "Aleyhte ay", "Seri toplamı", "Son ay farkı", "Seri uygun", "Seri puanı", "Seri sırası",
              "rB kalem", "rP kalem", "Güncel yıl", "Önceki yıl", "Değişen ay", "Değişim", "Değişim sırası"]
    for i, t in enumerate(titles, 1):
        ws.cell(1, i, t)
    last = last_row = MAXK + 1
    for r in range(2, last + 1):
        ws[f"A{r}"] = "=ROW()-1"
        ws[f"B{r}"] = "=" + find(f'"Kalem|"&A{r}')
        ws[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r}))'
        ws[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Müdürlük")},B{r}))'
        ws[f"E{r}"] = f'=IF(B{r}="","",INDEX({vcol("Kod")},B{r}))'
        ws[f"F{r}"] = f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r}))'
        ws[f"G{r}"] = f'=IF(B{r}="","",INDEX({vcol("Grup")},B{r}))'
        ws[f"H{r}"] = f'=IF(B{r}="","",C{r}&"|"&E{r})'
        ws[f"I{r}"] = f'=IF(C{r}="","",IF(OR({KAPSAM}="Tümü",D{r}={KAPSAM}),1,0))'
        ws[f"J{r}"] = f'=IF(C{r}="","",{find(chr(34) + "Gider|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&E{r}&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'
        ws[f"K{r}"] = "=" + sel(f"J{r}")
        ws[f"L{r}"] = f'=IF({BUTCEYILI}=1,{sel(f"J{r}", VB)},"")'
        ws[f"M{r}"] = f'=IF(C{r}="","",{find(chr(34) + "Gider|" + chr(34) + f"&C{r}&" + chr(34) + "|" + chr(34) + f"&E{r}&" + chr(34) + "|" + chr(34) + f"&({YIL}-1)")})'
        ws[f"N{r}"] = "=" + sel(f"M{r}")
        ws[f"O{r}"] = f'=IF({num(f"K{r}", f"L{r}")},K{r}-L{r},"")'
        ws[f"P{r}"] = f'=IF({num(f"O{r}", f"L{r}")},IF(L{r}=0,"",O{r}/L{r}),"")'
        ws[f"Q{r}"] = (f'=IF(AND(I{r}=1,ISNUMBER(O{r})),IF(AND(ABS(N(O{r}))>={ESIK},OR(P{r}="",ABS(N(P{r}))>={ORAN})),1,0),0)')
        ws[f"R{r}"] = f'=IF(Q{r}=1,ABS(O{r}),"")'
        ws[f"S{r}"] = f'=IF(Q{r}=1,RANK(R{r},$R$2:$R${last})+COUNTIF($R$2:R{r},R{r})-1,"")'
        ws[f"T{r}"] = f'=IF(AND(Q{r}=1,N(O{r})>0),ABS(O{r}),"")'
        ws[f"U{r}"] = f'=IF(ISNUMBER(T{r}),RANK(T{r},$T$2:$T${last})+COUNTIF($T$2:T{r},T{r})-1,"")'
        ws[f"V{r}"] = f'=IF(AND(Q{r}=1,N(O{r})<0),ABS(O{r}),"")'
        ws[f"W{r}"] = f'=IF(ISNUMBER(V{r}),RANK(V{r},$V$2:$V${last})+COUNTIF($V$2:V{r},V{r})-1,"")'
        ws[f"X{r}"] = f'=IF(ISNUMBER(O{r}),IF(O{r}>0,"Aleyhte",IF(O{r}<0,"Lehte","Bütçede")),"")'
        ws[f"Y{r}"] = f'=IF(C{r}="",0,IF(ISNUMBER(K{r}),0,1))'
        ws[f"Z{r}"] = f'=IF(C{r}="",0,IF(ISNUMBER(L{r}),0,1))'
        # Açıklama: önce bu dosyanın Açıklamalar sayfası; yoksa müdürlükten dönen, onaylı ve tutarı güncel açıklama
        ws[f"AE{r}"] = f"=IF(H{r}=\"\",\"\",IFERROR(INDEX('Açıklamalar'!$D$2:$D${MAXA + 1},MATCH(H{r},'Açıklamalar'!$H$2:$H${MAXA + 1},0))&\"\",\"\"))"
        ws[f"AB{r}"] = f'=IF(H{r}="","",IFERROR(MATCH(H{r}&"|"&{H}!$B$21&"|"&{H}!$B$20,{ONAY}!$A:$A,0),""))'
        ws[f"AC{r}"] = f'=IF(AB{r}="","",INDEX({ONAY}!${OC["Durum"]}:${OC["Durum"]},AB{r})&"")'
        ws[f"AD{r}"] = f'=IF(AB{r}="","",INDEX({ONAY}!$AA:$AA,AB{r})&"")'
        # Trend: kapanış ayında biten üst üste aleyhte ay serisi (aylık fark ≥ aylık eşik)
        tg, tb, mm, lm, te = f"INDEX({VG},J{r},0)", f"INDEX({VB},J{r},0)", f"{H}!$C$13:$N$13", f"{H}!$B$22", f"{H}!$B$23"
        bad = f"ISNUMBER({tg})*ISNUMBER({tb})*(({tg}-{tb})>={te})"
        # Dizi formülü (Ctrl+Shift+Enter) olarak yazılır: dosyadaki SUMPRODUCT(MAX(dizi)) gerçek Excel'de dizi sayılmıyor,
        # seri hep 0 çıkıyordu; LibreOffice doğru hesapladığı için görünmemişti (23 Aralık 2026 Windows denemesi)
        ws[f"AF{r}"] = ArrayFormula(f"AF{r}", f'=IF(OR(J{r}="",I{r}<>1,{lm}=""),"",{lm}-MAX((1-{bad})*({mm}<={lm})*{mm}))')
        ws[f"AG{r}"] = f'=IF(AF{r}="","",SUMPRODUCT({bad}*({mm}<={lm})))'
        ws[f"AH{r}"] = f'=IF(OR(AF{r}="",N(AF{r})=0),"",SUMPRODUCT(({mm}>{lm}-AF{r})*({mm}<={lm})*({tg}-{tb})))'
        ws[f"AI{r}"] = (f'=IF(AF{r}="","",IF(AND(ISNUMBER(INDEX({VG},J{r},{lm})),ISNUMBER(INDEX({VB},J{r},{lm}))),'
                        f'INDEX({VG},J{r},{lm})-INDEX({VB},J{r},{lm}),""))')
        ws[f"AJ{r}"] = f'=IF(AND(ISNUMBER(AF{r}),N(AF{r})>={H}!$B$24),1,0)'
        ws[f"AK{r}"] = f'=IF(AJ{r}=1,AF{r}*1E+14+AH{r},"")'
        ws[f"AL{r}"] = f'=IF(ISNUMBER(AK{r}),RANK(AK{r},$AK$2:$AK${last_row})+COUNTIF($AK$2:AK{r},AK{r})-1,"")'
        # Bütçe değişimi: kapanış dosyası ile önceki ay dosyası arasında (kapanış yılı, 12 ay)
        ws[f"AM{r}"] = f'=IF(H{r}="","",' + find(f'"Gider|"&H{r}&"|"&{KAPYIL}') + ")"
        ws[f"AN{r}"] = f'=IF(H{r}="","",' + find(f'"OncekiGider|"&H{r}') + ")"
        gb, pb = f"INDEX({VBO},AM{r},0)", f"INDEX({VBO},AN{r},0)"
        ws[f"AO{r}"] = f'=IF(AM{r}="","",IF(COUNT({gb})=12,SUM({gb}),""))'
        ws[f"AP{r}"] = f'=IF(AN{r}="","",IF(COUNT({pb})=12,SUM({pb}),""))'
        ws[f"AQ{r}"] = f'=IF(OR(AM{r}="",AN{r}=""),"",SUMPRODUCT(ISNUMBER({gb})*ISNUMBER({pb})*(ABS({gb}-{pb})>{TOLERANS})))'
        ws[f"AR{r}"] = f'=IF(AND(ISNUMBER(AO{r}),ISNUMBER(AP{r})),AO{r}-AP{r},"")'
        ws[f"AS{r}"] = f'=IF(AND(I{r}=1,N(AQ{r})>0),COUNTIFS($I$2:I{r},1,$AQ$2:AQ{r},">0"),"")'
        ws[f"AA{r}"] = (f'=IF(AE{r}<>"",AE{r},IF(OR(AB{r}="",LEFT(AD{r},LEN("Güncel"))<>"Güncel"),"",'
                        f'IF(AC{r}="Onaylandı",INDEX({ONAY}!$F:$F,AB{r})&"",IF(AC{r}="Bekliyor","[Onay bekliyor] "&INDEX({ONAY}!$F:$F,AB{r}),""))))')
    ws.sheet_state = "hidden"


K_ = "'_Kalem'"


def krng(col):
    return f"{K_}!${col}$2:${col}${MAXK + 1}"


def build_satir(wb):
    ws = wb.create_sheet("_Satir")
    for i, t in enumerate(["i", "rS", "Tür", "Grup", "Kod", "Ad"], 1):
        ws.cell(1, i, t)
    for r in range(2, MAXI + 2):
        ws[f"A{r}"] = "=ROW()-1"
        ws[f"B{r}"] = "=" + find(f'"Satir|"&A{r}')
        ws[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Metin")},B{r}))'
        ws[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Grup")},B{r}))'
        ws[f"E{r}"] = f'=IF(B{r}="","",IF(C{r}="kalem",INDEX({vcol("Kod")},B{r}),""))'
        ws[f"F{r}"] = f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r}))'
    # Blok başlıkları: j. kapsamdaki bölüm
    ws["H1"] = "Blok"
    ws["I1"] = "Bölüm"
    for j in range(1, BLOCKS + 1):
        ws[f"H{j + 1}"] = j
        ws[f"I{j + 1}"] = f"=IFERROR(INDEX({brng('C')},MATCH({j},{brng('J')},0)),\"\")"
    ws.sheet_state = "hidden"


def build_kgrup(wb):
    ws = wb.create_sheet("_KGrup")
    titles = ["k", "rK", "Kontrol bölümü", "Anahtar", "Dir. anahtarı", "Direktörlük", "Müdürlük", "Bölümler",
              "Üye", "Kapsamdaki üye", "Kapsamda", "Sıra", "Eşleşen satır", "rC"]
    for i, t in enumerate(titles, 1):
        ws.cell(1, i, t)
    for m in range(1, 13):
        ws.cell(1, 14 + m, f"Dip {m}")  # O..Z
        ws.cell(1, 26 + m, f"Kontrol {m}")  # AA..AL
    for r in range(2, MAXG + 2):
        ws[f"A{r}"] = "=ROW()-1"
        ws[f"B{r}"] = "=" + find(f'"KGrup|"&A{r}')
        ws[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r}))'
        ws[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Metin")},B{r}))'
        ws[f"E{r}"] = f'=IF(B{r}="","",INDEX({vcol("Grup")},B{r}))'
        ws[f"F{r}"] = f'=IF(B{r}="","",INDEX({vcol("Direktörlük")},B{r}))'
        ws[f"G{r}"] = f'=IF(B{r}="","",INDEX({vcol("Müdürlük")},B{r}))'
        ws[f"H{r}"] = f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r}))'
        ws[f"I{r}"] = f'=IF(B{r}="",0,COUNTIF({brng("G")},A{r}))'
        ws[f"J{r}"] = f'=IF(B{r}="",0,COUNTIFS({brng("G")},A{r},{brng("I")},1))'
        ws[f"K{r}"] = f'=IF(AND(I{r}>0,J{r}=I{r}),1,0)'
        ws[f"L{r}"] = f'=IF(K{r}=1,COUNTIF($K$2:K{r},1),"")'
        ws[f"M{r}"] = f'=IF(B{r}="",0,COUNTIF({VKEY},"Kontrol|"&E{r}&"|"&D{r}&"|*|"&{YIL}))'
        ws[f"N{r}"] = f'=IF(B{r}="","",{find(chr(34) + "Kontrol|" + chr(34) + f"&E{r}&" + chr(34) + "|" + chr(34) + f"&D{r}&" + chr(34) + "|1|" + chr(34) + f"&{YIL}")})'
        for m in range(1, 13):
            dip, miss = L(DIP0 + m), L(DIPMISS0 + m)
            ws.cell(r, 14 + m, f'=IF(I{r}=0,"",IF(SUMIFS({brng(miss)},{brng("G")},A{r})>0,"",SUMIFS({brng(dip)},{brng("G")},A{r})))')
            ws.cell(r, 26 + m, f'=IF(OR(M{r}<>1,N{r}=""),"",IF(ISNUMBER(INDEX({VG},N{r},{m})),INDEX({VG},N{r},{m}),""))')
    ws.sheet_state = "hidden"


def build_lists(wb):
    """Revizyon ve uyarı listeleri (kapsama göre süzülür)."""
    rev = wb.create_sheet("_Rev")
    for i, t in enumerate(["k", "rR", "Bölüm", "Müdürlük", "Kapsamda", "Sıra"], 1):
        rev.cell(1, i, t)
    for r in range(2, MAXR + 2):
        rev[f"A{r}"] = "=ROW()-1"
        rev[f"B{r}"] = "=" + find(f'"Revizyon|"&A{r}')
        rev[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r}))'
        rev[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Müdürlük")},B{r}))'
        rev[f"E{r}"] = f'=IF(C{r}="","",IF(OR({KAPSAM}="Tümü",D{r}={KAPSAM}),1,0))'
        rev[f"F{r}"] = f'=IF(E{r}=1,COUNTIF($E$2:E{r},1),"")'
    rev.sheet_state = "hidden"

    uy = wb.create_sheet("_Uy")
    for i, t in enumerate(["k", "rU", "Dönem", "Bölüm", "Kaynak", "Uyarı", "Kapsamda", "Sıra"], 1):
        uy.cell(1, i, t)
    r = 2
    for k in range(1, MAXW + 1):  # sorgunun uyarıları
        uy[f"A{r}"] = k
        uy[f"B{r}"] = "=" + find(f'"Uyari|"&A{r}')
        uy[f"C{r}"] = f'=IF(B{r}="","",INDEX({vcol("Ad")},B{r})&"")'
        uy[f"D{r}"] = f'=IF(B{r}="","",INDEX({vcol("Bölüm")},B{r})&"")'
        uy[f"E{r}"] = f'=IF(B{r}="","",INDEX({vcol("Kaynak")},B{r})&"")'
        uy[f"F{r}"] = f'=IF(B{r}="","",INDEX({vcol("Metin")},B{r})&"")'
        uy[f"G{r}"] = (f'=IF(B{r}="",0,IF(OR(D{r}="",{KAPSAM}="Tümü"),1,IF(ISNA(MATCH(D{r},{brng("C")},0)),1,'
                       f'IF(INDEX({brng("D")},MATCH(D{r},{brng("C")},0))={KAPSAM},1,0))))')
        r += 1
    period = f'{KAPYIL}&"-"&RIGHT("0"&{KAPAY},2)'
    for d in range(1, MAXD + 1):  # kapanış dosyası olmayan bölümler ve eksik endeks
        br = d + 1
        uy[f"A{r}"] = MAXW + d
        uy[f"C{r}"] = f"={period}"
        uy[f"D{r}"] = f"={B}!$C${br}"
        uy[f"F{r}"] = (f'=IF({B}!$C${br}="","",IF({B}!$H${br}=0,"Kapanış dosyası yok veya kaynak okunamadı",'
                       f'IF(AND({B}!$F${br}<>"",{B}!$W${br}=""),"Seçilen dönem için endeks hesabı tamamlanamadı","")))')
        uy[f"G{r}"] = f'=IF(F{r}="",0,IF({B}!$I${br}=1,1,0))'
        r += 1
    extras = [
        (f'=IF(AND({KAPYIL}<>"",{BUTCEYILI}=0),{YIL}&" bütçesi bu kapanış dosyasında yok. Bütçe karşılaştırması boş bırakıldı.","")'),
        (f'=IF({KAPYIL}="","",IFERROR(IF(SUMPRODUCT({FLAGS}*ISNUMBER(INDEX({VG},MATCH("Ciro|"&{YIL},{VKEY},0),0)))<{SELCOUNT},"Seçilen dönem için şirket cirosu eksik",""),"Seçilen dönem için şirket cirosu eksik"))'),
    ]
    G_ = "'_KGrup'"
    for g in range(2, MAXG + 2):  # kapsam birleşik kontrol grubunu bölüyorsa (Python müdürlük raporundaki uyarı)
        uy[f"A{r}"] = MAXW + MAXD + 1
        uy[f"C{r}"] = f"={period}"
        uy[f"F{r}"] = f'=IF(AND({G_}!$J${g}>0,{G_}!$J${g}<{G_}!$I${g}),{G_}!$C${g}&": Birleşik bölüm kontrolü direktörlük raporunda yer alır","")'
        uy[f"G{r}"] = f'=IF(F{r}="",0,1)'
        r += 1
    for formula in extras:
        uy[f"A{r}"] = MAXW + MAXD + 1
        uy[f"C{r}"] = f"={period}"
        uy[f"F{r}"] = formula
        uy[f"G{r}"] = f'=IF(F{r}="",0,1)'
        r += 1
    for rr in range(2, r):
        uy[f"H{rr}"] = f'=IF(G{rr}=1,COUNTIF($G$2:G{rr},1),"")'
    uy.sheet_state = "hidden"
    return r - 1  # son satır


# ----------------------------------------------------------------------------- Görünür rapor sayfaları
D_ = "'_Duzen'"


def drng(col):
    return f"{D_}!${col}$2:${col}${MAXL + 1}"


def dval(col, k):
    return f'IF({k}="","",INDEX({drng(col)},{k}))'


def build_genel(wb):
    ws = wb.create_sheet("Genel Özet")
    header(ws, 1, ["Bölüm / müdürlük / direktörlük", "Satır türü", "Önceki yıl gerçekleşen (TL)", "Gerçekleşen (TL)",
                   "Bütçe (TL)", "Bütçe − gerçekleşen (TL)", "Bütçe aşım oranı (%)", "OPEX / şirket cirosu", "k"])
    ciro = f'IFERROR({sel(find(chr(34) + "Ciro|" + chr(34) + "&" + YIL))},"")'
    ws["K1"] = "Seçili ayların şirket cirosu"
    ws["K2"] = "=" + ciro
    for j in range(1, MAXL + 1):
        r = j + 1
        k = f"$I{r}"
        ws[f"I{r}"] = f"=IFERROR(MATCH({j},{drng('I')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        ws[f"C{r}"] = "=" + dval("P", k)
        ws[f"D{r}"] = "=" + dval("O", k)
        ws[f"E{r}"] = "=" + dval("Q", k)
        ws[f"F{r}"] = f'=IF({num(f"D{r}", f"E{r}")},E{r}-D{r},"")'
        ws[f"G{r}"] = f'=IF({num(f"D{r}", f"E{r}")},IF(E{r}=0,"",(D{r}-E{r})/E{r}),"")'
        ws[f"H{r}"] = f'=IF(AND(ISNUMBER(D{r}),ISNUMBER($K$2)),IF($K$2=0,"",D{r}/$K$2),"")'
    fmt(ws, "CDEF", 2, MAXL + 1, MONEY)
    fmt(ws, "GH", 2, MAXL + 1, PCT)
    ws["K2"].number_format = MONEY
    total_rows_style(ws, f"A2:H{MAXL + 1}", "B2")
    ws.conditional_formatting.add(f"F2:F{MAXL + 1}", FormulaRule(formula=["AND(ISNUMBER(F2),F2>0)"], font=Font(color="1B754C")))
    ws.conditional_formatting.add(f"F2:F{MAXL + 1}", FormulaRule(formula=["AND(ISNUMBER(F2),F2<0)"], font=Font(color="BE303A")))
    ws.conditional_formatting.add(f"G2:G{MAXL + 1}", FormulaRule(formula=["AND(ISNUMBER(G2),G2>0)"], font=Font(color="BE303A")))
    ws.conditional_formatting.add(f"G2:G{MAXL + 1}", FormulaRule(formula=["AND(ISNUMBER(G2),G2<0)"], font=Font(color="1B754C")))
    ws.column_dimensions["I"].hidden = True
    widths(ws, {"A": 34, "B": 20, "C": 20, "D": 20, "E": 20, "F": 20, "G": 14, "H": 14, "K": 22})
    ws.freeze_panes = "A2"


def build_giderler(wb):
    ws = wb.create_sheet("Giderler")
    S = "'_Satir'"
    ws["A1"] = "Giderler"
    ws["A1"].font = TITLE
    ws["A2"] = "Kırmızı: bütçe aşıldı · Yeşil: bütçe altında. Açıklamalar 'Açıklamalar' sayfasından gelir."
    ws["A2"].font = NOTE
    header(ws, 5, ["Gider grubu", "İndeks", "Gider kalemi"])
    titles = ["Gerçekleşen (TL)", "Bütçe (TL)", "Bütçe − gerçekleşen (TL)", "Bütçe aşım oranı (%)", "Açıklama"]
    edge = Side(style="thin", color="233C57")
    for j in range(BLOCKS):
        start = 4 + 5 * j
        ws.merge_cells(start_row=4, start_column=start, end_row=4, end_column=start + 4)
        cell = ws.cell(4, start, f"={S}!$I${j + 2}&\"\"")
        cell.fill = HEADER_FILL
        cell.font = BOLD
        cell.alignment = Alignment(horizontal="center")
        header(ws, 5, titles, start)
        ws.column_dimensions[L(start + 4)].width = 30
    for i in range(1, MAXI + 1):
        r = i + 5
        sr = i + 1
        tip, grp, kod = f"{S}!$C${sr}", f"{S}!$D${sr}", f"{S}!$E${sr}"
        ws[f"A{r}"] = f'=IF({tip}="","",IF({tip}="kalem","",{grp}))'
        ws[f"B{r}"] = f'=IF({tip}="kalem",{kod},"")'
        ws[f"C{r}"] = f"=IF({S}!$F${sr}=\"\",\"\",{S}!$F${sr})"
        for j in range(BLOCKS):
            start = 4 + 5 * j
            dept = f"{L(start)}$4"
            g, b, d, o, n = (L(start + x) for x in range(5))

            def agg(value_col, miss_col):
                by_item = f'IFERROR(INDEX({krng(value_col)},MATCH({dept}&"|"&{kod},{krng("H")},0)),"")'
                grp_filter = f'{krng("C")},{dept},{krng("G")},{grp}'
                all_filter = f'{krng("C")},{dept}'
                group_total = (f'IF(COUNTIFS({grp_filter})=0,"",IF(SUMIFS({krng(miss_col)},{grp_filter})>0,"",'
                               f"SUMIFS({krng(value_col)},{grp_filter})))")
                all_total = (f'IF(COUNTIFS({all_filter})=0,"",IF(SUMIFS({krng(miss_col)},{all_filter})>0,"",'
                             f"SUMIFS({krng(value_col)},{all_filter})))")
                return (f'=IF(OR({dept}="",{tip}=""),"",IF({tip}="kalem",{by_item},IF({tip}="grup",{group_total},'
                        f"{all_total})))")

            ws[f"{g}{r}"] = agg("K", "Y")
            ws[f"{b}{r}"] = agg("L", "Z")
            ws[f"{d}{r}"] = f'=IF({num(f"{g}{r}", f"{b}{r}")},{b}{r}-{g}{r},"")'
            ws[f"{o}{r}"] = f'=IF({num(f"{g}{r}", f"{b}{r}")},IF({b}{r}=0,"",({g}{r}-{b}{r})/{b}{r}),"")'
            ws[f"{n}{r}"] = (f'=IF(OR({dept}="",{tip}<>"kalem"),"",IFERROR(INDEX({krng("AA")},'
                             f'MATCH({dept}&"|"&{kod},{krng("H")},0))&"",""))')
    last = MAXI + 5
    for j in range(BLOCKS):
        start = 4 + 5 * j
        g, b, d, o, n = (L(start + x) for x in range(5))
        fmt(ws, [g, b, d], 6, last, MONEY)
        fmt(ws, [o], 6, last, PCT)
        ws.conditional_formatting.add(f"{d}6:{o}{last}", FormulaRule(formula=[f"AND(ISNUMBER(${d}6),${d}6<0)"], fill=RED_FILL))
        ws.conditional_formatting.add(f"{d}6:{o}{last}", FormulaRule(formula=[f"AND(ISNUMBER(${d}6),${d}6>0)"], fill=GREEN_FILL))
        for x in range(4):
            ws.column_dimensions[L(start + x)].width = 16
        # Önemli sapma açıklama hücreleri turuncu
        ws.conditional_formatting.add(
            f"{n}6:{n}{last}",
            FormulaRule(formula=[f'IFERROR(INDEX({krng("Q")},MATCH({g}$4&"|"&$B6,{krng("H")},0))=1,FALSE)'],
                        fill=PatternFill("solid", bgColor="F8CBAD")),
        )
    ws.conditional_formatting.add(f"A6:C{last}", FormulaRule(formula=['AND($A6<>"",$B6="")'], font=Font(bold=True)))
    widths(ws, {"A": 22, "B": 8, "C": 30})
    ws.freeze_panes = "D6"
    del edge


def bnum(col, brow):
    """Bölüm satırının _Bolum'daki sayısal değeri (yoksa boş)."""
    v = f"INDEX({brng(col)},{brow})"
    return f'IFERROR(IF(ISNUMBER({v}),{v},""),"")'


def build_birim(wb):
    ws = wb.create_sheet("Birim Maliyet")
    header(ws, 1, ["Bölüm / müdürlük / direktörlük", "Müdürlük / satır türü", "Toplam gider (TL)", "İşlem adedi",
                   "Birim maliyet (TL/işlem)", "Önceki yıl toplam gider (TL)", "Önceki yıl işlem adedi",
                   "Önceki yıl birim maliyet (TL/işlem)", "Endekslenmiş önceki yıl BM (TL/işlem)",
                   "Birim maliyet iyileşmesi (%)", "Dönem endeksi", "Müdürlük gider ağırlığı",
                   "Direktörlük gider ağırlığı", "Bütçe BM (TL/işlem)", "k"])
    for j in range(1, MAXL + 1):
        r = j + 1
        k = f"$O{r}"
        ws[f"O{r}"] = f"=IFERROR(MATCH({j},{drng('AK')},0),\"\")"
        lvl = f"INDEX({drng('D')},{k})"
        brow = f"MATCH(INDEX({drng('G')},{k}),{brng('C')},0)"
        only_budget = f'OR({k}="",{BUTCEYILI}=0)'
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = f'=IF({k}="","",IF({lvl}="Bölüm",INDEX({drng("E")},{k}),{lvl}))'
        ws[f"C{r}"] = "=" + dval("Z", k)
        ws[f"D{r}"] = "=" + dval("AA", k)
        ws[f"E{r}"] = "=" + dval("AJ", k)
        ws[f"F{r}"] = f'=IF({only_budget},"",{dval("AB", k)})'
        ws[f"G{r}"] = f'=IF({only_budget},"",{dval("AC", k)})'
        ws[f"H{r}"] = f'=IF({num(f"F{r}", f"G{r}")},IF(G{r}=0,"",F{r}/G{r}),"")'
        adj = f"INDEX({drng('AD')},{k})"
        ws[f"I{r}"] = f'=IF({only_budget},"",IF({num(adj, f"G{r}")},IF(G{r}=0,"",{adj}/G{r}),""))'
        ar = f"INDEX({drng('AI')},{k})"
        ws[f"J{r}"] = (f'=IF({only_budget},"",IF({lvl}="Bölüm",{bnum("AG", brow)},IF({lvl}="Müdürlük toplamı",'
                       f'{dval("AF", k)},IF({lvl}="Direktörlük toplamı",{dval("AH", k)},'
                       f'IF({num(ar, f"C{r}")},IF(C{r}=0,"",{ar}/C{r}),"")))))')
        ws[f"K{r}"] = f'=IF({only_budget},"",IF({lvl}="Bölüm",{bnum("W", brow)},""))'
        ws[f"L{r}"] = (f'=IF({only_budget},"",IF({lvl}="Bölüm",{bnum("AK", brow)},'
                       f'IF({lvl}="Müdürlük toplamı",{dval("AE", k)},"")))')
        # Müdürlük dosyasında diğer bölümlerin verisi olmadığından direktörlük ağırlığı hesaplanmaz
        ws[f"M{r}"] = (f'=IF(OR({only_budget},{H}!$B$12<>""),"",IF({lvl}="Bölüm",{bnum("AM", brow)},'
                       f'IF(OR({lvl}="Müdürlük toplamı",{lvl}="Direktörlük toplamı"),{dval("AG", k)},"")))')
        ws[f"N{r}"] = f'=IF({only_budget},"",IF({lvl}="Bölüm",{bnum("AH", brow)},""))'
    ws["Q1"] = f'=IF({H}!$B$12<>"","Direktörlük gider ağırlığı yalnız direktörlük raporunda hesaplanır.","")'
    ws["Q1"].font = NOTE
    last = MAXL + 1
    fmt(ws, "CEFHIN", 2, last, MONEY)
    fmt(ws, "DG", 2, last, COUNT)
    fmt(ws, "JLM", 2, last, PCT)
    fmt(ws, "K", 2, last, "0.000")
    total_rows_style(ws, f"A2:N{last}", "B2")
    ws.column_dimensions["O"].hidden = True
    widths(ws, {"A": 30, "B": 22, **{L(c): 17 for c in range(3, 15)}})
    ws.freeze_panes = "A2"


def build_onemli(wb):
    ws = wb.create_sheet("Önemli Sapmalar")
    header(ws, 1, ["Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Gider grubu", "Gerçekleşen (TL)", "Bütçe (TL)",
                   "Gerçekleşen − bütçe (TL)", "Sapma (%)", "Yön", "Açıklama durumu", "k"])
    for j in range(1, MAXM + 1):
        r = j + 1
        k = f"$L{r}"
        ws[f"L{r}"] = f"=IFERROR(MATCH({j},{krng('S')},0),\"\")"
        for col, src in zip("ABCDEFGHIJ", ["D", "C", "E", "F", "G", "K", "L", "O", "P", "X"]):
            ws[f"{col}{r}"] = f'=IF({k}="","",INDEX({krng(src)},{k}))'
        ws[f"K{r}"] = (f'=IF({k}="","",IF(INDEX({krng("AA")},{k})="","Açıklama gerekli",'
                       f'IF(LEFT(INDEX({krng("AA")},{k}),LEN("[Onay bekliyor]"))="[Onay bekliyor]","Onay bekliyor","Açıklandı")))')
    ws["N1"] = "Önemlilik eşiği"
    ws["N1"].font = BOLD
    ws["N2"] = f'="≥ "&FIXED({ESIK},0)&" TL ve ≥ %"&{ORAN}*100&" (tutar ve oran birlikte)"'
    ws["N3"] = f'=IF({BUTCEYILI}=0,"Seçili yıl bütçe yılı değil; önemlilik kontrolü uygulanmadı.",IF(COUNT($L$2:$L${MAXM + 1})=0,"Önemlilik eşiğini aşan sapma yok.",""))'
    last = MAXM + 1
    fmt(ws, "FGH", 2, last, MONEY)
    fmt(ws, "I", 2, last, PCT)
    direction_colors(ws, f"J2:J{last}")
    ws.conditional_formatting.add(f"K2:K{last}", FormulaRule(formula=['K2="Açıklama gerekli"'], fill=PatternFill("solid", bgColor="F8CBAD")))
    ws.conditional_formatting.add(f"K2:K{last}", FormulaRule(formula=['K2="Onay bekliyor"'], fill=PatternFill("solid", bgColor="FFEB9C")))
    for j in range(1, MAXM + 1):  # açıklama bekleyenlerin sırası (Açıklamalar sayfasındaki liste için)
        r = j + 1
        ws[f"M{r}"] = f'=IF(OR(K{r}="",K{r}="Açıklandı"),"",COUNTIF($K$2:K{r},"Açıklama gerekli")+COUNTIF($K$2:K{r},"Onay bekliyor"))'
    ws.column_dimensions["L"].hidden = True
    ws.column_dimensions["M"].hidden = True
    widths(ws, {"A": 20, "B": 18, "C": 9, "D": 28, "E": 20, "F": 18, "G": 18, "H": 20, "I": 11, "J": 11, "K": 18, "N": 50})
    ws.freeze_panes = "A2"


def build_tahmin(wb):
    ws = wb.create_sheet("Yıl Sonu Tahmini")
    header(ws, 1, ["Bölüm / müdürlük / direktörlük", "Satır türü", "Gerçekleşen Ocak–kapanış (TL)",
                   "Bütçe Ocak–kapanış (TL)", "Gerçekleşen − bütçe Ocak–kapanış (TL)", "Yıllık bütçe (TL)",
                   "Yıl sonu tahmini: gerçekleşen + kalan bütçe (TL)", "Tahmin − yıllık bütçe (TL)", "Yön",
                   "Yıl sonu tahmini: aylık ortalama gidiş (TL)", "Ortalama gidiş − yıllık bütçe (TL)", "k"])
    for j in range(1, MAXL + 1):
        r = j + 1
        k = f"$L{r}"
        ws[f"L{r}"] = f"=IFERROR(MATCH({j},{drng('I')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        ws[f"C{r}"] = "=" + dval("R", k)
        ws[f"D{r}"] = "=" + dval("S", k)
        ws[f"E{r}"] = f'=IF({num(f"C{r}", f"D{r}")},C{r}-D{r},"")'
        ws[f"F{r}"] = "=" + dval("U", k)
        ws[f"G{r}"] = "=" + dval("V", k)
        ws[f"H{r}"] = f'=IF({num(f"G{r}", f"F{r}")},G{r}-F{r},"")'
        ws[f"I{r}"] = f'=IF(ISNUMBER(H{r}),IF(H{r}>0,"Aleyhte",IF(H{r}<0,"Lehte","Bütçede")),"")'
        ws[f"J{r}"] = "=" + dval("W", k)
        ws[f"K{r}"] = f'=IF({num(f"J{r}", f"F{r}")},J{r}-F{r},"")'
    last = MAXL + 1
    fmt(ws, "CDEFGHJK", 2, last, MONEY)
    direction_colors(ws, f"I2:I{last}")
    total_rows_style(ws, f"A2:K{last}", "B2")
    ws["N1"] = f'="Kapanış yılı "&{KAPYIL}&" için; Ocak–"&INDEX(\'_H\'!$C$19:$N$19,1,MAX(1,N({KAPAY})))&". Seçili ay listesinden bağımsızdır."'
    ws["N1"].font = NOTE
    ws.column_dimensions["L"].hidden = True
    widths(ws, {"A": 30, "B": 20, **{L(c): 19 for c in range(3, 12)}})
    ws.freeze_panes = "A2"


def build_hacim(wb):
    ws = wb.create_sheet("Hacim ve Birim Maliyet")
    header(ws, 1, ["Bölüm / müdürlük / direktörlük", "Satır türü", "Gerçekleşen gider (TL)", "Bütçe gider (TL)",
                   "Gerçekleşen − bütçe (TL)", "Gerçekleşen işlem adedi", "Bütçe işlem adedi",
                   "Gerçekleşen birim maliyet (TL/işlem)", "Bütçe birim maliyet (TL/işlem)", "Hacim etkisi (TL)",
                   "Birim maliyet etkisi (TL)", "k"])
    for j in range(1, MAXL + 1):
        r = j + 1
        k = f"$L{r}"
        lvl = f"INDEX({drng('D')},{k})"
        brow = f"MATCH(INDEX({drng('G')},{k}),{brng('C')},0)"
        off = f'OR({k}="",{BUTCEYILI}=0)'
        ws[f"L{r}"] = f"=IFERROR(MATCH({j},{drng('I')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        ws[f"C{r}"] = f'=IF({off},"",{dval("O", k)})'
        ws[f"D{r}"] = f'=IF({off},"",{dval("Q", k)})'
        ws[f"E{r}"] = f'=IF({num(f"C{r}", f"D{r}")},C{r}-D{r},"")'
        ws[f"F{r}"] = f'=IF({off},"",IF({lvl}="Bölüm",{bnum("Q", brow)},""))'
        ws[f"G{r}"] = f'=IF({off},"",IF({lvl}="Bölüm",{bnum("T", brow)},""))'
        ws[f"H{r}"] = f'=IF({num(f"C{r}", f"F{r}")},IF(F{r}=0,"",C{r}/F{r}),"")'
        ws[f"I{r}"] = f'=IF({num(f"D{r}", f"G{r}")},IF(G{r}=0,"",D{r}/G{r}),"")'
        ws[f"J{r}"] = f'=IF({off},"",IF({lvl}="Bölüm",{bnum("AQ", brow)},{dval("X", k)}))'
        ws[f"K{r}"] = f'=IF({off},"",IF({lvl}="Bölüm",{bnum("AR", brow)},{dval("Y", k)}))'
    last = MAXL + 1
    fmt(ws, "CDEHIJK", 2, last, MONEY)
    fmt(ws, "FG", 2, last, COUNT)
    total_rows_style(ws, f"A2:K{last}", "B2")
    ws["N1"] = ("Hacim etkisi = (gerçekleşen adet − bütçe adet) × bütçe birim maliyeti. Birim maliyet etkisi = "
                "gerçekleşen gider − bütçe birim maliyeti × gerçekleşen adet. Toplamları gerçekleşen − bütçe farkını verir.")
    ws["N1"].font = NOTE
    ws.column_dimensions["L"].hidden = True
    widths(ws, {"A": 30, "B": 20, **{L(c): 18 for c in range(3, 12)}})
    ws.freeze_panes = "A2"


KA_ILK = 12  # Kalem Ayrıntısı: bölüm tablosunun ilk satırı
KA_AY = KA_ILK + 60 + 4  # aylık kaynak değerleri tablosunun başlık satırı


def build_kalem_ayrinti(wb):
    """Kalem ayrıntısı (Python kalem.py ile aynı kural): seçili gider kaleminin bütçe, gerçekleşen, hacim ve birim
    maliyet etkisi, bölüm kırılımı ve seçili bölümde aylık kaynak değerleri. Kapsam, yıl ve aylar Kontrol Paneli'nden."""
    ws = wb.create_sheet("Kalem Ayrıntısı")
    ws["A1"] = "Kalem ayrıntısı"
    ws["A1"].font = TITLE
    ws["A2"] = ("Bir gider kalemi ve isterseniz bir bölüm seçin. Kapsam, rapor yılı ve aylar Kontrol Paneli'nden gelir. "
                "Hacim etkisi = (gerçekleşen adet − bütçe adet) × kalem bütçe birim maliyeti; birim maliyet etkisi = "
                "gerçekleşen − kalem bütçe birim maliyeti × gerçekleşen adet. İkisinin toplamı sapmadır.")
    ws["A2"].font = NOTE
    ws["A3"], ws["A4"], ws["A5"] = "Gider kodu", "Bölüm", "Gider kalemi"
    for c in ("A3", "A4", "A5"):
        ws[c].font = BOLD
    ws["B3"] = 1
    ws["B4"] = "Tümü"
    for c in ("B3", "B4"):
        ws[c].fill = INPUT_FILL
    kod = DataValidation(type="whole", operator="between", formula1="1", formula2="999")
    ws.add_data_validation(kod)
    kod.add("B3")
    bol = DataValidation(type="list", formula1=f"=$P${KA_ILK}:$P${KA_ILK + MAXD}", allow_blank=False)
    ws.add_data_validation(bol)
    bol.add("B4")
    ws["C4"] = '"Tümü" ya da kapsamdaki bir bölüm'
    ws["C4"].font = NOTE
    ws["B5"] = f"=IFERROR(INDEX('_Satir'!$F$2:$F${MAXI + 1},MATCH($B$3,'_Satir'!$E$2:$E${MAXI + 1},0)),\"Kalem bulunamadı\")"
    # Hesap izi: bütçe sütunları hangi bütçeyle hesaplanıyor (Kontrol Paneli C7, Python kalem.detail › basis)
    ws["A6"] = "Karşılaştırma bütçesi"
    ws["A6"].font = BOLD
    ws["B6"] = "='Kontrol Paneli'!C7"
    ws["C6"] = ("Güncel: kapanış dosyasındaki bütçe. İlk: bölümün yıl içindeki ilk kapanış dosyasındaki bütçe. "
                "Gerçekleşenin kaynağı bölüm tablosundaki dosyadır (kapanış dosyası).")
    ws["C6"].font = NOTE
    # Özet (satır 7–8)
    titles = ["Bütçe (TL)", "Gerçekleşen (TL)", "Sapma: gerçekleşen − bütçe (TL)", "Sapma %", "Yön", "Hacim etkisi (TL)",
              "Birim maliyet etkisi (TL)", "Köprü farkı (TL)"]
    header(ws, 7, titles)
    lo, hi = KA_ILK, KA_ILK + MAXD - 1
    inc = f"$N${lo}:$N${hi}"

    def tot(col):
        rng = f"${col}${lo}:${col}${hi}"
        return f'IF(SUM({inc})=0,"",IF(SUMPRODUCT(({inc}=1)*ISNUMBER({rng}))<SUM({inc}),"",SUMIFS({rng},{inc},1)))'

    ws["A8"] = "=" + tot("E")
    ws["B8"] = "=" + tot("D")
    ws["C8"] = f'=IF({num("A8", "B8")},B8-A8,"")'
    ws["D8"] = f'=IF({num("A8", "C8")},IF(A8=0,"",C8/A8),"")'
    ws["E8"] = f'=IF(ISNUMBER(C8),IF(C8>0,"Aleyhte",IF(C8<0,"Lehte","Bütçede")),"")'
    ws["F8"] = "=" + tot("J")
    ws["G8"] = "=" + tot("K")
    ws["H8"] = f'=IF({num("C8", "F8", "G8")},ROUND(C8-F8-G8,2),"")'
    fmt(ws, "ABCFGH", 8, 8, MONEY)
    ws["D8"].number_format = PCT
    direction_colors(ws, "E8:E8")
    ws["A9"] = f'=IF({BUTCEYILI}=1,"","Seçili yıl bütçe yılı değil: bütçe, sapma ve etkiler boş.")'
    ws["A9"].font = NOTE
    # Bölüm tablosu
    header(ws, KA_ILK - 1, ["Bölüm", "Müdürlük", "Kaynak dosya", "Gerçekleşen (TL)", "Bütçe (TL)", "Sapma (TL)",
                            "Gerçekleşen adet", "Bütçe adet", "Kalem bütçe BM (TL/işlem)", "Hacim etkisi (TL)",
                            "Birim maliyet etkisi (TL)", "rGider", "rBolum", "dahil"])
    # Gizli yardımcı: P = j. kapsamdaki bölüm, Q = seçime dahil, R = sıra
    ws[f"P{lo - 1}"], ws[f"Q{lo - 1}"], ws[f"R{lo - 1}"] = "Bölüm listesi", "Dahil", "Sıra"
    for j in range(MAXD):
        r = lo + j
        ws[f"P{r}"] = f"=IF({j}=0,\"Tümü\",IFERROR(INDEX({brng('C')},MATCH({j},{brng('J')},0)),\"\"))"
        ws[f"Q{r}"] = f'=IF(OR({j}=0,P{r}=""),0,IF(OR($B$4="Tümü",P{r}=$B$4),1,0))'
        ws[f"R{r}"] = f'=IF(Q{r}=1,COUNTIF($Q${lo}:Q{r},1),"")'
        k = f"MATCH({j + 1},$R${lo}:$R${hi},0)"
        ws[f"A{r}"] = f'=IFERROR(INDEX($P${lo}:$P${hi},{k}),"")'
        ws[f"M{r}"] = f'=IF(A{r}="","",MATCH(A{r},{brng("C")},0))'
        ws[f"N{r}"] = f'=IF(A{r}="",0,1)'
        ws[f"B{r}"] = f'=IF(A{r}="","",INDEX({brng("D")},M{r}))'
        ws[f"L{r}"] = f'=IF(A{r}="","",{find(chr(34) + "Gider|" + chr(34) + f"&A{r}&" + chr(34) + "|" + chr(34) + "&$B$3&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'
        ws[f"C{r}"] = f'=IF(L{r}="","",INDEX({vcol("Kaynak")},L{r})&"")'
        ws[f"D{r}"] = f'=IF(A{r}="","",{sel(f"L{r}")})'
        ws[f"E{r}"] = f'=IF(OR(A{r}="",{BUTCEYILI}=0),"",{sel(f"L{r}", VB)})'
        ws[f"F{r}"] = f'=IF({num(f"D{r}", f"E{r}")},D{r}-E{r},"")'
        ws[f"G{r}"] = f'=IF(A{r}="","",{bnum("Q", f"M{r}")})'
        ws[f"H{r}"] = f'=IF(OR(A{r}="",{BUTCEYILI}=0),"",{bnum("T", f"M{r}")})'
        ws[f"I{r}"] = f'=IF({num(f"E{r}", f"H{r}")},IF(H{r}=0,"",E{r}/H{r}),"")'
        ws[f"J{r}"] = f'=IF({num(f"D{r}", f"G{r}", f"I{r}")},(G{r}-H{r})*I{r},"")'
        ws[f"K{r}"] = f'=IF({num(f"D{r}", f"G{r}", f"I{r}")},D{r}-I{r}*G{r},"")'
    fmt(ws, "DEFIJK", lo, hi, MONEY)
    fmt(ws, "GH", lo, hi, COUNT)
    # Aylık kaynak değerleri (tek bölüm seçiliyken)
    a = KA_AY
    ws[f"A{a - 1}"] = "Rakamı oluşturan kaynak değerler (seçili bölüm, seçili aylar)"
    ws[f"A{a - 1}"].font = BOLD
    header(ws, a, ["Ay", "Gerçekleşen (TL)", "Bütçe (TL)", "Gerçekleşen adet", "Bütçe adet", "Kaynak dosya"])
    rg = f"$L${lo}"
    ra = f'IF($B$4="Tümü","",{find(chr(34) + "Adet|" + chr(34) + "&$B$4&" + chr(34) + "|" + chr(34) + f"&{YIL}")})'
    ws[f"H{a}"] = "=" + ra
    ws.column_dimensions["H"].hidden = False
    for m in range(1, 13):
        r = a + m
        on = f'AND($B$4<>"Tümü",INDEX({FLAGS},1,{m})=1,ISNUMBER({rg}))'
        ws[f"A{r}"] = f'=IF({on},INDEX(\'_H\'!$C$19:$N$19,1,{m}),"")'
        ws[f"B{r}"] = f'=IF({on},INDEX({VG},{rg},{m}),"")'
        ws[f"C{r}"] = f'=IF(AND({on},{BUTCEYILI}=1),INDEX({VB},{rg},{m}),"")'
        ws[f"D{r}"] = f'=IF(AND({on},ISNUMBER($H${a})),INDEX({VG},$H${a},{m}),"")'
        ws[f"E{r}"] = f'=IF(AND({on},ISNUMBER($H${a}),{BUTCEYILI}=1),INDEX({VBO},$H${a},{m}),"")'
        ws[f"F{r}"] = f'=IF({on},$C${lo},"")'
    fmt(ws, "BC", a + 1, a + 12, MONEY)
    fmt(ws, "DE", a + 1, a + 12, COUNT)
    ws[f"A{a + 14}"] = ("Kaynak dosyadaki hücre adresi Python sürümünde gösterilir; Power Query çıktısı dosya adını ve aylık "
                        "değerleri taşır. Açıklama: Açıklamalar sayfası, aynı bölüm ve gider kodu.")
    ws[f"A{a + 14}"].font = NOTE
    ws[f"H{a}"].font = Font(color="FFFFFF")
    for c in "LMNPQR":
        ws.column_dimensions[c].hidden = True
    widths(ws, {"A": 22, "B": 18, "C": 24, **{L(c): 16 for c in range(4, 12)}})
    ws.freeze_panes = "A6"


def build_kontrol(wb):
    ws = wb.create_sheet("Veri Kontrolü")
    G_ = "'_KGrup'"

    def g(col):
        return f"{G_}!${col}$2:${col}${MAXG + 1}"

    ws["A1"] = "Veri kontrolü: kaynak dip toplamı ↔ kontrol dosyası"
    ws["A1"].font = TITLE
    header(ws, 3, ["Kontrol bölümü", "Müdürlük", "Direktörlük", "Ay", "Alınan dip toplam TL", "Kontrol TL", "Fark TL",
                   "Durum", "Kaynak bölümler", "grup", "ay"])
    n = MAXG * 12
    for j in range(1, n + 1):
        r = j + 3
        ws[f"J{r}"] = f'=IF({SELCOUNT}=0,"",IFERROR(MATCH(INT(({j}-1)/{SELCOUNT})+1,{g("L")},0),""))'
        ws[f"K{r}"] = f'=IF(J{r}="","",INDEX({SELLIST},1,MOD({j}-1,{SELCOUNT})+1))'
        kk, mm = f"$J{r}", f"$K{r}"
        ws[f"A{r}"] = f'=IF({kk}="","",INDEX({g("C")},{kk}))'
        ws[f"B{r}"] = f'=IF({kk}="","",INDEX({g("G")},{kk}))'
        ws[f"C{r}"] = f'=IF({kk}="","",INDEX({g("F")},{kk}))'
        ws[f"D{r}"] = f'=IF({kk}="","",{YIL}&"-"&RIGHT("0"&{mm},2))'
        ws[f"E{r}"] = f"=IF({kk}=\"\",\"\",INDEX({G_}!$O$2:$Z${MAXG + 1},{kk},{mm}))"
        ws[f"F{r}"] = f"=IF({kk}=\"\",\"\",INDEX({G_}!$AA$2:$AL${MAXG + 1},{kk},{mm}))"
        ws[f"G{r}"] = f'=IF({num(f"E{r}", f"F{r}")},E{r}-F{r},"")'
        matches = f"INDEX({g('M')},{kk})"
        ws[f"H{r}"] = (f'=IF({kk}="","",IF({matches}=0,"Bölüm eşleşmedi",IF({matches}>1,"Birden fazla bölüm satırı eşleşti",'
                       f'IF(NOT(ISNUMBER(E{r})),"Kaynak dip toplamı eksik",IF(NOT(ISNUMBER(F{r})),"Kontrol tutarı veya ay bulunamadı",'
                       f'IF(ABS(G{r})>{TOLERANS},"Veri doğrulanamadı: tutar farklı","Doğrulandı"))))))')
        ws[f"I{r}"] = f'=IF({kk}="","",INDEX({g("H")},{kk}))'
    last = n + 3
    fmt(ws, "EFG", 4, last, MONEY)
    ws.conditional_formatting.add(f"H4:H{last}", FormulaRule(formula=['AND(H4<>"",H4<>"Doğrulandı")'], fill=PatternFill("solid", bgColor="FFC7CE")))
    ws.conditional_formatting.add(f"H4:H{last}", FormulaRule(formula=['H4="Doğrulandı"'], fill=PatternFill("solid", bgColor="C6EFCE")))
    ws["M1"] = "Ciro kontrolü"
    ws["M1"].font = Font(bold=True, color="233C57")
    header(ws, 3, ["Dönem", "Gerçekleşen ciro", "Bütçe ciro"], 13)
    crow = find(chr(34) + "Ciro|" + chr(34) + "&" + YIL)
    for i in range(1, 13):
        r = i + 3
        mi = f"INDEX({SELLIST},1,{i})"
        ws[f"M{r}"] = f'=IF({mi}="","",{YIL}&"-"&RIGHT("0"&{mi},2))'
        ws[f"N{r}"] = f'=IF(OR({mi}="",{crow}=""),"",IF(ISNUMBER(INDEX({VG},{crow},{mi})),INDEX({VG},{crow},{mi}),""))'
        ws[f"O{r}"] = f'=IF(OR({mi}="",{crow}=""),"",IF(ISNUMBER(INDEX({VBO},{crow},{mi})),INDEX({VBO},{crow},{mi}),""))'
    fmt(ws, "NO", 4, 15, MONEY)
    ws.column_dimensions["J"].hidden = True
    ws.column_dimensions["K"].hidden = True
    widths(ws, {"A": 26, "B": 22, "C": 24, "D": 10, "E": 18, "F": 18, "G": 14, "H": 30, "I": 30, "M": 12, "N": 18, "O": 18})
    ws.freeze_panes = "A4"


def build_revizyon(wb):
    ws = wb.create_sheet("Revizyonlar")
    R_ = "'_Rev'"
    header(ws, 1, ["Kapanış", "Etkilenen ay", "Müdürlük", "Bölüm", "İndeks", "Alt gider kalemi", "Tür", "Eski TL",
                   "Yeni TL", "Fark TL", "Önceki dosya → yeni dosya", "k"])
    for j in range(1, MAXR + 1):
        r = j + 1
        k = f"$L{r}"
        ws[f"L{r}"] = f"=IFERROR(INDEX({R_}!$B$2:$B${MAXR + 1},MATCH({j},{R_}!$F$2:$F${MAXR + 1},0)),\"\")"
        ws[f"A{r}"] = f'=IF({k}="","",INDEX({vcol("Metin")},{k}))'
        ws[f"B{r}"] = f'=IF({k}="","",INDEX({vcol("Yıl")},{k})&"-"&RIGHT("0"&INDEX({vcol("Sayı")},{k}),2))'
        ws[f"C{r}"] = f'=IF({k}="","",INDEX({vcol("Müdürlük")},{k}))'
        ws[f"D{r}"] = f'=IF({k}="","",INDEX({vcol("Bölüm")},{k}))'
        ws[f"E{r}"] = f'=IF({k}="","",INDEX({vcol("Kod")},{k}))'
        ws[f"F{r}"] = f'=IF({k}="","",INDEX({vcol("Ad")},{k}))'
        ws[f"G{r}"] = f'=IF({k}="","",INDEX({vcol("Grup")},{k}))'
        ws[f"H{r}"] = f'=IF({k}="","",IF(ISNUMBER(INDEX({vcol("G1")},{k})),INDEX({vcol("G1")},{k}),""))'
        ws[f"I{r}"] = f'=IF({k}="","",IF(ISNUMBER(INDEX({vcol("G2")},{k})),INDEX({vcol("G2")},{k}),""))'
        ws[f"J{r}"] = f'=IF({num(f"H{r}", f"I{r}")},I{r}-H{r},"")'
        ws[f"K{r}"] = f'=IF({k}="","",INDEX({vcol("Kaynak")},{k}))'
    fmt(ws, "HIJ", 2, MAXR + 1, MONEY)
    ws.column_dimensions["L"].hidden = True
    widths(ws, {"A": 10, "B": 12, "C": 18, "D": 16, "E": 8, "F": 26, "G": 12, "H": 16, "I": 16, "J": 14, "K": 50})
    ws.freeze_panes = "A2"


def build_uyarilar(wb, last_uy):
    ws = wb.create_sheet("Uyarılar")
    U_ = "'_Uy'"
    header(ws, 1, ["Sıra", "Dönem", "Bölüm", "Kaynak", "Uyarı", "k"])
    for j in range(1, MAXW + MAXD + MAXG + 3):
        r = j + 1
        k = f"$F{r}"
        ws[f"F{r}"] = f"=IFERROR(MATCH({j},{U_}!$H$2:$H${last_uy},0),\"\")"
        ws[f"A{r}"] = f'=IF({k}="","",{j})'
        for col, src in zip("BCDE", "CDEF"):
            # &"": şablonun kendi uyarılarında (eksik endeks…) Kaynak boş; INDEX boş hücreyi 0 gösterirdi.
            ws[f"{col}{r}"] = f'=IF({k}="","",INDEX({U_}!${src}$2:${src}${last_uy},{k})&"")'
    ws.column_dimensions["F"].hidden = True
    widths(ws, {"A": 6, "B": 10, "C": 18, "D": 28, "E": 90})
    ws.freeze_panes = "A2"


def build_aciklama(wb):
    ws = wb.create_sheet("Açıklamalar")
    header(ws, 1, ["Bölüm", "Gider kodu", "Gider kalemi", "Açıklama", "Yazan", "Tarih", "Durum", "anahtar",
                   "Gerçekleşen (seçili aylar)", "Bütçe (seçili aylar)", "Aylar", "Kapanış", "Dosya müdürlüğü"])
    for r in range(2, MAXA + 2):
        # Açıklamanın yazıldığı andaki tutar ve seçim: ana rapor bunlarla "tutar değişti" kontrolü yapar.
        ws[f"I{r}"] = f'=IF(H{r}="","",IFERROR(INDEX({krng("K")},MATCH(H{r},{krng("H")},0)),""))'
        ws[f"J{r}"] = f'=IF(H{r}="","",IFERROR(INDEX({krng("L")},MATCH(H{r},{krng("H")},0)),""))'
        ws[f"K{r}"] = f'=IF(H{r}="","",{H}!$B$20)'
        ws[f"L{r}"] = f'=IF(H{r}="","",{H}!$B$21)'
        ws[f"M{r}"] = f'=IF(H{r}="","",{H}!$B$12)'
        ws[f"C{r}"] = f'=IF(OR(A{r}="",B{r}=""),"",IFERROR(INDEX({krng("F")},MATCH(A{r}&"|"&B{r},{krng("H")},0)),"Bu bölümde bu kod yok"))'
        ws[f"H{r}"] = f'=IF(OR(A{r}="",B{r}=""),"",A{r}&"|"&B{r})'
        ws[f"G{r}"] = (f'=IF(H{r}="","",IF(IFERROR(INDEX({krng("Q")},MATCH(H{r},{krng("H")},0)),0)=1,'
                       f'"Önemli sapma","Bilgi"))')
        for c in "ABDEF":
            ws[f"{c}{r}"].fill = INPUT_FILL
        ws[f"D{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    dv = DataValidation(type="list", formula1=f"{brng('C')}", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"A2:A{MAXA + 1}")
    ws["O1"] = ("Bölüm ve gider kodunu yazın, açıklamayı D sütununa girin. Bu dosyanın Giderler ve Önemli Sapmalar "
                "sayfaları buradan okur. Müdürlük dosyasında yazılan açıklamalar, dosya geri gönderildiğinde ana "
                "rapordaki Butce_Aciklama sorgusuyla toplanır. Gizli I–M sütunları otomatik doldurulur.")
    ws["O1"].font = NOTE
    ws["O1"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("O1:S2")
    ws["O3"] = "Açıklama bekleyen önemli sapmalar"
    ws["O3"].font = BOLD
    header(ws, 4, ["Bölüm", "Gider kodu", "Gider kalemi", "Gerçekleşen − bütçe (TL)", "Durum"], 15)
    for j in range(1, MAXM + 1):  # Önemli Sapmalar'dan, açıklaması olmayan veya onay bekleyenler
        r = j + 4
        k = f"IFERROR(MATCH({j},'Önemli Sapmalar'!$M$2:$M${MAXM + 1},0),\"\")"
        for col, src in zip("OPQRS", "BCDHK"):
            ws[f"{col}{r}"] = f"=IF({k}=\"\",\"\",INDEX('Önemli Sapmalar'!${src}$2:${src}${MAXM + 1},{k}))"
        ws[f"R{r}"].number_format = MONEY
    ws.column_dimensions["H"].hidden = True
    for c in "IJKLM":
        ws.column_dimensions[c].hidden = True
    widths(ws, {"A": 18, "B": 10, "C": 28, "D": 60, "E": 14, "F": 12, "G": 14, "O": 18, "P": 9, "Q": 28, "R": 18, "S": 16})
    ws.freeze_panes = "A2"


def build_onay(wb):
    """Açıklama Onayı: A..W Butce_Aciklama sorgusunun tablosu (A1'e yüklenir), Y..AA kontrol formülleri."""
    ws = wb.create_sheet("Açıklama Onayı")
    for i, t in enumerate(["kalem satırı", "Güncel gerçekleşen", "Güncel bütçe", "Kontrol"]):
        ws.cell(1, 24 + i, t)
    header(ws, 1, ["Güncel gerçekleşen", "Güncel bütçe", "Kontrol"], 25)
    A, C, D, I, J, K, Lc, O, Pc = (OC[n] for n in ("Anahtar", "Bölüm", "Gider kodu", "Kapanış", "Aylar",
                                                    "Gerçekleşen (dosyada)", "Bütçe (dosyada)", "Okuma notu", "Kaynakta"))
    for r in range(2, MAXO + 2):
        ws[f"X{r}"] = (f'=IF(OR(${A}{r}="",LEFT(${A}{r},LEN("Dosya|"))="Dosya|"),"",'
                       f'IFERROR(MATCH(${C}{r}&"|"&${D}{r},{krng("H")},0),""))')
        ws[f"Y{r}"] = f'=IF(X{r}="","",INDEX({krng("K")},X{r}))'
        ws[f"Z{r}"] = f'=IF(X{r}="","",INDEX({krng("L")},X{r}))'
        changed = (f'OR(ISNUMBER(Y{r})<>ISNUMBER(${K}{r}),ISNUMBER(Z{r})<>ISNUMBER(${Lc}{r}),'
                   f'ABS(N(Y{r})-N(${K}{r}))>{TOLERANS},ABS(N(Z{r})-N(${Lc}{r}))>{TOLERANS})')
        ws[f"AA{r}"] = (f'=IF(${A}{r}="","",IF(${O}{r}<>"",${O}{r},IF(${I}{r}<>{H}!$B$21,"Önceki kapanış ("&${I}{r}&")",'
                        f'IF(${J}{r}<>{H}!$B$20,"Ay seçimi farklı (dosya: "&${J}{r}&")",'
                        f'IF(X{r}="","Bölüm/kod bu raporda yok",'
                        f'IF(AND(${Pc}{r}="Aktarıldı",${K}{r}="",${Lc}{r}=""),"Güncel (önceki dönemden aktarıldı)",'
                        f'IF({changed},"Tutar değişti","Güncel")))))))')
    fmt(ws, "YZ", 2, MAXO + 1, MONEY)
    last = MAXO + 1
    ws.conditional_formatting.add(f"AA2:AA{last}", FormulaRule(formula=['LEFT(AA2,LEN("Güncel"))="Güncel"'], fill=PatternFill("solid", bgColor="C6EFCE")))
    ws.conditional_formatting.add(f"AA2:AA{last}", FormulaRule(formula=['AND(AA2<>"",LEFT(AA2,LEN("Güncel"))<>"Güncel")'], fill=PatternFill("solid", bgColor="FFEB9C")))
    dv = DataValidation(type="list", formula1='"' + ",".join(DURUMLAR) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{OC['Durum']}2:{OC['Durum']}{last}")
    for c in (OC["Durum"], OC["Onay notu"]):
        for r in range(2, 202):
            ws[f"{c}{r}"].fill = INPUT_FILL
    ws["AC1"] = ("Bu sayfanın A1 hücresine Butce_Aciklama sorgusu yüklenir. Durum (sarı) ve Onay notu sütunlarını siz "
                 "doldurursunuz; Tümünü Yenile'de korunur ve işlem geçmişine Kontrol Paneli'ndeki adınızla yazılır. "
                 "Rapor, yalnız Kontrol = Güncel olan Onaylandı açıklamalarını gösterir (Bekliyor: [Onay bekliyor]). "
                 "Bu döneme aktar: önceki kapanışın açıklamasını bu kapanışa onaylı olarak taşır. "
                 "Kayıtlı durum sütununu değiştirmeyin.")
    ws["AC1"].font = NOTE
    ws["AC1"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.merge_cells("AC1:AH8")
    ws.column_dimensions["X"].hidden = True
    widths(ws, {"Y": 18, "Z": 18, "AA": 30, "AC": 16})
    ws.freeze_panes = "B2"


def build_dagitim(wb):
    ws = wb.create_sheet("Dağıtım")
    ws["A1"] = "Müdürlük dosyalarını hazırlama"
    ws["A1"].font = TITLE
    steps = [
        "Müdürlük dosyası yalnız o müdürlüğün verisini içerir; diğer bölümlerin tutarları dosyaya girmez.",
        "1. Bu raporu Dosya › Farklı Kaydet ile aşağıdaki önerilen adla kaydedin.",
        "2. Yeni dosyada Veri › Sorgular ve Bağlantılar › Butce_Veri › sağ tık › Düzenle › Gelişmiş Düzenleyici.",
        "3. MudurlukDosyasi satırına aşağıdaki değeri yazın › Bitti › Kapat ve Yükle. Kaydedip müdürlüğe gönderin.",
        "4. Müdürlük açıklamaları dosyadaki Açıklamalar sayfasına yazar ve dosyayı geri gönderir.",
        "5. Dönen dosyaları açıklama klasörüne koyun; ana raporda Tümünü Yenile › Açıklama Onayı sayfasında onaylayın.",
    ]
    for i, text in enumerate(steps, 2):
        ws.cell(i, 1, text).font = NOTE if i == 2 else Font(color="263746")
    header(ws, 9, ["Müdürlük", "Önerilen dosya adı", "Sorgudaki satır", "Bölüm sayısı"])
    for i in range(1, MAXD + 1):
        r = i + 9
        m = f"'_Liste'!$A${i + 1}"
        ws[f"A{r}"] = f'=IF({m}="","",{m})'
        ws[f"B{r}"] = f'=IF(A{r}="","",A{r}&"_"&{H}!$B$21&".xlsx")'
        ws[f"C{r}"] = f'=IF(A{r}="","","MudurlukDosyasi = "&CHAR(34)&A{r}&CHAR(34)&",")'
        ws[f"D{r}"] = f'=IF(A{r}="","",COUNTIF({brng("D")},A{r}))'
    widths(ws, {"A": 28, "B": 40, "C": 40, "D": 12})
    ws.sheet_view.showGridLines = False


def build_girdi(wb):
    ws = wb.create_sheet("Girdi Kaydı")
    ws["A1"] = "Raporun okuduğu dosyalar"
    ws["A1"].font = TITLE
    ws["A2"] = ("Her yenilemede güncellenir. Kaynak dosya sonradan değişirse boyut veya değiştirilme zamanı farklı olur; "
                "aylık raporu Farklı Kaydet ile saklamak, o ayın girdileriyle birlikte arşivlenmesini sağlar.")
    ws["A2"].font = NOTE
    header(ws, 4, ["Tür", "Dosya", "Dönem", "Boyut (KB)", "Değiştirilme zamanı", "Durum"])
    for k in range(1, MAXF + 1):
        r = k + 4
        f = find(f'"Girdi|{k}"')
        ws[f"G{r}"] = "=" + f
        g = f"$G{r}"
        ws[f"A{r}"] = f'=IF({g}="","",INDEX({vcol("Grup")},{g})&"")'
        ws[f"B{r}"] = f'=IF({g}="","",INDEX({vcol("Ad")},{g})&"")'
        ws[f"C{r}"] = (f'=IF({g}="","",IF(ISNUMBER(INDEX({vcol("Yıl")},{g})),INDEX({vcol("Yıl")},{g})&"-"&'
                       f'RIGHT("0"&INDEX({vcol("Sayı")},{g}),2),""))')
        ws[f"D{r}"] = f'=IF({g}="","",IF(ISNUMBER(INDEX({vcol("Kod")},{g})),INDEX({vcol("Kod")},{g})/1024,""))'
        ws[f"E{r}"] = f'=IF({g}="","",INDEX({vcol("Metin")},{g})&"")'
        ws[f"F{r}"] = f'=IF({g}="","",INDEX({vcol("Kaynak")},{g})&"")'
    fmt(ws, "D", 5, MAXF + 4, "#,##0.0")
    ws.column_dimensions["G"].hidden = True
    widths(ws, {"A": 12, "B": 40, "C": 10, "D": 12, "E": 20, "F": 18})
    ws.freeze_panes = "A5"


def build_surumler(wb):
    ws = wb.create_sheet("Bütçe Sürümleri")
    header(ws, 1, ["Bölüm / müdürlük / direktörlük", "Satır türü", "Gerçekleşen (TL)", "Güncel bütçe (TL)", "İlk bütçe (TL)",
                   "Güncel − ilk bütçe (TL)", "Gerçekleşen − güncel bütçe (TL)", "Gerçekleşen − ilk bütçe (TL)",
                   "İlk bütçeye göre sapma (%)", "k"])
    ws["L1"] = (f'=IF({BUTCEYILI}=0,"Seçili yıl bütçe yılı değil.","İlk bütçe: bölümün bu yıl okunan ilk kapanış dosyasındaki '
                f'bütçe. Klasörde Ocak dosyası yoksa ilk bulunan ay alınır (Girdi Kaydı).")')
    ws["L1"].font = NOTE
    for j in range(1, MAXL + 1):
        r = j + 1
        k = f"$J{r}"
        ws[f"J{r}"] = f"=IFERROR(MATCH({j},{drng('I')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        ws[f"C{r}"] = "=" + dval("O", k)
        ws[f"D{r}"] = "=" + dval("AM", k)
        ws[f"E{r}"] = "=" + dval("AN", k)
        ws[f"F{r}"] = f'=IF({num(f"D{r}", f"E{r}")},D{r}-E{r},"")'
        ws[f"G{r}"] = f'=IF({num(f"C{r}", f"D{r}")},C{r}-D{r},"")'
        ws[f"H{r}"] = f'=IF({num(f"C{r}", f"E{r}")},C{r}-E{r},"")'
        ws[f"I{r}"] = f'=IF({num(f"H{r}", f"E{r}")},IF(E{r}=0,"",H{r}/E{r}),"")'
    fmt(ws, "CDEFGH", 2, MAXL + 1, MONEY)
    fmt(ws, "I", 2, MAXL + 1, PCT)
    total_rows_style(ws, f"A2:I{MAXL + 1}", "B2")
    for col in "GHI":
        ws.conditional_formatting.add(f"{col}2:{col}{MAXL + 1}", FormulaRule(formula=[f"AND(ISNUMBER({col}2),{col}2>0)"], font=Font(color="BE303A")))
        ws.conditional_formatting.add(f"{col}2:{col}{MAXL + 1}", FormulaRule(formula=[f"AND(ISNUMBER({col}2),{col}2<0)"], font=Font(color="1B754C")))
    ws.column_dimensions["J"].hidden = True
    widths(ws, {"A": 34, "B": 20, "C": 20, "D": 20, "E": 20, "F": 20, "G": 22, "H": 22, "I": 14, "L": 60})
    ws.freeze_panes = "A2"


def build_trend(wb):
    ws = wb.create_sheet("Trend")
    ws["A1"] = "Aylık sapma trendi (gerçekleşen − karşılaştırma bütçesi)"
    ws["A1"].font = TITLE
    ws["B3"], ws["B4"] = "Aylık eşik (TL)", "En az üst üste ay"
    ws["C3"].fill = ws["C4"].fill = INPUT_FILL
    ws["C3"].number_format = COUNT
    ws["D3"] = f'="Boş = Ayarlar (trend_aylik_esik) veya önemlilik tutarı / 12. Şu an: "&FIXED({H}!$B$23,0)&" TL"'
    ws["D4"] = f'="Boş = Ayarlar (trend_en_az_ay) veya 3. Şu an: "&{H}!$B$24&" ay; kapanış ayında biten seri sayılır."'
    ws["D3"].font = ws["D4"].font = NOTE
    ws["A5"] = f'=IF({H}!$B$22="","Seçili yıl bütçe yılı değil; trend hesaplanmadı.","")'
    ws["A5"].font = NOTE
    header(ws, 7, ["Bölüm / müdürlük / direktörlük", "Satır türü"] + [m[:3] for m in MONTHS] + ["k"])
    # Kapsam toplamı (grafik için)
    ws["A8"], ws["B8"] = "Kapsam toplamı", "Toplam"
    for m in range(1, 13):
        col = L(2 + m)
        diff, miss = brng(BOLUM_COLS[f"Aylık fark {m}"]), brng(BOLUM_COLS[f"Aylık fark eksik {m}"])
        ws[f"{col}8"] = (f'=IF(OR({H}!$B$22="",{m}>N({H}!$B$22),COUNTIF({brng("I")},1)=0),"",'
                         f'IF(SUMIFS({miss},{brng("I")},1)>0,"",SUMIFS({diff},{brng("I")},1)))')
    for j in range(1, MAXL + 1):
        r = j + 8
        k = f"$O{r}"
        ws[f"O{r}"] = f"=IFERROR(MATCH({j},{drng('I')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        for m in range(1, 13):
            src = L(40 + m)  # _Duzen AO..AZ
            ws[f"{L(2 + m)}{r}"] = f'=IF(OR({k}="",{H}!$B$22="",{m}>N({H}!$B$22)),"",{dval(src, k)[0:]})'
    last = MAXL + 8
    fmt(ws, "CDEFGHIJKLMN", 8, last, "#,##0;-#,##0;0")
    total_rows_style(ws, f"A9:N{last}", "B9")
    ws.conditional_formatting.add(f"C8:N{last}", FormulaRule(formula=["AND(ISNUMBER(C8),C8>0)"], font=Font(color="BE303A")))
    ws.conditional_formatting.add(f"C8:N{last}", FormulaRule(formula=["AND(ISNUMBER(C8),C8<0)"], font=Font(color="1B754C")))
    for c in range(3, 15):
        ws.column_dimensions[L(c)].width = 13
    ws.column_dimensions["O"].hidden = True
    chart = LineChart()
    chart.title = "Kapsam toplamı: aylık sapma (TL)"
    chart.add_data(Reference(ws, min_col=3, max_col=14, min_row=8), from_rows=True, titles_from_data=False)
    chart.set_categories(Reference(ws, min_col=3, max_col=14, min_row=7))
    chart.legend = None
    ws.add_chart(ozet_gorunum.labelled(chart, 24, 7), "Q2")
    # Üst üste aleyhte giden kalemler
    ws["Q18"] = "Üst üste aleyhte giden kalemler"
    ws["Q18"].font = Font(bold=True, color="233C57")
    header(ws, 19, ["Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Üst üste aleyhte ay", "Toplam aleyhte ay",
                    "Seri toplam sapma (TL)", "Kapanış ayı sapması (TL)"], 17)
    for j in range(1, MAXM + 1):
        r = j + 19
        kk = f"IFERROR(MATCH({j},{krng('AL')},0),\"\")"
        ws[f"Z{r}"] = "=" + kk
        for col, src in zip("QRSTUVWX", ["D", "C", "E", "F", "AF", "AG", "AH", "AI"]):
            ws[f"{col}{r}"] = f'=IF($Z{r}="","",INDEX({krng(src)},$Z{r}))'
    fmt(ws, "WX", 20, MAXM + 19, MONEY)
    ws["Q20"] = f'=IF($Z20<>"",INDEX({krng("D")},$Z20),IF({H}!$B$22="","","Seri yok"))'
    ws.column_dimensions["Z"].hidden = True
    widths(ws, {"A": 32, "B": 18, "Q": 18, "R": 16, "S": 9, "T": 26, "U": 12, "V": 12, "W": 18, "X": 18})
    ws.freeze_panes = "C8"


def build_butce_tablolari(wb):
    """Güncel bütçe: bölüm, müdürlük ve direktörlük için ayrı sayfalar (kapanış yılı, 12 ay ve yıl toplamı)."""
    months = [m[:3] for m in MONTHS]
    for title, rank, extra in (("Bütçe - Bölüm", "CN", ("Müdürlük", "E")), ("Bütçe - Müdürlük", "CO", ("Direktörlük", "F")),
                               ("Bütçe - Direktörlük", "CP", None)):
        ws = wb.create_sheet(title)
        ws["A1"] = f'="{title.split(" - ")[1]} bütçeleri · "&{KAPYIL}&" (kapanış "&{H}!$B$21&" dosyasındaki güncel bütçe)"'
        ws["A1"].font = TITLE
        ws["A2"] = "Ay boşsa bütçe verisi eksiktir; yıl toplamı yalnız 12 ay doluysa hesaplanır. Kapsam: Kontrol Paneli."
        ws["A2"].font = NOTE
        cols = [title.split(" - ")[1]] + ([extra[0]] if extra else []) + months + ["Yıl toplamı", "İlk bütçe yıl toplamı", "Güncel − ilk (TL)"]
        header(ws, 4, cols)
        off = 2 if extra else 1  # ilk ay sütunu
        for j in range(1, MAXL + 1):
            r = j + 4
            k = f"$Z{r}"
            ws[f"Z{r}"] = f"=IFERROR(MATCH({j},{drng(rank)},0),\"\")"
            ws[f"A{r}"] = "=" + dval("C", k)
            if extra:
                ws[f"B{r}"] = "=" + dval(extra[1], k)
            for m in range(1, 13):
                ws.cell(r, off + m, "=" + dval(L(52 + m), k))
            t, il, fk = L(off + 13), L(off + 14), L(off + 15)
            first, last = L(off + 1), L(off + 12)
            ws[f"{t}{r}"] = f'=IF({k}="","",IF(COUNT({first}{r}:{last}{r})=12,SUM({first}{r}:{last}{r}),""))'
            ws[f"{il}{r}"] = "=" + dval("BY", k)
            ws[f"{fk}{r}"] = f'=IF({num(f"{t}{r}", f"{il}{r}")},{t}{r}-{il}{r},"")'
        fmt(ws, "".join(L(c) for c in range(off + 1, off + 16)), 5, MAXL + 4, MONEY)
        ws.column_dimensions["Z"].hidden = True
        ws.column_dimensions["A"].width = 30
        if extra:
            ws.column_dimensions["B"].width = 24
        for c in range(off + 1, off + 16):
            ws.column_dimensions[L(c)].width = 15
        ws.freeze_panes = ws.cell(5, off + 1).coordinate


def build_butce_degisimi(wb):
    ws = wb.create_sheet("Bütçe Değişimi")
    prev = f'IF({KAPAY}=1,"",{KAPYIL}&"-"&RIGHT("0"&({KAPAY}-1),2))'
    ws["A1"] = f'="Bütçe değişimi: "&{prev}&" → "&{H}!$B$21&" kapanış dosyası (güncel − önceki)"'
    ws["A1"].font = TITLE
    ws["A2"] = (f'=IF({KAPAY}=1,"Ocak kapanışında önceki ay farklı yılın bütçesidir; karşılaştırma yapılmaz.",'
                f'IF(COUNTIF({vcol("Tablo")},"OncekiToplam")=0,"Önceki ay kapanış dosyası okunamadı (Girdi Kaydı).",'
                f'"Yalnız bütçesi değişen satırlar. Önceki ay dosyası olmayan bölüm karşılaştırılmaz."))')
    ws["A2"].font = NOTE
    months = [m[:3] for m in MONTHS]
    header(ws, 4, ["Bölüm / müdürlük / direktörlük", "Satır türü"] + months + ["Toplam değişim (TL)", PREVIOUS_FILE, CLOSING_FILE])
    for j in range(1, MAXL + 1):
        r = j + 4
        k = f"$S{r}"
        ws[f"S{r}"] = f"=IFERROR(MATCH({j},{drng('CM')},0),\"\")"
        ws[f"A{r}"] = "=" + dval("C", k)
        ws[f"B{r}"] = "=" + dval("D", k)
        for m in range(1, 13):
            ws.cell(r, 2 + m, "=" + dval(L(77 + m), k))
        ws[f"O{r}"] = f'=IF({k}="","",IF(COUNT(C{r}:N{r})=0,"",SUM(C{r}:N{r})))'
        ws[f"P{r}"] = f'=IF({k}="","",IF(COUNT(INDEX({drng("BM")},{k}):INDEX({drng("BX")},{k}))=12,SUM(INDEX({drng("BM")},{k}):INDEX({drng("BX")},{k})),""))'
        ws[f"Q{r}"] = f'=IF({k}="","",IF(COUNT(INDEX({drng("BA")},{k}):INDEX({drng("BL")},{k}))=12,SUM(INDEX({drng("BA")},{k}):INDEX({drng("BL")},{k})),""))'
    fmt(ws, "CDEFGHIJKLMNOPQ", 5, MAXL + 4, "#,##0;-#,##0;0")
    total_rows_style(ws, f"A5:Q{MAXL + 4}", "B5")
    ws.conditional_formatting.add(f"C5:O{MAXL + 4}", FormulaRule(formula=["AND(ISNUMBER(C5),C5>0)"], font=Font(color="BE303A")))
    ws.conditional_formatting.add(f"C5:O{MAXL + 4}", FormulaRule(formula=["AND(ISNUMBER(C5),C5<0)"], font=Font(color="1B754C")))
    ws["A5"] = f'=IF($S5<>"",INDEX({drng("C")},$S5),IF(OR({KAPAY}=1,COUNTIF({vcol("Tablo")},"OncekiToplam")=0),"","Bütçe değişmedi"))'
    ws.column_dimensions["S"].hidden = True
    # Kalem düzeyi
    ws["U3"] = "Bütçesi değişen kalemler"
    ws["U3"].font = Font(bold=True, color="233C57")
    header(ws, 4, ["Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Değişen ay sayısı", PREVIOUS_FILE + " (TL)",
                   CLOSING_FILE + " (TL)", "Değişim (TL)"] + months, 21)
    for j in range(1, MAXM + 1):
        r = j + 4
        kk = f"$AW{r}"
        ws[f"AW{r}"] = f"=IFERROR(MATCH({j},{krng('AS')},0),\"\")"
        for col, src in zip(["U", "V", "W", "X", "Y", "Z", "AA", "AB"], ["D", "C", "E", "F", "AQ", "AP", "AO", "AR"]):
            ws[f"{col}{r}"] = f'=IF({kk}="","",INDEX({krng(src)},{kk}))'
        for m in range(1, 13):
            g = f"INDEX({VBO},INDEX({krng('AM')},{kk}),{m})"
            pv = f"INDEX({VBO},INDEX({krng('AN')},{kk}),{m})"
            ws.cell(r, 28 + m, f'=IF({kk}="","",IF(AND(ISNUMBER({g}),ISNUMBER({pv})),{g}-{pv},""))')
    fmt(ws, ["Z", "AA", "AB"], 5, MAXM + 4, MONEY)
    fmt(ws, [L(28 + m) for m in range(1, 13)], 5, MAXM + 4, "#,##0;-#,##0;0")
    ws["U5"] = f'=IF($AW5<>"",INDEX({krng("D")},$AW5),IF(OR({KAPAY}=1,COUNTIF({vcol("Tablo")},"OncekiToplam")=0),"","Değişen kalem yok"))'
    ws.column_dimensions["AW"].hidden = True
    widths(ws, {"A": 32, "B": 18, "U": 16, "V": 16, "W": 9, "X": 26, "Y": 10, "Z": 18, "AA": 18, "AB": 16})
    ws.freeze_panes = "C5"


def build_ozet(wb):
    """Yönetici özeti: Python raporuyla aynı görünüm (python/ozet_gorunum.py), içerik formül.

    Fark: "Bütçeden en çok ayrılan kalemler" tek tablodur ve en alttadır; satır sayısı Kontrol Paneli'nden değiştiği için
    sayfanın ortasında boş satır kalmaz. Grafik verisi gizli K:U, sıralama gizli W:AD sütunlarındadır.
    """
    ws = wb.create_sheet("Yönetici Özeti", 1)
    Bo = brng
    g = ozet_gorunum
    g.prepare(ws)
    for c in ("V", "W", "X", "Y", "Z", "AA", "AB", "AC", "AD"):
        ws.column_dimensions[c].hidden = True
    names = "'_H'!$C$19:$N$19"
    first, last = f"INDEX({SELLIST},1,1)", f"INDEX({SELLIST},1,{SELCOUNT})"
    g.heading(ws, "Yönetici özeti", (
        f'=IF({KAPYIL}="","Veri yok",IF({KAPSAM}="Tümü","",{KAPSAM}&" · ")&INDEX({names},1,{first})'
        f'&IF({SELCOUNT}>1,IF({last}-{first}+1={SELCOUNT},"–",", … ")&INDEX({names},1,{last}),"")&" "&{YIL}'
        f'&" · Kaynak kapanış "&{KAPYIL}&"-"&RIGHT("0"&{KAPAY},2))'))
    ws["A3"] = "=IF('Kontrol Paneli'!$C$7=\"İlk bütçe (yıl başı)\",\"Karşılaştırma bütçesi: ilk bütçe (yıl başı)\",\"\")"
    ws["A3"].font = Font(name="Calibri", bold=True, color="9C5700")

    # --- Göstergeler (tam tutar): kartlar ve cümleler bu hücreleri okur
    in_scope = f"{Bo('I')},1"

    def scoped(value, missing):
        return (f'IF(OR(COUNTIF({Bo("I")},1)=0,SUMIFS({Bo(BOLUM_COLS[missing])},{in_scope})>0),"",'
                f'SUMIFS({Bo(value)},{in_scope}))')

    top = f"MATCH(MAX({drng('I')}),{drng('I')},0)"
    n = g.TABLES + 1  # ilk gösterge satırı
    cell_of = {k: f"$D${n + i}" for i, k in enumerate(
        ("A", "B", "fark", "oran", "yön", "tahmin", "yıllık", "tfark"))}
    rows = [
        ("Gerçekleşen (TL)", "=" + scoped("L", "eksik A"), MONEY),
        ("Bütçe (TL)", f'=IF({BUTCEYILI}=0,"",' + scoped("M", "eksik B") + ")", MONEY),
        ("Gerçekleşen − bütçe (TL)", f'=IF({num(cell_of["A"], cell_of["B"])},{cell_of["A"]}-{cell_of["B"]},"")', MONEY),
        ("Sapma oranı (%)", f'=IF({num(cell_of["fark"], cell_of["B"])},IF({cell_of["B"]}=0,"",{cell_of["fark"]}/{cell_of["B"]}),"")', PCT),
        ("Yön", f'=IF({BUTCEYILI}=0,"Bütçe yılı dışında",IF(ISNUMBER({cell_of["fark"]}),IF({cell_of["fark"]}>0,"Aleyhte",'
                f'IF({cell_of["fark"]}<0,"Lehte","Bütçede")),""))', None),
        ("Yıl sonu tahmini: gerçekleşen + kalan bütçe (TL)", f'=IF({BUTCEYILI}=0,"",IFERROR(INDEX({drng("V")},{top}),""))', MONEY),
        ("Yıllık bütçe (TL)", f'=IF({BUTCEYILI}=0,"",IFERROR(INDEX({drng("U")},{top}),""))', MONEY),
        ("Tahmin − yıllık bütçe (TL)", f'=IF({num(cell_of["tahmin"], cell_of["yıllık"])},{cell_of["tahmin"]}-{cell_of["yıllık"]},"")', MONEY),
        ("Veri kontrolü", "=COUNTIF('Veri Kontrolü'!$H$4:$H$723,\"Doğrulandı\")&\" / \"&COUNTIF('Veri Kontrolü'!$H$4:$H$723,\"?*\")&\" kontrol doğrulandı\"", None),
        ("Uyarı sayısı", WARNING_COUNT, "0"),
        ("Önemli sapma", f'=IF({BUTCEYILI}=0,"Uygulanmadı",COUNT({krng("S")})&" kalem ("&COUNT({krng("U")})&" aleyhte)")', None),
        ("Önemlilik eşiği", f'="≥ "&FIXED({ESIK},0)&" TL ve ≥ %"&{ORAN}*100', None),
        ("Bütçe değişimi (önceki aya göre)", f'=IF(COUNTIF({vcol("Tablo")},"OncekiToplam")=0,"Karşılaştırma yok (Ocak kapanışı veya önceki ay dosyası yok)",'
                                             f'COUNT({krng("AS")})&" kalemde değişti, yıllık toplam etki "&FIXED(SUMIFS({krng("AR")},{krng("AS")},">0"),0)&" TL")', None),
        ("Üst üste aleyhte giden kalem", f'=IF({H}!$B$22="","Bütçe yılı dışında",COUNT({krng("AL")})&" kalem (≥ "&{H}!$B$24&" ay, aylık ≥ "&FIXED({H}!$B$23,0)&" TL)")', None),
        ("Önceki yıl aynı aylar (TL)", "=" + scoped("O", "eksik P"), MONEY),
    ]
    g.section(ws, g.TABLES, "Göstergeler (tam tutar)")
    for r, (label, formula, number_format) in enumerate(rows, n):
        ws.cell(r, 1, label)
        cell = ws.cell(r, 4, formula)
        cell.alignment = Alignment(horizontal="left")
        g.table_row(ws, r, 4)
        if number_format:
            cell.number_format = number_format
    prior = f"$D${n + len(rows) - 1}"
    direction_colors(ws, f"D{n + 4}")

    def tl(c, signed=False):
        """Cümledeki tutar: 3.449,4 mn TL ya da 812.500 TL (FIXED yerel ayraçla yazar). signed: tutarın kendisi, eksi korunur."""
        if signed:
            return f'IF(ABS({c})>=1000000,FIXED({c}/1000000,1)&" mn TL",FIXED(ROUND({c},0),0)&" TL")'
        return f'IF(ABS({c})>=1000000,FIXED(ABS({c})/1000000,1)&" mn TL",FIXED(ABS({c}),0)&" TL")'

    def pct(c, digits):
        return f'"%"&FIXED(ABS({c})*100,{digits})'

    # --- kartlar
    A, BU, FARK, ORANI, TAHMIN, YILLIK, TFARK = (cell_of[k] for k in ("A", "B", "fark", "oran", "tahmin", "yıllık", "tfark"))
    growth = f"({A}-{prior})/{prior}"
    past = (f'=IF(ISNUMBER({prior}),"Geçen yıl aynı aylar "&{tl(prior, True)}&IF(AND(ISNUMBER({A}),{prior}<>0)," · "&{pct(growth, 1)}'
            f'&IF({A}>={prior}," artış"," azalış"),""),"")')
    side = lambda c: f'IF({c}>0," üstünde"," altında")'  # noqa: E731
    outside = f'IF({BUTCEYILI}=0,"Bütçe yılı dışında","")'
    g.card(ws, 0, "Gerçekleşen gider", f"={A}", past)
    g.card(ws, 1, "Bütçe", f"={BU}", f'=IF(ISNUMBER({YILLIK}),"Yıllık bütçe "&{tl(YILLIK, True)},{outside})')
    g.card(ws, 2, "Bütçeye göre fark", f"={FARK}",
           f'=IF(ISNUMBER({ORANI}),IF({FARK}=0,"","Bütçenin "&{pct(ORANI, 2)}&{side(FARK)}),"")')
    g.card(ws, 3, "Yıl sonu tahmini", f"={TAHMIN}",
           f'=IF(ISNUMBER({TFARK}),IF({TFARK}=0,"","Yıllık bütçenin "&{tl(TFARK)}&{side(TFARK)}),"")')
    for column, source in (("E", FARK), ("G", TFARK)):
        for sign, color in ((">0", g.RED), ("<0", g.GREEN)):
            ws.conditional_formatting.add(f"{column}{g.CARDS + 2}", FormulaRule(
                formula=[f"AND(ISNUMBER({source}),{source}{sign})"], font=Font(color=color, bold=True)))

    # --- bölüm ve gider grubu farkları: gizli W:Z (bölüm), AA:AD (grup) · ad, fark, sıralama anahtarı
    kapsam = f'IF({KAPSAM}="Tümü","*",{KAPSAM})'
    d0 = g.DATA + 1
    dn, gn = d0 + MAXD - 1, d0 + 59
    for i in range(MAXD):
        r = d0 + i
        ws[f"W{r}"] = f'=IF(N(INDEX({Bo("I")},{i + 1}))=1,INDEX({Bo("C")},{i + 1}),"")'
        ws[f"X{r}"] = (f'=IF(W{r}="","",IF(AND(ISNUMBER(INDEX({Bo("L")},{i + 1})),ISNUMBER(INDEX({Bo("M")},{i + 1}))),'
                       f'INDEX({Bo("L")},{i + 1})-INDEX({Bo("M")},{i + 1}),""))')
        ws[f"Y{r}"] = f'=IF(ISNUMBER(X{r}),ABS(X{r})+(100-ROW())/1000000,"")'
    grup = f"{krng('D')},{kapsam},{krng('G')}"
    for i in range(60):
        r = d0 + i
        ws[f"AA{r}"] = f"=INDEX('_Liste'!$B$2:$B$61,{i + 1})&\"\""
        ws[f"AB{r}"] = (f'=IF(OR(AA{r}="",{BUTCEYILI}=0),"",IF(OR(COUNTIFS({grup},AA{r})=0,'
                        f'COUNTIFS({grup},AA{r},{krng("K")},"")+COUNTIFS({grup},AA{r},{krng("L")},"")>0),"",'
                        f'SUMIFS({krng("K")},{grup},AA{r})-SUMIFS({krng("L")},{grup},AA{r})))')
        ws[f"AC{r}"] = f'=IF(ISNUMBER(AB{r}),ABS(AB{r})+(100-ROW())/1000000,"")'

    # --- grafik verisi: başlık satırında seri adları, üstünde birim ve grafik başlığı
    unit = g.DATA - 1
    months = 12
    base = f'{vcol("Tablo")},"Gider",{vcol("Müdürlük")},{kapsam},{vcol("Yıl")},{YIL}'
    lost = f'SUMPRODUCT(({Bo("I")}=1)*({Bo("K")}=""))'  # kapanış dosyası hiç gelmemiş bölüm: aylık toplam eksik kalır
    for column, title in zip("KLM", ("Ay", "Gerçekleşen", "Bütçe")):
        ws[f"{column}{g.DATA}"] = title
    raw = "NOP"  # N: seçili ay no; ölçeksiz tutar R ve V sütunlarında
    ws["M" + str(g.DATA)] = f'=IF({BUTCEYILI}=1,"Bütçe","Geçen yıl")'
    for i in range(months):
        r = d0 + i
        mi = f"$N{r}"
        ws[f"N{r}"] = f"=INDEX({SELLIST},1,{i + 1})"
        ws[f"K{r}"] = f'=IF({mi}="","",INDEX({names},1,{mi}))'
        for source, target, year in (("G", "R", YIL), ("B", "V", None)):
            rng = VG if source == "G" else VB
            if source == "G":
                ws[f"R{r}"] = (f'=IF(OR({mi}="",{lost}>0),"",IF(COUNTIFS({base},INDEX({VG},0,{mi}),"")>0,"",'
                               f'SUMIFS(INDEX({VG},0,{mi}),{base})))')
            else:
                old = base.rsplit(",", 1)[0] + f",{YIL}-1"
                ws[f"V{r}"] = (f'=IF(OR({mi}="",{lost}>0),"",IF({BUTCEYILI}=1,IF(COUNTIFS({base},INDEX({rng},0,{mi}),"")>0,"",'
                               f'SUMIFS(INDEX({rng},0,{mi}),{base})),IF(COUNTIFS({old},INDEX({VG},0,{mi}),"")>0,"",'
                               f'SUMIFS(INDEX({VG},0,{mi}),{old}))))')
        ws[f"L{r}"] = f'=IF(ISNUMBER(R{r}),R{r}/$N${unit},0)'
        ws[f"M{r}"] = f'=IF(ISNUMBER(V{r}),V{r}/$N${unit},0)'
        ws[f"L{r}"].number_format = ws[f"M{r}"].number_format = g.LABEL
    end = d0 + months - 1
    ws[f"N{unit}"] = f"=IF(MAX(R{d0}:R{end},V{d0}:V{end})>=1000000,1000000,1)"
    ws[f"K{unit}"] = f'="Aylara göre gider ("&IF($N${unit}=1,"TL)","mn TL)")'
    for column, count, src, end_src, title in ((15, g.TOP_BARS, "WXY", dn, "Bütçe farkı en büyük bölümler ("),
                                               (19, g.GROUP_BARS, ("AA", "AB", "AC"), gn, "Gider gruplarının bütçe farkı (")):
        name, over, under = L(column), L(column + 1), L(column + 2)
        s_name, s_value, s_key = (f"${c}${d0}:${c}${end_src}" for c in src)
        ws[f"{over}{unit}"] = f"=IF(MAX({s_key})>=1000000,1000000,1)"
        ws[f"{name}{unit}"] = f'="{title}"&IF(${over}${unit}=1,"TL)","mn TL)")'
        for c, text in ((name, "Ad"), (over, "Bütçenin üstünde"), (under, "Bütçenin altında")):
            ws[f"{c}{g.DATA}"] = text
        for i in range(count):
            r = d0 + i
            at = f"MATCH(LARGE({s_key},{i + 1}),{s_key},0)"
            ws[f"{name}{r}"] = f'=IF(COUNT({s_key})<{i + 1},"",INDEX({s_name},{at}))'
            for c, sign in ((over, ">"), (under, "<")):
                value = f"INDEX({s_value},{at})"
                ws[f"{c}{r}"] = f'=IF(COUNT({s_key})<{i + 1},0,IF({value}{sign}0,{value}/${over}${unit},0))'
                ws[f"{c}{r}"].number_format = g.LABEL
    g.monthly_chart(ws, ("Aylara göre gider (mn TL)", f"$K${unit}"), months)
    g.variance_chart(ws, ("Bütçe farkı en büyük bölümler (mn TL)", f"$O${unit}"), 15, g.TOP_BARS, "A", "D")
    g.variance_chart(ws, ("Gider gruplarının bütçe farkı (mn TL)", f"$S${unit}"), 19, g.GROUP_BARS, "E", "H")

    # --- cümleler: sonuç, en çok ayrılan bölümler, yıl sonu
    key, value, dept = f"$Y${d0}:$Y${dn}", f"$X${d0}:$X${dn}", f"$W${d0}:$W${dn}"
    ws[f"Z{d0}"] = f"=IF(COUNT({value})=0,0,MAX({value}))"
    ws[f"Z{d0 + 1}"] = f"=IF(COUNT({value})=0,0,MIN({value}))"
    hi, lo = f"$Z${d0}", f"$Z${d0 + 1}"
    hi_name, lo_name = f"INDEX({dept},MATCH({hi},{value},0))", f"INDEX({dept},MATCH({lo},{value},0))"
    ws[f"Z{d0 + 2}"] = (
        f'=IF(ISNUMBER({A}),IF(ISNUMBER({FARK}),IF(ROUND({FARK},2)=0,"Gider "&{tl(A, True)}&", bütçeyle aynı.",'
        f'"Gider "&{tl(A, True)}&", bütçenin "&{tl(FARK)}&IF(ISNUMBER({ORANI})," ("&{pct(ORANI, 2)}&")","")&{side(FARK)}&"."),'
        f'"Gider "&{tl(A, True)}&"."),"Veri yok")')
    ws[f"Z{d0 + 3}"] = (
        f'=IF(OR({BUTCEYILI}=0,AND({hi}<=0,{lo}>=0)),"",CHAR(10)&IF({hi}>0,"Bütçeyi en çok aşan bölüm "&{hi_name}&" ("&{tl(hi)}&")"'
        f'&IF({lo}<0,", en çok altında kalan "&{lo_name}&" ("&{tl(lo)}&").","."),'
        f'"Bütçenin en çok altında kalan bölüm "&{lo_name}&" ("&{tl(lo)}&")."))')
    ws[f"Z{d0 + 4}"] = (
        f'=IF(ISNUMBER({TFARK}),IF(ROUND({TFARK},2)=0,"",CHAR(10)&"Kalan aylar bütçede kalırsa yıl "&{tl(TAHMIN, True)}'
        f'&" ile kapanır; yıllık bütçenin "&{tl(TFARK)}&{side(TFARK)}&"."),"")')
    ws[f"A{g.HEAD}"] = f"=$Z${d0 + 2}&$Z${d0 + 3}&$Z${d0 + 4}"

    # --- kalem tablosu: önce bütçeyi aşanlar, sonra altında kalanlar; satır arası boşluk yok
    t0 = n + len(rows) + 1
    g.section(ws, t0, "Bütçeden en çok ayrılan kalemler")
    g.table_header(ws, t0 + 1, ["Müdürlük", "Bölüm", "Kod", "Gider kalemi", "Gerçekleşen (TL)", "Bütçe (TL)", "Fark (TL)",
                                "Sapma (%)"], numeric=(5, 6, 7, 8))
    t1 = t0 + 2
    ws["W" + str(unit)] = f"=MIN({OZETN},COUNT({krng('U')}))"
    ws["X" + str(unit)] = f"=MIN({OZETN},COUNT({krng('W')}))"
    n_over, n_under = f"$W${unit}", f"$X${unit}"
    for i in range(1, 21):
        r = t1 + i - 1
        ws[f"J{r}"] = (f'=IF({i}<={n_over},IFERROR(MATCH({i},{krng("U")},0),""),'
                       f'IF({i}<={n_over}+{n_under},IFERROR(MATCH({i}-{n_over},{krng("W")},0),""),""))')
        for col, src in zip("ABCDEFGH", ["D", "C", "E", "F", "K", "L", "O", "P"]):
            ws[f"{col}{r}"] = f'=IF($J{r}="","",INDEX({krng(src)},$J{r}))'
            ws[f"{col}{r}"].font = Font(name="Calibri", size=11, color=g.INK)
        ws[f"C{r}"].alignment = Alignment(horizontal="left")
        for col in "EFG":
            ws[f"{col}{r}"].number_format = g.WHOLE
        ws[f"H{r}"].number_format = "0.0%"
    # Tablo satırında yazılırsa yandaki formüllü (boş görünen) hücre metni keser; başlık satırında sağı gerçekten boş.
    ws[f"D{t0}"] = f'=IF($J{t1}<>"","",IF({BUTCEYILI}=0,"Bütçe yılı dışında","Önemlilik eşiğini aşan kalem yok"))'
    ws[f"D{t0}"].font = Font(name="Calibri", size=11, color=g.MUTED)
    line = Border(bottom=Side(style="thin", color="E8EDF0"))
    for sign, color in ((">0", g.RED), ("<0", g.GREEN)):  # renk önce: LibreOffice çakışan kurallardan ilkini uygular
        ws.conditional_formatting.add(f"G{t1}:H{t1 + 19}", FormulaRule(
            formula=[f"AND(ISNUMBER($G{t1}),$G{t1}{sign})"], font=Font(color=color, bold=True), border=line))
    ws.conditional_formatting.add(f"A{t1}:H{t1 + 19}", FormulaRule(formula=[f'$J{t1}<>""'], border=line))
    ws.print_area = f"A1:H{t1 + 19}"


def build_pano(wb):
    ws = wb.create_sheet("Pano", 2)
    ws["A1"] = "Pano"
    ws["A1"].font = TITLE
    ws["A2"] = ("Filtreleri B4:B6 açılır listelerinden seçin. Kapsam ve aylar Kontrol Paneli'nden gelir. "
                "Eksik aylık tutarlar 0 sayılır; kesin toplamlar Genel Özet'tedir.")
    ws["A2"].font = NOTE
    for r, (label, col) in enumerate((("Müdürlük", "A"), ("Bölüm", "C"), ("Gider grubu", "B")), 4):
        ws.cell(r, 1, label).font = BOLD
        cell = ws.cell(r, 2, "Tümü")
        cell.fill = INPUT_FILL
        dv = DataValidation(type="list", formula1=f"'_Liste'!${col}$1:${col}${MAXD + 1}")
        ws.add_data_validation(dv)
        dv.add(cell)
    crit_m = f'IF($B$4="Tümü",IF({KAPSAM}="Tümü","*",{KAPSAM}),$B$4)'
    crit_d = 'IF($B$5="Tümü","*",$B$5)'
    crit_g = 'IF($B$6="Tümü","*",$B$6)'
    kal = f"{krng('D')},{crit_m},{krng('C')},{crit_d},{krng('G')},{crit_g}"
    kpis = [
        ("Gerçekleşen (TL)", f"=SUMIFS({krng('K')},{kal})", MONEY),
        ("Bütçe (TL)", f'=IF({BUTCEYILI}=1,SUMIFS({krng("L")},{kal}),"")', MONEY),
        ("Gerçekleşen − bütçe (TL)", '=IF(E5="","",E4-E5)', MONEY),
        ("Sapma (%)", '=IF(OR(E5="",E5=0),"",E6/E5)', PCT),
        ("Yön", '=IF(E6="","",IF(E6>0,"Aleyhte",IF(E6<0,"Lehte","Bütçede")))', None),
        ("Önceki yıl aynı aylar (TL)", f"=SUMIFS({krng('N')},{kal})", MONEY),
    ]
    for r, (label, formula, number_format) in enumerate(kpis, 4):
        ws.cell(r, 4, label).font = BOLD
        cell = ws.cell(r, 5, formula)
        if number_format:
            cell.number_format = number_format
    direction_colors(ws, "E8")
    header(ws, 11, ["Ay", "Gerçekleşen (TL)", "Bütçe (TL)", "Önceki yıl (TL)", "Gerçekleşen − bütçe (TL)"])
    base = f'{vcol("Tablo")},"Gider",{vcol("Müdürlük")},{crit_m},{vcol("Bölüm")},{crit_d},{vcol("Grup")},{crit_g}'
    for i in range(1, 13):
        r = 11 + i
        mi = f"INDEX({SELLIST},1,{i})"
        ws[f"A{r}"] = f'=IF({mi}="","",INDEX(\'_H\'!$C$19:$N$19,1,{mi})&" "&{YIL})'
        ws[f"B{r}"] = f'=IF({mi}="","",SUMIFS(INDEX({VG},0,{mi}),{base},{vcol("Yıl")},{YIL}))'
        ws[f"C{r}"] = f'=IF(OR({mi}="",{BUTCEYILI}=0),"",SUMIFS(INDEX({VB},0,{mi}),{base},{vcol("Yıl")},{YIL}))'
        ws[f"D{r}"] = f'=IF({mi}="","",SUMIFS(INDEX({VG},0,{mi}),{base},{vcol("Yıl")},{YIL}-1))'
        ws[f"E{r}"] = f'=IF(AND(ISNUMBER(B{r}),ISNUMBER(C{r})),B{r}-C{r},"")'
    fmt(ws, "BCDE", 12, 23, MONEY)
    header(ws, 25, ["Gider grubu", "Gerçekleşen (TL)", "Bütçe (TL)", "Gerçekleşen − bütçe (TL)", "Sapma (%)"])
    kal_g = f"{krng('D')},{crit_m},{krng('C')},{crit_d}"
    for i in range(1, 21):
        r = 25 + i
        ws[f"A{r}"] = f"=IF(INDEX('_Liste'!$B$2:$B$61,{i})=\"\",\"\",INDEX('_Liste'!$B$2:$B$61,{i}))"
        ws[f"B{r}"] = f'=IF(A{r}="","",SUMIFS({krng("K")},{kal_g},{krng("G")},A{r}))'
        ws[f"C{r}"] = f'=IF(OR(A{r}="",{BUTCEYILI}=0),"",SUMIFS({krng("L")},{kal_g},{krng("G")},A{r}))'
        ws[f"D{r}"] = f'=IF(AND(ISNUMBER(B{r}),ISNUMBER(C{r})),B{r}-C{r},"")'
        ws[f"E{r}"] = f'=IF(AND(ISNUMBER(D{r}),ISNUMBER(C{r})),IF(C{r}=0,"",D{r}/C{r}),"")'
    fmt(ws, "BCD", 26, 45, MONEY)
    fmt(ws, "E", 26, 45, PCT)
    header(ws, 47, ["Bölüm", "Müdürlük", "Gerçekleşen (TL)", "Bütçe (TL)", "Gerçekleşen − bütçe (TL)", "Sapma (%)"])
    kal_d = f"{krng('G')},{crit_g}"
    for i in range(1, MAXD + 1):
        r = 47 + i
        name = f"INDEX('_Liste'!$C$2:$C${MAXD + 1},{i})"
        ws[f"A{r}"] = f'=IF({name}="","",{name})'
        ws[f"B{r}"] = f'=IF(A{r}="","",INDEX({brng("D")},MATCH(A{r},{brng("C")},0)))'
        ws[f"C{r}"] = f'=IF(A{r}="","",SUMIFS({krng("K")},{kal_d},{krng("C")},A{r}))'
        ws[f"D{r}"] = f'=IF(OR(A{r}="",{BUTCEYILI}=0),"",SUMIFS({krng("L")},{kal_d},{krng("C")},A{r}))'
        ws[f"E{r}"] = f'=IF(AND(ISNUMBER(C{r}),ISNUMBER(D{r})),C{r}-D{r},"")'
        ws[f"F{r}"] = f'=IF(AND(ISNUMBER(E{r}),ISNUMBER(D{r})),IF(D{r}=0,"",E{r}/D{r}),"")'
    fmt(ws, "CDE", 48, 47 + MAXD, MONEY)
    fmt(ws, "F", 48, 47 + MAXD, PCT)
    widths(ws, {"A": 24, "B": 22, "C": 20, "D": 26, "E": 22, "F": 14})

    trend = BarChart()
    trend.type = "col"
    trend.title = "Aylık gerçekleşen ve bütçe (mn TL)"
    trend.add_data(Reference(ws, min_col=2, max_col=3, min_row=11, max_row=23), titles_from_data=True)
    trend.set_categories(Reference(ws, min_col=1, min_row=12, max_row=23))
    prior = LineChart()
    # Seçili olmayan ayda hücre "" döner; gerçek Excel bunu sıfır çizip çizgiyi yere indiriyordu. Grafik, boş ayı #YOK
    # veren gizli yardımcı sütundan okur (tabloda hata görünmez).
    h = ws.parent["_H"]
    h["Z1"] = "='Pano'!$D$11"
    for r in range(12, 24):
        h[f"Z{r - 10}"] = f"=IF(ISNUMBER('Pano'!$D${r}),'Pano'!$D${r},NA())"
    prior.add_data(Reference(h, min_col=26, min_row=1, max_row=13), titles_from_data=True)
    trend += prior
    trend.visible_cells_only = False
    ws.add_chart(ozet_gorunum.labelled(trend, 26, 8.2, number_format=ozet_gorunum.SHORT), "H4")
    groups = BarChart()
    groups.type = "bar"
    groups.title = "Gider grubu: bütçe farkı (TL)"
    # Tabloda 20 satır var; boş grup satırları grafiği sıkıştırıp "0" etiketi basmasın diye ilk 10'u çizilir ve sıfır yazılmaz
    groups.add_data(Reference(ws, min_col=4, min_row=25, max_row=35), titles_from_data=True)
    groups.set_categories(Reference(ws, min_col=1, min_row=26, max_row=35))
    groups.legend = None
    groups.x_axis.scaling.orientation = "maxMin"  # ilk grup üstte, tablodaki sırayla
    ws.add_chart(ozet_gorunum.labelled(groups, 18, 8, number_format="#,##0;-#,##0;;"), "H21")
    ws.sheet_view.showGridLines = False


def build(rows=None):
    wb = Workbook()
    build_panel(wb)
    veri = wb.create_sheet("Veri")
    if rows:  # örnek kopya; boş şablonda A1 sorgunun yükleneceği yer olarak boş kalır
        veri.append(COLUMNS)
        for row in rows:
            veri.append(row)
    # Veri sayfası BOŞ kalır: sorgunun tablosunun sağına yazılan tek bir hücre bile (eskiden AL1'deki açıklama notu)
    # Excel'in yüklemede sütun eklemesine, şablondaki bütün Veri!X:X başvurularının kaymasına yol açar. Sayfanın
    # ne olduğu Kontrol Paneli'nin Sayfalar listesinde yazar.
    build_helpers(wb)
    build_bolum(wb)
    build_duzen(wb)
    build_aciklama(wb)
    build_kalem(wb)
    build_satir(wb)
    build_kgrup(wb)
    last_uy = build_lists(wb)
    build_genel(wb)
    build_giderler(wb)
    build_birim(wb)
    build_onemli(wb)
    build_tahmin(wb)
    build_hacim(wb)
    build_kalem_ayrinti(wb)
    build_kontrol(wb)
    build_revizyon(wb)
    build_uyarilar(wb, last_uy)
    build_ozet(wb)
    build_pano(wb)
    build_onay(wb)
    build_dagitim(wb)
    build_girdi(wb)
    build_surumler(wb)
    build_butce_tablolari(wb)
    build_butce_degisimi(wb)
    build_trend(wb)
    order = ["Kontrol Paneli", "Yönetici Özeti", "Pano", "Genel Özet", "Giderler", "Birim Maliyet", "Önemli Sapmalar",
             "Yıl Sonu Tahmini", "Hacim ve Birim Maliyet", "Kalem Ayrıntısı", "Bütçe Sürümleri", "Bütçe - Bölüm", "Bütçe - Müdürlük", "Bütçe - Direktörlük", "Bütçe Değişimi", "Trend", "Veri Kontrolü", "Revizyonlar", "Uyarılar", "Açıklamalar",
             "Açıklama Onayı", "Dağıtım", "Girdi Kaydı", "Veri"]
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else 100)
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0
    return wb


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--ornek", type=Path, help="örnek veriyle dolu kopyanın yolu")
    parser.add_argument("--cikti", type=Path)
    parser.add_argument("--dil", choices=["tr", "en"], default="tr", help="Şablon dili (en: tools/pq_dil.py)")
    args = parser.parse_args()

    def dil(wb):
        if args.dil == "en":
            from pq_dil import to_english

            to_english(wb)
        return wb

    if args.ornek:
        from pq_veri import build as veri

        if args.dil == "en":
            from pq_sozluk import table_to_english

            rows = table_to_english(COLUMNS, veri(ROOT / "python" / "ornek_en" / "Settings.xlsx"))[1]
        else:
            rows = veri(ROOT / "python" / "ornek" / "Ayarlar.xlsx")
        dil(build(rows)).save(args.ornek)
        print("örnek:", args.ornek)
    else:
        name = "Butce_Rapor_Sablonu_EN.xlsx" if args.dil == "en" else "Butce_Rapor_Sablonu.xlsx"
        out = args.cikti or ROOT / "powerquery" / name
        dil(build()).save(out)
        print("şablon:", out)
