"""İngilizce örnek set: Türkçe örnek dosyaların aynı sayılarla, İngilizce adlarla yazılmış hâli.

    python tools/ornek_en.py            # python/ornek_en ve makro/ornek_en klasörlerini yeniden üretir
    python tools/ornek_en.py kontrol    # depodakiler güncel mi (CI)

Bölüm ve gider adları tarayıcı sürümünün sözlüğünden (python/web/i18n-en.js), ayar dosyasının sabit adları
python/ayar_dili.py'den gelir; iki ekranda aynı ad görünür. Karşılığı olmayan Türkçe metin kalırsa üretim durur.
"""
import json
import re
import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
from bootstrap import dependencies  # noqa: E402

dependencies()
from openpyxl import load_workbook  # noqa: E402

import ayar_dili  # noqa: E402
import rapor_dili  # noqa: E402

TURKISH = re.compile(r"[çğışöüÇĞİŞÖÜ]")
_LEGACY = "Fallback for the old layout: not used when the position settings (actual_start, revenue_start, header_row) exist."
FILES = {
    "Ayarlar": "Settings", "Endeks": "Index", "Kontrol": "Control", "Dosya": "File", "Ekim": "October", "Eylül": "September",
    "Aciklama_Ornek_Direktorluk_Birlesik": "Explanations_Directorate_Merged", "Aciklama_Ornek_Mudurluk": "Explanations_Division",
    "10_Yorum_Beklenen_Senaryo": "10_Comments_Expected_Scenario", "Onceki": "Previous", "Mudurluk": "Division",
    "Butce Takip": "Budget Tracking",
}
FOLDERS = {"maliyet": "costs", "aciklama": "explanations", "onceki_yorumlar": "previous_comments", "ikinci_sirket": "second_company"}
TEXTS = {
    "Her maliyet sayfası için bir satır ekleyin.": "Add one row for each cost sheet.",
    "Başlangıç ve bitiş indeksleri aralığa dahildir.": "The first and last index are included.",
    "Rapor dışında bırakılacak sayfaları listeleyin.": "List the sheets to leave out of the report.",
    "Kaynak yerleşimi değiştiğinde Değer sütununu düzenleyin.": "Edit the Value column when the source layout changes.",
    "Aynı rapor indeksine bağlanan kaynak giderler toplanır.": "Source costs with the same report index are added together.",
    "Ayar dosyasına göre maliyet klasörü": "Cost folder, relative to this settings file",
    "Kontrol Excel dosyası": "Control Excel file", "Endeks Excel dosyası": "Index Excel file",
    "Eski düzen yedeği: konumlu ayarlar (tarih_baslangici, ciro_baslangici, baslik_satiri) varken kullanılmaz.": _LEGACY,
    "gider_kalem_sayisi yoksa kalem sayısı buradan bulunur; aksi hâlde eski düzen yedeği.":
    "The number of cost lines is found from here when cost_line_count is missing; otherwise a fallback for the old layout.",
    "Tutar farkı toleransı (TL)": "Tolerance for amount differences (TL)",
    "Ortak ay sütunlarında işlem adedi": "Transactions, in the same month columns",
    "İkinci tablo. Bölüm başlığı C sütununda": "Second table. The department heading is in column C",
    "Yıl ve ay başlıkları ile gerçekleşen veriler": "Actual data with year and month headings",
    "Yıl ve ay başlıkları ile bütçe verileri": "Budget data with year and month headings",
    "Üst satır ay, alt satır ciro": "Months in the upper row, revenue in the lower row",
    "Başlangıç hücresi. Yeni aylar otomatik okunur.": "Start cell. New months are read automatically.",
    "Gerçekleşen tarih başlangıcı": "First date of the actuals",
    "Bütçe etiketi, aylar hemen altında": "Budget label, with the months right below",
    "İlk gider satırından itibaren": "Counted from the first cost row",
    "Tarih başlığı, ciro hemen altında": "Date heading, with revenue right below",
    "Sağa doğru kapanış yılı aranır": "The closing year is searched to the right",
    "Önemli sapma TL eşiği: |gerçekleşen − bütçe| bu tutara eşit/üstündeyse":
    "Material variance threshold in TL: |actual − budget| at or above this amount",
    "Önemli sapma oran eşiği (0,10 = %10). Tutar VE oran birlikte aşılmalı":
    "Material variance rate (0.10 = 10%). Amount AND rate must both be exceeded",
    "Yönetici özetinde gösterilecek en büyük aleyhte/lehte kalem sayısı":
    "Number of largest unfavourable/favourable lines shown in the executive summary",
    "Girdi arşivinde tutulacak son çalışma sayısı (0 = sınırsız)": "Number of runs kept in the input archive (0 = unlimited)",
    "Opex Toplamı": "Opex Total", "Bölüm Gider Endeksi": "Department Cost Index", "İşlem Adedi": "Transactions",
    "İlk tablo — kullanılmaz": "First table — not used", "Özet": "Summary",
    "Eylül 2026 / 2025": "September 2026 / 2025", "Ekim 2026 / 2025": "October 2026 / 2025", "Ocak 2026 bazlı": "January 2026 based",
    "Sentetik maliyet örneği": "Synthetic cost sample", "Ortak sayfa; rapora alınmaz": "Shared sheet; not in the report",
    "Gider / Gösterge": "Cost / driver", "Ücret": "Salary", "Prim": "Bonus",
    "Personel 1": "Headcount 1", "Personel 2": "Headcount 2", "Personel 3": "Headcount 3", "Personel 4": "Headcount 4",
    "Bütçe takip dosyası · sentetik veri": "Budget tracking file · synthetic data",
    "Gebze Depo": "Leeds Warehouse", "Esenyurt Depo": "Bristol Warehouse", "Ankara Depo": "Glasgow Warehouse",
    "İzmir Depo": "Cardiff Warehouse", "Nakliye": "Haulage", "Genel Merkez": "Head Office",
    "Maaşlar": "Salaries", "SGK İşveren Payı": "Employer social security", "Forklift Kirası": "Forklift rental", "Toplam": "Total",
    "Aylık ciro": "Monthly revenue", "Ciro (TL)": "Revenue (TL)",
    "Sentetik açıklama kontrolü": "Synthetic explanation check",
    "10 Yorum Senaryosu": "10 Comment Scenario",
    "SENTETİK KABUL TESTİ | 10 yorum: 2 aynen, 8 düzenlenerek onaylanır":
    "SYNTHETIC ACCEPTANCE TEST | 10 comments: 2 approved as they are, 8 approved after editing",
    "Önce iki Eylül dosyasını getirin. 2 satırı seçip onaylayın; kalan 8 satırın bu dönem taslağını aşağıdaki metne göre tek "
    "tabloda düzenleyin ve topluca onaylayın.":
    "Bring in the two September files first. Select and approve 2 rows; edit this period's draft of the other 8 rows in one "
    "table as in the text below and approve them together.",
    "Bu dönem beklenen metin": "Expected text this period", "Aynen onayla": "Approve as is", "Düzenle ve onayla": "Edit and approve",
    "Önceki yorum": "Previous comment", "İşlem": "Action", "Alt gider": "Cost line",
    "2026 Ocak–Eylül Gerçekleşen TL": "2026 January–September Actual TL", "2026 Ocak–Eylül Bütçe TL": "2026 January–September Budget TL",
    "Bütçe − gerçekleşen TL": "Budget − actual TL", "Bütçe aşım oranı %": "Budget overrun %",
    "Birleşik bölüm açıklaması": "Merged department explanation", "Alt gider kalemi": "Cost line",
    "Kaynak kapanışı: 2026-09 · Seçili aylar: Ocak–Eylül · Bu dosyada 5 örnek açıklama vardır. Ana programda Ekim kapanışında "
    "yükleyin.":
    "Source close: 2026-09 · Selected months: January–September · This file has 5 sample explanations. Load it in the main "
    "program at the October close.",
}
PATTERNS = (
    (r"Sentetik örnek: (.+) ücret gideri sapması incelenecek\.", "Synthetic sample: the wage variance of {0} will be reviewed."),
    (r"Sentetik örnek: (.+) hizmet gideri tutarı teyit edilecek\.", "Synthetic sample: the services cost of {0} will be confirmed."),
    (r"SENTETİK TEST: (.+) / (.+) için önceki dönem değerlendirmesi\.", "SYNTHETIC TEST: previous period assessment for {0} / {1}."),
    (r"SENTETİK TEST: (.+) / (.+) için Ekim ayı açıklaması güncellendi\.",
     "SYNTHETIC TEST: the October explanation for {0} / {1} was updated."),
    (r"SENTETİK TEST \| Eylül 2026 açıklamalı müdürlük raporu · (.+)",
     "SYNTHETIC TEST | September 2026 division report with explanations · {0}"),
)


def web_dictionary():
    source = (ROOT / "python" / "web" / "i18n-en.js").read_text(encoding="utf-8")
    pair = r'^\s*("(?:[^"\\]|\\.)*"):\s*("(?:[^"\\]|\\.)*"),?\s*$'
    return {json.loads(a): json.loads(b) for a, b in re.findall(pair, source, re.M)}


NAMES = web_dictionary()


def name(text):
    """Dosya ya da klasör adı."""
    if text in FOLDERS:
        return FOLDERS[text]
    for a, b in sorted(FILES.items(), key=lambda kv: -len(kv[0])):
        text = text.replace(a, b)
    return text


def translate(text, settings=False):
    if not isinstance(text, str) or text.startswith(("=", "aylar:")):
        return text
    if settings:
        fixed = ayar_dili.to_english(text)
        if fixed != text:
            return fixed
    if text in TEXTS:
        return TEXTS[text]
    if text in NAMES:
        return NAMES[text]
    if text.endswith(".xlsx"):
        return name(text)
    if text == "maliyet":
        return "costs"
    if "\n" in text or " · Eski düzen" in text:
        mark = "\n" if "\n" in text else " · "
        return mark.join(translate(p, settings) for p in text.split(mark))
    for pattern, english in PATTERNS:
        m = re.fullmatch(pattern, text)
        if m:
            return english.format(*(translate(g) for g in m.groups()))
    if ": " in text:
        head, tail = text.split(": ", 1)
        if head in NAMES:
            return NAMES[head] + ": " + translate(tail)
    return rapor_dili.tr(text)


def convert(source, target):
    book = load_workbook(source)
    settings = source.name == "Ayarlar.xlsx"
    internal = rapor_dili.INTERNAL in book.sheetnames
    for ws in book.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str) or cell.value.startswith("="):
                    continue
                # Kimlik sayfasının ilk satırı ve raporun sabit etiketleri rapor_dili ile çevrilir.
                if ws.title == rapor_dili.INTERNAL and cell.row == 1 or internal and cell.value in rapor_dili.LABELS:
                    continue
                cell.value = translate(cell.value, settings)
    if internal:
        rapor_dili.to_english(book)
        book[rapor_dili.INTERNAL].sheet_state = "veryHidden"  # makine içindir, adı ve ilk satırı Türkçe kalır
    else:
        for ws in book.worksheets:
            ws.title = translate(ws.title, settings)
    left = [(ws.title, c.coordinate, c.value) for ws in book.worksheets if ws.title != rapor_dili.INTERNAL
            for row in ws.iter_rows() for c in row if isinstance(c.value, str) and TURKISH.search(c.value)]
    if left:
        raise SystemExit(f"{source.name}: Türkçe kaldı: {left[:5]}")
    target.parent.mkdir(parents=True, exist_ok=True)
    book.save(target)


def build(source, target):
    for path in sorted(source.rglob("*.xlsx")):
        rel = path.relative_to(source)
        convert(path, target.joinpath(*[name(p) for p in rel.parts]))


def contents(folder):
    out = {}
    for path in sorted(folder.rglob("*.xlsx")):
        book = load_workbook(path)
        out[path.relative_to(folder).as_posix()] = [
            (ws.title, [[c.value for c in row] for row in ws.iter_rows()]) for ws in book.worksheets]
    return out


def main():
    check = sys.argv[1:] == ["kontrol"]
    for part in ("python", "makro"):
        source, target = ROOT / part / "ornek", ROOT / part / "ornek_en"
        with TemporaryDirectory() as tmp:
            build(source, Path(tmp) / "en")
            if check:
                if contents(Path(tmp) / "en") != contents(target):
                    raise SystemExit(f"{target.relative_to(ROOT)} güncel değil: python tools/ornek_en.py")
            else:
                shutil.rmtree(target, ignore_errors=True)
                shutil.copytree(Path(tmp) / "en", target)
        print(target.relative_to(ROOT), "güncel" if check else "yazıldı")


if __name__ == "__main__":
    main()
