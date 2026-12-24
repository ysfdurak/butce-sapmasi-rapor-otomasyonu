"""Power Query şablonunun İngilizcesi: python tools/pq_sablon.py --dil en

Şablon Türkçe üretilir, sonra burada çevrilir (python/rapor_dili.py ile aynı yol: sayfa adı değişince formül, veri
doğrulama, koşullu biçim ve grafik başvuruları da yeni adla yazılır).

Hiçbir sayfa Türkçe kalmaz: sorgunun yüklediği tabloların sütunları, satır türleri, onay durumları ve gizli yardımcı
sayfaların anahtarları da çevrilir. İngilizce şablon İngilizce sorgularla (Budget_Data.pq, Budget_Explanations.pq) çalışır;
iki taraf da aynı sözlükten gelir (tools/pq_sozluk.py). Yalnız defter adları (Kullanici, Rapor_Donemi…) koddur, kalır.
Doğrulama: örnek veriyle TR ve EN şablon LibreOffice'te yeniden hesaplanır, sonuçlar karşılaştırılır
(tools/pq_dil.py --dogrula).
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
import rapor_dili  # noqa: E402

sys.path.insert(0, str(ROOT / "tools"))
import pq_sozluk  # noqa: E402

try:
    import openpyxl  # noqa: F401
except ImportError:  # tek başına çalıştırıldığında paketteki wheels'ten yükle (CI'da pip kurulumu yok)
    from bootstrap import dependencies
    dependencies()

SHEETS = {
    **rapor_dili.SHEETS,
    "Veri": "Data",
    "Açıklamalar": "Explanations",
    "Açıklama Onayı": "Explanation Approval",
    "Kontrol Paneli": "Control Panel",
    "Kalem Ayrıntısı": "Line Detail",
    "Veri Kontrolü": "Data Check",
    "Revizyonlar": "Revisions",
    "Uyarılar": "Warnings",
    "Dağıtım": "Distribution",
}

LABELS = {
    "Bütçe sapması raporu · Kontrol Paneli": "Budget variance report · Control Panel",
    "Kaynak dosyalar değiştiğinde: Veri › Tümünü Yenile. Aşağıdaki seçimler (sarı hücreler) değişince tüm sayfalar "
    "yenileme gerekmeden anında güncellenir.":
    "When the source files change: Data › Refresh All. When the choices below (yellow cells) change, every sheet "
    "updates at once without a refresh.",
    "Müdürlük / bölüm / gider grubu açılır listeleri, tablolar ve grafikler":
    "Division / department / cost group drop-down lists, tables and charts",
    "Bütçe - Bölüm / Müdürlük / Direktörlük": "Budget - Department / Division / Directorate",
    "Revizyonlar · Uyarılar": "Revisions · Warnings",
    "Bölüm listesi": "Department list",
    "Dahil": "Included",
    "Sıra": "No",
    "Kaynak kapanış": "Source close",
    "Bütçeden en çok ayrılan kalemler": "Lines furthest from budget",
    "Rapor yılı": "Report year",
    "Boş = kapanış yılı. Önceki bir yıl seçilirse bütçe karşılaştırması yapılmaz.":
    "Empty = closing year. If an earlier year is chosen, there is no budget comparison.",
    "Kapsam": "Scope",
    "Tümü = direktörlük raporu; bir müdürlük seçilirse o müdürlüğün raporu.":
    "All = directorate report; choosing a division gives that division's report.",
    "Karşılaştırma bütçesi": "Comparison budget",
    "Güncel: kapanış dosyasındaki bütçe. İlk: yılın ilk kapanış dosyasındaki bütçe (revizyonlardan önce).":
    "Current: the budget in the closing file. Original: the budget in the year's first closing file (before revisions).",
    "Ay seçimi": "Month selection",
    "Yıl başından kapanışa": "Start of year to close",
    "Yalnız kapanış ayı": "Closing month only",
    "Elle seçim": "Manual selection",
    "Güncel bütçe": "Current budget",
    "İlk bütçe (yıl başı)": "Original budget (start of year)",
    "Elle seçimde aşağıdaki satırda ayların altına {n} yazın.": "For a manual selection, type {n} under the months in the row below.",
    "Elle seçim ({n})": "Manual selection ({n})",
    "Uygulanan": "Applied",
    "Önemlilik tutarı (TL)": "Materiality amount (TL)",
    "Boş = Ayarlar.xlsx (Rapor › onemlilik_tutari) veya {n}.": "Empty = Settings.xlsx (Report › materiality_amount) or {n}.",
    "Önemlilik oranı": "Materiality rate",
    "Boş = Ayarlar.xlsx veya %{n}. Tutar VE oran birlikte aşılmalı.":
    "Empty = Settings.xlsx or {n}%. Amount AND rate must both be exceeded.",
    "Özet kalem sayısı": "Summary line count",
    "Yönetici Özeti'nde gösterilecek en büyük aleyhte/lehte kalem sayısı (en çok {n}).":
    "Number of largest unfavourable/favourable lines shown on the Executive Summary (at most {n}).",
    "Onaylayan (adınız)": "Approver (your name)",
    "Açıklama Onayı'nda yaptığınız işlemler bu adla kaydedilir.": "Your actions on Explanation Approval are recorded with this name.",
    "Veri satırı": "Data rows",
    "Açıklaması eksik önemli sapma": "Material variances without explanation",
    "Doğrulanamayan kontrol": "Unverified checks",
    "Seçim uyarısı": "Selection warning",
    "Son yenileme": "Last refresh",
    "Sayfalar": "Sheets",
    "Yönetici Özeti": "Executive Summary",
    "Toplamlar, yön, yıl sonu tahmini, kontrol durumu, en büyük önemli sapmalar":
    "Totals, direction, year-end forecast, check status, largest material variances",
    "Pano": "Dashboard",
    "Genel Özet": "General Summary",
    "Bölüm, müdürlük ve direktörlük toplamları; önceki yıl, bütçe, OPEX / ciro":
    "Department, division and directorate totals; previous year, budget, OPEX / revenue",
    "Giderler": "Expenses",
    "Gider grupları ve kalemleri × bölümler; açıklamalar Açıklamalar sayfasından":
    "Cost groups and lines × departments; explanations from the Explanations sheet",
    "Birim Maliyet": "Unit Cost",
    "İşlem başına maliyet, endekslenmiş önceki yıl, reel iyileşme ve ağırlıklar":
    "Cost per transaction, indexed previous year, real improvement and weights",
    "Önemli Sapmalar": "Material Variances",
    "Eşiği aşan kalemler ve açıklama durumu": "Lines above the threshold and explanation status",
    "Yıl Sonu Tahmini": "Year-end Forecast",
    "Gerçekleşen + kalan bütçe ve aylık ortalama gidiş": "Actual + remaining budget and monthly average run rate",
    "Hacim ve Birim Maliyet": "Volume and Unit Cost",
    "Bütçe farkının hacim ve birim maliyet etkisine ayrıştırılması": "Budget difference split into volume and unit cost effects",
    "Veri Kontrolü": "Data Check",
    "Kontrol dosyasıyla dip toplam mutabakatı ve ciro": "Total reconciliation with the control file, and revenue",
    "Önceki kapanışa göre değişen tutarlar; okuma ve veri uyarıları": "Amounts changed since the previous close; read and data warnings",
    "Açıklama girişi: müdürlük dosyasında müdürlük, ana raporda finans yazar":
    "Explanation entry: the division writes in the division file, finance in the main report",
    "Müdürlüklerden dönen açıklamalar (Butce_Aciklama sorgusu), onay ve işlem geçmişi":
    "Explanations returned by divisions (Budget_Explanations query), approval and action history",
    "Dağıtım": "Distribution",
    "Müdürlük dosyalarını hazırlama listesi": "Checklist for preparing division files",
    "Girdi Kaydı": "Input Log",
    "Raporun okuduğu dosyalar, boyutları ve değiştirilme zamanları": "Files read by the report, their sizes and modified times",
    "Bütçe Sürümleri": "Budget Versions",
    "İlk bütçe (yıl başı), güncel bütçe ve gerçekleşen": "Original budget (start of year), current budget and actual",
    "Güncel bütçe, ay ay ve yıl toplamı": "Current budget, month by month and year total",
    "Bütçe Değişimi": "Budget Changes",
    "Önceki ay kapanış dosyasına göre bütçesi değişen satırlar ve kalemler":
    "Rows and lines whose budget changed since the previous month's closing file",
    "Aylık sapma trendi ve üst üste aleyhte giden kalemler": "Monthly variance trend and lines unfavourable in a row",
    "Butce_Veri sorgusunun yükleme yeri (A{n}). Elle bir şey yazmayın: tablonun yanındaki hücre formülleri kaydırır":
    "Load destination of the Budget_Data query (A{n}). Do not type here: cells next to the table shift the formulas",
    "Filtreleri B{n}:B{n} açılır listelerinden seçin. Kapsam ve aylar Kontrol Paneli'nden gelir. Eksik aylık tutarlar {n} "
    "sayılır; kesin toplamlar Genel Özet'tedir.":
    "Choose the filters from the drop-down lists in B{n}:B{n}. Scope and months come from the Control Panel. Missing "
    "monthly amounts count as {n}; exact totals are on the General Summary.",
    "Seçili ayların şirket cirosu": "Company revenue for the selected months",
    "Kırmızı: bütçe aşıldı · Yeşil: bütçe altında. Açıklamalar 'Açıklamalar' sayfasından gelir.":
    "Red: over budget · Green: under budget. Explanations come from the 'Explanations' sheet.",
    "Önceki yıl toplam gider (TL)": "Previous year total cost (TL)",
    "Önceki yıl işlem adedi": "Previous year transactions",
    "Önceki yıl birim maliyet (TL/işlem)": "Previous year unit cost (TL/transaction)",
    "Endekslenmiş önceki yıl BM (TL/işlem)": "Indexed previous-year UC (TL/transaction)",
    "Gerçekleşen Ocak–kapanış (TL)": "Actual January–close (TL)",
    "Bütçe Ocak–kapanış (TL)": "Budget January–close (TL)",
    "Gerçekleşen − bütçe Ocak–kapanış (TL)": "Actual − budget January–close (TL)",
    "Yıl sonu tahmini: aylık ortalama gidiş (TL)": "Year-end forecast: monthly average run rate (TL)",
    "Gerçekleşen gider (TL)": "Actual cost (TL)",
    "Bütçe gider (TL)": "Budget cost (TL)",
    "Kalem ayrıntısı": "Line detail",
    "Bir gider kalemi ve isterseniz bir bölüm seçin. Kapsam, rapor yılı ve aylar Kontrol Paneli'nden gelir. Hacim etkisi = "
    "(gerçekleşen adet − bütçe adet) × kalem bütçe birim maliyeti; birim maliyet etkisi = gerçekleşen − kalem bütçe birim "
    "maliyeti × gerçekleşen adet. İkisinin toplamı sapmadır.":
    "Choose a cost line and, if you like, a department. Scope, report year and months come from the Control Panel. "
    "Volume effect = (actual count − budget count) × line budget unit cost; unit cost effect = actual − line budget unit "
    "cost × actual count. The two add up to the variance.",
    '"Tümü" ya da kapsamdaki bir bölüm': '"All" or a department in scope',
    "Güncel: kapanış dosyasındaki bütçe. İlk: bölümün yıl içindeki ilk kapanış dosyasındaki bütçe. Gerçekleşenin kaynağı "
    "bölüm tablosundaki dosyadır (kapanış dosyası).":
    "Current: the budget in the closing file. Original: the budget in the department's first closing file of the year. "
    "The actual comes from the file in the department table (closing file).",
    "Sapma: gerçekleşen − bütçe (TL)": "Variance: actual − budget (TL)",
    "Sapma %": "Variance %",
    "Köprü farkı (TL)": "Bridge difference (TL)",
    "Kaynak dosya": "Source file",
    "Sapma (TL)": "Variance (TL)",
    "Gerçekleşen adet": "Actual count",
    "Bütçe adet": "Budget count",
    "Kalem bütçe BM (TL/işlem)": "Line budget UC (TL/transaction)",
    "Rakamı oluşturan kaynak değerler (seçili bölüm, seçili aylar)": "Source values behind the figure (selected department, selected months)",
    "Kaynak dosyadaki hücre adresi Python sürümünde gösterilir; Power Query çıktısı dosya adını ve aylık değerleri taşır. "
    "Açıklama: Açıklamalar sayfası, aynı bölüm ve gider kodu.":
    "The cell address in the source file is shown in the Python version; the Power Query output carries the file name and "
    "monthly values. Explanation: Explanations sheet, same department and cost code.",
    "Ay boşsa bütçe verisi eksiktir; yıl toplamı yalnız {n} ay doluysa hesaplanır. Kapsam: Kontrol Paneli.":
    "An empty month means budget data is missing; the year total is calculated only when all {n} months are filled. "
    "Scope: Control Panel.",
    "Veri kontrolü: kaynak dip toplamı ↔ kontrol dosyası": "Data check: source total ↔ control file",
    "Önceki dosya → yeni dosya": "Previous file → new file",
    "Gerçekleşen (seçili aylar)": "Actual (selected months)",
    "Bütçe (seçili aylar)": "Budget (selected months)",
    "Dosya müdürlüğü": "File division",
    "Açıklama bekleyen önemli sapmalar": "Material variances awaiting explanation",
    "Güncel gerçekleşen": "Current actual",
    "Müdürlük dosyalarını hazırlama": "Preparing division files",
    "Müdürlük dosyası yalnız o müdürlüğün verisini içerir; diğer bölümlerin tutarları dosyaya girmez.":
    "A division file holds only that division's data; other departments' amounts are not in the file.",
    "{n}. Bu raporu Dosya › Farklı Kaydet ile aşağıdaki önerilen adla kaydedin.":
    "{n}. Save this report with File › Save As under the suggested name below.",
    "{n}. Yeni dosyada Veri › Sorgular ve Bağlantılar › Butce_Veri › sağ tık › Düzenle › Gelişmiş Düzenleyici.":
    "{n}. In the new file: Data › Queries & Connections › Budget_Data › right-click › Edit › Advanced Editor.",
    "{n}. MudurlukDosyasi satırına aşağıdaki değeri yazın › Bitti › Kapat ve Yükle. Kaydedip müdürlüğe gönderin.":
    "{n}. Type the value below in the DivisionFile line › Done › Close & Load. Save it and send it to the division.",
    "{n}. Müdürlük açıklamaları dosyadaki Açıklamalar sayfasına yazar ve dosyayı geri gönderir.":
    "{n}. The division writes the explanations on the file's Explanations sheet and sends the file back.",
    "{n}. Dönen dosyaları açıklama klasörüne koyun; ana raporda Tümünü Yenile › Açıklama Onayı sayfasında onaylayın.":
    "{n}. Put the returned files in the explanation folder; in the main report, Refresh All › approve on the Explanation Approval sheet.",
    "Önerilen dosya adı": "Suggested file name",
    "Sorgudaki satır": "Line in the query",
    "Bölüm sayısı": "Departments",
    "Her yenilemede güncellenir. Kaynak dosya sonradan değişirse boyut veya değiştirilme zamanı farklı olur; aylık raporu "
    "Farklı Kaydet ile saklamak, o ayın girdileriyle birlikte arşivlenmesini sağlar.":
    "Updated on every refresh. If a source file changes later, its size or modified time will differ; saving the monthly "
    "report with Save As archives it with that month's inputs.",
}

# Formüllerdeki ekranda görünen sabit metinler. Anahtar ya da sorgu değeri olanlar bilerek yok.
LITERALS = {
    "Direktörlük raporu": "Directorate report",
    "Müdürlük dosyası: ": "Division file: ",
    " (yalnız bu müdürlüğün verisi)": " (this division's data only)",
    "Veri yok: önce sorguyu yükleyin (Veri › Tümünü Yenile)": "No data: load the query first (Data › Refresh All)",
    "İlk bütçe (yıl başı)": "Original budget (start of year)",
    "Güncel bütçe": "Current budget",
    "Yıl başından kapanışa": "Start of year to close",
    "Yalnız kapanış ayı": "Closing month only",
    "Elle seçim": "Manual selection",
    "Açıklama gerekli": "Explanation required",
    "Doğrulandı": "Verified",
    "Rapor yılı kapanıştan sonra olamaz": "The report year cannot be after the close",
    "En az bir ay seçin (kapanış ayından sonraki aylar seçilemez)": "Choose at least one month (months after the closing month cannot be chosen)",
    "İlk bütçe okunamadı: bütçe sütunları boş": "Original budget could not be read: budget columns are empty",
    "Seçimler geçerli": "Selections are valid",
    " · hızlı mod (yalnız kapanış ve önceki ay; revizyon yalnız son ay)": " · fast mode (close and previous month only; revisions for the last month only)",
    "Veri yok": "No data",
    # Yönetici özeti: cümleler parça parça kurulur
    " · Kaynak kapanış ": " · source close ",
    " mn TL": "m TL",
    "mn TL)": "TL m)",
    "Geçen yıl aynı aylar ": "Same months last year ",
    " artış": " higher",
    " azalış": " lower",
    "Yıllık bütçe ": "Annual budget ",
    "Bütçenin ": "",
    "Yıllık bütçenin ": "",
    " üstünde": " over budget",
    " altında": " under budget",
    "Aylara göre gider (": "Cost by month (",
    "Bütçe farkı en büyük bölümler (": "Departments furthest from budget (",
    "Gider gruplarının bütçe farkı (": "Cost groups: difference from budget (",
    "Bütçe": "Budget",
    "Geçen yıl": "Last year",
    "Gider ": "Cost was ",
    ", bütçeyle aynı.": ", the same as the budget.",
    ", bütçenin ": ", ",
    "Bütçeyi en çok aşan bölüm ": "Furthest over budget: ",
    ", en çok altında kalan ": "; furthest under: ",
    "Bütçenin en çok altında kalan bölüm ": "Furthest under budget: ",
    "Kalan aylar bütçede kalırsa yıl ": "If the remaining months stay on budget the year closes at ",
    " ile kapanır; yıllık bütçenin ": ", ",
    " ay (": " months (",
    ") · Kaynak kapanış ": ") · Source close ",
    "Karşılaştırma bütçesi: ilk bütçe (yıl başı)": "Comparison budget: original budget (start of year)",
    "Bütçe yılı dışında": "Outside the budget year",
    "Aleyhte": "Unfavourable",
    "Lehte": "Favourable",
    "Bütçede": "On budget",
    " kontrol doğrulandı": " checks verified",
    "Uygulanmadı": "Not applied",
    " kalem (": " lines (",
    " aleyhte)": " unfavourable)",
    " TL ve ≥ %": " TL and ≥ %",
    "Karşılaştırma yok (Ocak kapanışı veya önceki ay dosyası yok)": "No comparison (January close or no previous-month file)",
    " kalemde değişti, yıllık toplam etki ": " lines changed, total annual effect ",
    " kalem (≥ ": " lines (≥ ",
    " ay, aylık ≥ ": " months, monthly ≥ ",
    "Yok": "None",
    "Önemlilik eşiğini aşan kalem yok": "No line is above the materiality threshold",
    "Direktörlük gider ağırlığı yalnız direktörlük raporunda hesaplanır.": "Directorate cost weight is calculated only in the directorate report.",
    "[Onay bekliyor]": "[Awaiting approval]",
    "[Onay bekliyor] ": "[Awaiting approval] ",
    "Onay bekliyor": "Awaiting approval",
    "Açıklandı": "Explained",
    " (tutar ve oran birlikte)": " (amount and rate together)",
    "Seçili yıl bütçe yılı değil; önemlilik kontrolü uygulanmadı.": "The selected year is not the budget year; the materiality check was not applied.",
    "Önemlilik eşiğini aşan sapma yok.": "No variance above the materiality threshold.",
    "Kapanış yılı ": "Closing year ",
    " için; Ocak–": "; January–",
    ". Seçili ay listesinden bağımsızdır.": ". Independent of the selected month list.",
    "Kalem bulunamadı": "Line not found",
    "Seçili yıl bütçe yılı değil: bütçe, sapma ve etkiler boş.": "The selected year is not the budget year: budget, variance and effects are empty.",
    "Seçili yıl bütçe yılı değil.": "The selected year is not the budget year.",
    "Bölüm bütçeleri · ": "Department budgets · ",
    "Müdürlük bütçeleri · ": "Division budgets · ",
    "Direktörlük bütçeleri · ": "Directorate budgets · ",
    " (kapanış ": " (close ",
    " dosyasındaki güncel bütçe)": " file, current budget)",
    "Bütçe değişimi: ": "Budget change: ",
    " kapanış dosyası (güncel − önceki)": " closing file (current − previous)",
    "Ocak kapanışında önceki ay farklı yılın bütçesidir; karşılaştırma yapılmaz.": "At the January close the previous month is another year's budget; no comparison is made.",
    "Önceki ay kapanış dosyası okunamadı (Girdi Kaydı).": "The previous month's closing file could not be read (Input Log).",
    "Bütçe değişmedi": "Budget unchanged",
    "Değişen kalem yok": "No changed lines",
    "Boş = Ayarlar (trend_aylik_esik) veya önemlilik tutarı / 12. Şu an: ": "Empty = Settings (trend_monthly_threshold) or materiality amount / 12. Now: ",
    "Boş = Ayarlar (trend_en_az_ay) veya 3. Şu an: ": "Empty = Settings (trend_min_months) or 3. Now: ",
    " ay; kapanış ayında biten seri sayılır.": " months; runs ending in the closing month count.",
    "Seçili yıl bütçe yılı değil; trend hesaplanmadı.": "The selected year is not the budget year; the trend was not calculated.",
    "Seri yok": "No runs",
    "Bölüm eşleşmedi": "Department not matched",
    "Birden fazla bölüm satırı eşleşti": "More than one department row matched",
    "Kaynak dip toplamı eksik": "Source total missing",
    "Kontrol tutarı veya ay bulunamadı": "Control amount or month not found",
    "Veri doğrulanamadı: tutar farklı": "Data not verified: amount differs",
    "Bu bölümde bu kod yok": "This code is not in this department",
    "Önemli sapma": "Material variance",
    "Bilgi": "Info",
    "Önceki kapanış (": "Previous close (",
    "Ay seçimi farklı (dosya: ": "Different month selection (file: ",
    "Bölüm/kod bu raporda yok": "Department/code not in this report",
    "Aktarıldı": "Carried over",
    "Güncel (önceki dönemden aktarıldı)": "Current (carried over from the previous period)",
    "Tutar değişti": "Amount changed",
    "Güncel": "Current",
    "Kapanış dosyası yok veya kaynak okunamadı": "No closing file or the source could not be read",
    "Seçilen dönem için endeks hesabı tamamlanamadı": "The index calculation could not be completed for the selected period",
    ": Birleşik bölüm kontrolü direktörlük raporunda yer alır": ": The merged department check is in the directorate report",
    " bütçesi bu kapanış dosyasında yok. Bütçe karşılaştırması boş bırakıldı.": " budget is not in this closing file. The budget comparison was left empty.",
    "Seçilen dönem için şirket cirosu eksik": "Company revenue missing for the selected period",
    "Tümü": "All",
    " TL": " TL",
    "Gider": "Cost",
    "MudurlukDosyasi = ": "DivisionFile = ",
    "Ardışık dosya eksik.*": "Consecutive file missing.*",
    "Yalnız bütçesi değişen satırlar. Önceki ay dosyası olmayan bölüm karşılaştırılmaz.":
        "Only rows whose budget changed. A department without a previous-month file is not compared.",
    "İlk bütçe: bölümün bu yıl okunan ilk kapanış dosyasındaki bütçe. Klasörde Ocak dosyası yoksa ilk bulunan ay alınır "
    "(Girdi Kaydı).":
        "Original budget: the budget in the department's first closing file read this year. If there is no January file in the "
        "folder, the first month found is used (Input Log).",
    "Onaylandı": pq_sozluk.STATUS["Onaylandı"],
    "Bekliyor": pq_sozluk.STATUS["Bekliyor"],
    "Hızlı": "Fast",
    **{k: v for (block, _), values in pq_sozluk.VALUES.items() if block in ("Duzen", "Satir") for k, v in values.items()},
}


NOTES = [
    ("Explanations", "O1", "Type the department and cost code, then the explanation in column D. The Expenses and Material Variances "
     "sheets of this file read it from here. Explanations written in a division file are collected by the Budget_Explanations "
     "query of the main report when the file is sent back. The hidden columns I–M fill in by themselves."),
    ("Explanations", "O3", "Material variances awaiting explanation"),
    ("Explanation Approval", "AC1", "The Budget_Explanations query loads into cell A1 of this sheet. You fill in the Status (yellow) and "
     "Approval note columns; Refresh All keeps them and adds each action to the history with your name from the Control Panel. The "
     "report shows only Approved explanations whose Check is Current (Waiting: [Awaiting approval]). Carry to this period: takes the "
     "previous close's explanation to this close as approved. Do not change the Saved status column."),
]

# Formülün metin olarak aradığı anahtarlar: "Gider|", "Ayar|tolerans", "Girdi|12", "Kapanis"
_KEY = re.compile(r"(\w+)(\|.*)?")


def _literal(text):
    if text in LITERALS:
        return LITERALS[text]
    if text in ("Dosya|",):
        return pq_sozluk.A_VALUES[text]
    m = _KEY.fullmatch(text)
    if m and m[1] in pq_sozluk.TABLES and (m[2] or m[1] in ("Kapanis", "Kimlik", "OncekiToplam")):
        return pq_sozluk.key(text)
    return pq_sozluk.COLUMNS.get(text, text) if text in ("Müdürlük", "Direktörlük", "Bölüm") else text


# Sayfa listesindeki adlar ve gizli sütun başlığı
EXACT = {**SHEETS, "kalem satırı": "line row"}


def _label(text):
    if not isinstance(text, str):
        return text
    if text in LABELS:
        return LABELS[text]
    key = re.sub(r"\d{4}-\d{2}(?:-\d{2})?|[-+−]?\d(?:[\d.,]*\d)?", "{n}", text)
    if key in LABELS:
        nums = iter(re.findall(r"\d{4}-\d{2}(?:-\d{2})?|[-+−]?\d(?:[\d.,]*\d)?", text))
        return re.sub(r"\{n\}", lambda m: next(nums), LABELS[key])
    if text in EXACT:
        return EXACT[text]
    if text in pq_sozluk.STATUS:
        return pq_sozluk.STATUS[text]
    return rapor_dili.tr(text)


def to_english(wb):
    renames = {ws.title: SHEETS[ws.title] for ws in wb.worksheets if ws.title in SHEETS}
    data = "Data"

    def cell_ok(ws):
        return ws.title != data  # sorgu tablosu: satırları pq_sozluk.table_to_english çevirir

    rapor_dili.apply(
        wb,
        renames,
        convert=_label,
        literal=_literal,
        cells=cell_ok,
    )
    rapor_dili.english_formats(wb)
    for row in wb[SHEETS["Yönetici Özeti"]].iter_rows():  # %0,25 yerine 0.25%
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("=") and '"%"&FIXED(' in cell.value:
                cell.value = re.sub(r'"%"&(FIXED\(ABS\(.+?\)\*100,\d\))', r'\1&"%"', cell.value)
    for sheet, columns in ((data, pq_sozluk.COLUMNS), ("Explanation Approval", pq_sozluk.A_COLUMNS)):
        for cell in wb[sheet][1]:
            if cell.value in columns:
                cell.value = columns[cell.value]
    # Tanımlı adların formülleri de sabit metin ve sayfa adı taşır (ButceAraligi: ilk/güncel bütçe seçimi).
    for name in wb.defined_names.values():
        name.attr_text = rapor_dili._literals(rapor_dili._rename_refs(name.attr_text, renames), _literal)
    # Ayarlar'daki varsayılan bütçe: sorgu "Original budget" / "Current budget" yazar (Türkçede "İlk" ile başlar).
    choice = wb["Control Panel"]["C7"]
    assert '="i"' in choice.value and '="İ"' in choice.value, choice.value
    choice.value = choice.value.replace('="i"', '="O"').replace('="İ"', '="O"')
    # Uzun açıklama notları ve ekranda görünen ay adları
    for sheet, address, text in NOTES:
        wb[sheet][address] = text
    for cell in wb["_H"][19]:
        if cell.value in rapor_dili.MONTHS:
            cell.value = rapor_dili.MONTHS[cell.value]
    return wb


SCENARIOS = [
    # (Türkçe seçimler, İngilizce seçimler): Kontrol Paneli hücresi → değer
    ("varsayılan", {}, {}),
    ("ilk bütçe · bir müdürlük · kapanış ayı",
     {"C7": "İlk bütçe (yıl başı)", "C6": "Depolama", "C8": "Yalnız kapanış ayı"},
     {"C7": "Original budget (start of year)", "C6": "Storage", "C8": "Closing month only"}),
]


# Dile göre doğal olarak değişenler: endeks satırlarının Data'daki sırası (ada göre sıralı) ve girdi dosyalarının boyutu.
LANGUAGE_DEPENDENT = re.compile(r"(?:_Bolum![UV]|Girdi Kaydı!D)\d+$")


def verify(tr_path, en_path):
    """Aynı örnek verinin Türkçe ve İngilizce şablonunu LibreOffice'te hesaplar; her formülün sonucunu karşılaştırır.

    Sayılar aynı olmalı, metin olan yerde metin, boş olan yerde boş çıkmalı ve İngilizce kitapta Türkçe metin kalmamalı.
    Seçimler de denenir: listedeki bir seçenek çevrilip formüldeki karşılığı çevrilmezse seçim etkisiz kalır (23 Aralık 2026:
    İngilizce şablonda "Original budget" seçimi tanımlı ad çevrilmediği için güncel bütçeyi gösteriyordu).
    """
    import subprocess
    import tempfile

    from openpyxl import load_workbook

    sys.path.insert(0, str(ROOT / "python" / "tests"))
    from test_ingilizce import leftovers

    differences, checked, totals = [], 0, []
    source = load_workbook(tr_path)
    formulas = [(ws.title, c.coordinate) for ws in source.worksheets for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("=")]
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        for i, (_, tr, en) in enumerate(SCENARIOS):
            for name, path, panel, picks in (("TR", tr_path, "Kontrol Paneli", tr), ("EN", en_path, "Control Panel", en)):
                book = load_workbook(path)
                for address, value in picks.items():
                    book[panel][address] = value
                book.save(tmp / f"{name}{i}.xlsx")
        subprocess.run(
            ["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(tmp / "out"),
             *map(str, sorted(tmp.glob("*.xlsx")))],
            check=True, capture_output=True, timeout=900,
        )
        for i, (scenario, _, _) in enumerate(SCENARIOS):
            a, b = (load_workbook(tmp / "out" / f"{n}{i}.xlsx", data_only=True) for n in ("TR", "EN"))
            for sheet, address in formulas:
                if LANGUAGE_DEPENDENT.match(f"{sheet}!{address}"):
                    continue
                checked += 1
                va, vb = a[sheet][address].value, b[SHEETS.get(sheet, sheet)][address].value
                if isinstance(va, (int, float)) and isinstance(vb, (int, float)):
                    same = abs(va - vb) <= 1e-6 * max(1, abs(va))
                else:
                    same = type(va) is type(vb) and (va in (None, "")) == (vb in (None, "")) and (va == vb or not str(vb).startswith("#"))
                if not same:
                    differences.append((scenario, sheet, address, va, vb))
            totals.append([a["Genel Özet"].cell(2, c).value for c in range(3, 9)])
            differences += [(scenario, "Türkçe kaldı", where, text) for where, text in leftovers(b)]
    if totals[0] == totals[1]:
        differences.append(("seçimler", "Genel Özet", "ikinci satır", "seçim sonucu değiştirmedi", totals[0]))
    return checked, differences


if __name__ == "__main__":
    if "--dogrula" in sys.argv:
        tr_path, en_path = Path(sys.argv[2]), Path(sys.argv[3])
        checked, diff = verify(tr_path, en_path)
        for d in diff[:60]:
            print("FARK", *d)
        print(f"{checked} formül karşılaştırıldı; {len(diff)} fark.")
        sys.exit(1 if diff else 0)
