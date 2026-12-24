"""Excel raporlarının dili.

Raporlar her zaman Türkçe üretilir ve uygulamanın kendi kontrolleri (açıklama yazma, doğrulama) Türkçe adlarla
çalışır. İngilizce istenirse yayından hemen önce ``to_english(book)`` çağrılır:

* görünür sayfa adları ve sözlükteki etiketler (başlıklar, notlar, açılır liste ve formül içindeki sabit metinler)
  çevrilir; sayfa adı değişince formüller, veri doğrulama, koşullu biçim, tanımlı adlar ve grafik başvuruları da
  yeni adla yazılır;
* kaynak dosyalardan gelen adlar (bölüm, müdürlük, gider kalemi) ve kullanıcının açıklamaları çevrilmez: rapor
  okunurken bunlar kaynakla birebir karşılaştırılır;
* gizli ``_Rapor Kimliği`` sayfasına ``dil=en`` yazılır.

Uygulama bir raporu geri okurken (açıklama yükleme, önceki ay yorumları, açıklama birleştirme) ``to_turkish(book)``
ile bellekte Türkçe adlara döndürür; böylece okuyan kodun tek bir dili bilmesi yeter.
"""

from __future__ import annotations

import re

LANG_CELL = "J1"  # _Rapor Kimliği: imza satırının uzağında, okuyucuların baktığı sütunların dışında
INTERNAL = "_Rapor Kimliği"

MONTHS = {
    "Ocak": "January", "Şubat": "February", "Mart": "March", "Nisan": "April", "Mayıs": "May", "Haziran": "June",
    "Temmuz": "July", "Ağustos": "August", "Eylül": "September", "Ekim": "October", "Kasım": "November",
    "Aralık": "December",
    "Oca": "Jan", "Şub": "Feb", "Mar": "Mar", "Nis": "Apr", "May": "May", "Haz": "Jun", "Tem": "Jul",
    "Ağu": "Aug", "Eyl": "Sep", "Eki": "Oct", "Kas": "Nov", "Ara": "Dec",
}

# Sayfa adları (en çok 31 karakter)
SHEETS = {
    "Yönetici Özeti": "Executive Summary",
    "Pano": "Dashboard",
    "Genel Özet": "General Summary",
    "Giderler": "Expenses",
    "Gider Seçim Paneli": "Cost Selection Panel",
    "Birim Maliyet": "Unit Cost",
    "Önemli Sapmalar": "Material Variances",
    "Yıl Sonu Tahmini": "Year-end Forecast",
    "Hacim ve Birim Maliyet": "Volume and Unit Cost",
    "Bütçe Sürümleri": "Budget Versions",
    "Bütçe - Bölüm": "Budget - Department",
    "Bütçe - Müdürlük": "Budget - Division",
    "Bütçe - Direktörlük": "Budget - Directorate",
    "Bütçe Değişimi": "Budget Changes",
    "Trend": "Trend",
    "Girdi Kaydı": "Input Log",
    "Kontrol ve Revizyon": "Checks and Revisions",
    "Alt Gider Açıklamaları": "Cost Line Explanations",
    "Açıklama Durumu": "Explanation Status",
    "Kalem Ayrıntısı": "Line Detail",  # yalnız makro raporunda
}

# Etiketler. Anahtar rapordaki Türkçe metindir; {n} sayı, {m} ay adı ya da ay listesi yerine geçer.
LABELS = {
    "Gerçekleşen TL": "Actual TL",
    "Bütçe TL": "Budget TL",
    "Bütçe − Gerçekleşen TL": "Budget − actual TL",
    "Sapma %": "Variance %",
    "Yönetici özeti": "Executive summary",
    "{m}–{m} {n}": "{m}–{m} {n}",
    "{m} {n}": "{m} {n}",
    "Kaynak kapanış {n}": "source close {n}",
    "Gerçekleşen gider": "Actual cost",
    "Bütçeye göre fark": "Difference from budget",
    "Yıl sonu tahmini": "Year-end forecast",
    "Geçen yıl aynı aylar": "Same months last year",
    "Geçen yıla göre fark": "Difference from last year",
    "%{n} artış": "up {n}%",
    "%{n} azalış": "down {n}%",
    "Bütçenin %{n} üstünde": "{n}% over budget",
    "Bütçenin %{n} altında": "{n}% under budget",
    "Aylara göre gider (mn TL)": "Cost by month (TL m)",
    "Aylara göre gider (TL)": "Cost by month (TL)",
    "Bütçe farkı en büyük bölümler (mn TL)": "Departments furthest from budget (TL m)",
    "Bütçe farkı en büyük bölümler (TL)": "Departments furthest from budget (TL)",
    "Gider gruplarının bütçe farkı (mn TL)": "Cost groups: difference from budget (TL m)",
    "Gider gruplarının bütçe farkı (TL)": "Cost groups: difference from budget (TL)",
    "Ad": "Name",
    "Yazan": "Written by",
    "Tarih": "Date",
    "Bütçenin üstünde": "Over budget",
    "Bütçenin altında": "Under budget",
    "Geçen yıl": "Last year",
    "Kod": "Code",
    "Fark (TL)": "Difference (TL)",
    "Bütçeyi en çok aşan kalemler": "Lines furthest over budget",
    "Bütçenin en çok altında kalan kalemler": "Lines furthest under budget",
    "Göstergeler (tam tutar)": "All indicators (full amounts)",
    "{m} {n} · Kaynak kapanış {n}": "{m} {n} · Source close {n}",
    "Gösterge": "Indicator",
    "Değer": "Value",
    "Gerçekleşen (TL)": "Actual (TL)",
    "Bütçe (TL)": "Budget (TL)",
    "Gerçekleşen − bütçe (TL)": "Actual − budget (TL)",
    "Sapma oranı (%)": "Variance rate (%)",
    "Yön": "Direction",
    "Aleyhte": "Unfavourable",
    "Lehte": "Favourable",
    "Bütçede": "On budget",
    "Yıl sonu tahmini: gerçekleşen + kalan bütçe (TL)": "Year-end forecast: actual + remaining budget (TL)",
    "Yıllık bütçe (TL)": "Annual budget (TL)",
    "Tahmin − yıllık bütçe (TL)": "Forecast − annual budget (TL)",
    "Veri kontrolü": "Data check",
    "{n} / {n} kontrol doğrulandı": "{n} / {n} checks verified",
    "Uyarı sayısı": "Warnings",
    "Önemli sapma": "Material variances",
    "{n} kalem ({n} aleyhte)": "{n} lines ({n} unfavourable)",
    "Önemlilik eşiği": "Materiality threshold",
    "≥ {n} TL ve ≥ %{n}": "≥ TL {n} and ≥ {n}%",
    "Bütçe değişimi (önceki aya göre)": "Budget change (vs previous month)",
    "{n} kalemde değişti, yıllık toplam etki {n} TL": "changed in {n} lines, total annual effect TL {n}",
    "Üst üste aleyhte giden kalem": "Lines unfavourable in a row",
    "{n} kalem (≥ {n} ay, aylık ≥ {n} TL)": "{n} lines (≥ {n} months, ≥ TL {n} per month)",
    "En büyük aleyhte önemli sapmalar": "Largest unfavourable material variances",
    "En büyük lehte önemli sapmalar": "Largest favourable material variances",
    "Müdürlük": "Division",
    "Bölüm": "Department",
    "Gider kodu": "Cost code",
    "Gider kalemi": "Cost line",
    "Sapma (%)": "Variance (%)",
    "Yok": "None",
    "Önemlilik eşiğini aşan kalem yok": "No line is above the materiality threshold",
    "Bütçe yılı dışında": "Outside the budget year",
    "Filtreleri B{n}:B{n} hücrelerindeki açılır listelerden seçin; tablolar ve grafikler kendiliğinden güncellenir. "
    "Eksik aylık tutarlar {n} sayılır; kesin toplamlar Genel Özet sayfasındadır.":
    "Choose the filters from the drop-down lists in cells B{n}:B{n}; tables and charts update by themselves. "
    "Missing monthly amounts count as {n}; exact totals are on the General Summary sheet.",
    "Filtreleri B{n}:B{n} hücrelerindeki açılır listelerden seçin; tablolar ve grafikler kendiliğinden güncellenir. "
    "Eksik aylık tutar içeren toplamlar boş kalır.":
    "Choose the filters from the drop-down lists in cells B{n}:B{n}; tables and charts update by themselves. "
    "Totals that include a missing monthly amount stay empty.",
    "Filtre seçimleri eşleşmiyor; Müdürlük, Bölüm ve Gider grubunu kontrol edin.":
    "The filter selections do not match; check Division, Department and Cost group.",
    "Kapanış kaynağı eksik": "Closing source missing",
    "Bu bölümleri içeren toplamlar boş bırakıldı.": "Totals that include these departments are left empty.",
    "Eksik aylık gider tutarı": "Monthly cost amount missing",
    "Bu ayları içeren toplamlar boş bırakıldı.": "Totals that include these months are left empty.",
    "Veri yok": "No data",
    "Aylık gerçekleşen ve bütçe (mn TL)": "Monthly actual and budget (TL m)",
    "Gider grubu: bütçe farkı (TL)": "Cost groups: difference from budget (TL)",
    "Kapsam toplamı: aylık sapma (TL)": "Scope total: monthly variance (TL)",
    "Karşılaştırma bütçesi: ilk bütçe (yıl başı)": "Comparison budget: original budget (start of year)",
    "Tümü": "All",
    "Gider grubu": "Cost group",
    "Önceki yıl aynı aylar (TL)": "Previous year, same months (TL)",
    "Ay": "Month",
    "Önceki yıl (TL)": "Previous year (TL)",
    "{m} {n}": "{m} {n}",
    "{m}": "{m}",
    "Listeden seçin.": "Choose from the list.",
    "Bölüm / müdürlük / direktörlük": "Department / division / directorate",
    "Satır türü": "Row type",
    "Önceki yıl gerçekleşen (TL)": "Previous year actual (TL)",
    "Gerçekleşen − önceki yıl (TL)": "Actual − previous year (TL)",
    "Önceki yıla göre değişim (%)": "Change vs previous year (%)",
    "Bütçe karşılaştırması": "Budget comparison",
    "Bütçe − gerçekleşen (TL)": "Budget − actual (TL)",
    "Bütçe aşım oranı (%)": "Budget overrun rate (%)",
    "OPEX / şirket cirosu": "OPEX / company revenue",
    "Müdürlük toplamı": "Division total",
    "Direktörlük toplamı": "Directorate total",
    "Genel toplam": "Grand total",
    "Bölüm": "Department",
    "Giderler · {m} {n}": "Expenses · {m} {n}",
    "Ana ve alt giderler — TL": "Cost groups and lines — TL",
    "Alt giderleri açmak için soldaki + işaretini kullanın": "Use the + on the left to open the cost lines",
    "Bütçe aşıldı": "Over budget",
    "Bütçe altında": "Under budget",
    "Gider Seçim Paneli": "Cost Selection Panel",
    "Yıl, ay ve kapsam seçim panelini aç": "Open the year, month and scope selection panel",
    "İndeks": "Index",
    "Grup toplamı": "Group total",
    "TOPLAM": "TOTAL",
    "Tüm giderler": "All costs",
    "Gerçekleşen": "Actual",
    "Bütçe": "Budget",
    "Bütçe − gerçekleşen": "Budget − actual",
    "Açıklama": "Explanation",
    "Yıl": "Year",
    "Ay no": "Month no",
    "Dahil": "Included",
    "Ay seçenekleri": "Month options",
    "Seçili ay no": "Selected month no",
    "Yıl seçenekleri": "Year options",
    "Lokasyon": "Location",
    "Müdürlük seçenekleri": "Division options",
    "Bölüm seçenekleri": "Department options",
    "Lokasyon seçenekleri": "Location options",
    "Gider": "Cost",
    "Önceki yıl": "Previous year",
    "Gerçekleşen mevcut": "Actual available",
    "Önceki yıl mevcut": "Previous year available",
    "Bütçe mevcut": "Budget available",
    "Seçtiğin aylar gerçekleşen, bütçe ve önceki yıl için aynı şekilde toplanır.":
    "The months you choose are summed the same way for actual, budget and previous year.",
    "Bir veya daha fazla ay seç. Bir ayı kaldırmak için hücreyi Delete ile temizle.":
    "Choose one or more months. To remove a month, clear its cell with Delete.",
    "Aylar": "Months",
    # Makro raporunun seçim başlıkları ve Hacim sayfası sütunları (Windows Excel denemesinde Türkçe kaldı)
    "Aylar {n}": "Months {n}",
    "Aylar {n} Bütçe TL": "Months {n} Budget TL",
    "Aylar {n} Gerçekleşen TL": "Months {n} Actual TL",
    "Kaynak kapanış: {n}": "Source close: {n}",
    "Gösterge sırası": "Indicator order",
    "Kaynak Excel başlığı": "Source Excel heading",
    "Önce TL": "Before TL",
    "Sonra TL": "After TL",
    "Yeni kaynak": "New source",
    "Önceki kaynak": "Previous source",
    "Birim": "Unit",
    "Kaynak dosya": "Source file",
    "Pano": "Dashboard",
    "En az bir ay seçin.": "Choose at least one month.",
    "Kapsam seçimleri eşleşmiyor.": "The scope selections do not match.",
    "Seçilen aylardan en az biri kaynakta yok. Seçimi kontrol edin.":
    "At least one of the selected months is not in the source. Check the selection.",
    "Alt gider": "Cost line",
    "Toplam": "Total",
    "Açılır listeden bir değer seçin.": "Choose a value from the drop-down list.",
    "Geçersiz seçim": "Invalid choice",
    "Müdürlük / satır türü": "Division / row type",
    "Toplam gider (TL)": "Total cost (TL)",
    "İşlem adedi": "Transactions",
    "Birim maliyet (TL/işlem)": "Unit cost (TL/transaction)",
    "Endekslenmiş birim maliyet (TL/işlem)": "Indexed unit cost (TL/transaction)",
    "Birim maliyet iyileşmesi (%)": "Unit cost improvement (%)",
    "Dönem endeksi": "Period index",
    "Müdürlük gider ağırlığı": "Division cost weight",
    "Direktörlük gider ağırlığı": "Directorate cost weight",
    "Bütçe BM (TL/işlem)": "Budget UC (TL/transaction)",
    "Açıklama durumu": "Explanation status",
    "Müdürlük dosyalarında açıklanır": "Explained in the division files",
    "Açıklandı": "Explained",
    "Açıklama gerekli": "Explanation required",
    "Önemlilik eşiği: ≥ {n} TL ve ≥ %{n} (tutar ve oran birlikte). Açıklama gerekli hücreler müdürlük dosyalarının "
    "Giderler sayfasında turuncudur.":
    "Materiality threshold: ≥ TL {n} and ≥ {n}% (amount and rate together). Cells that need an explanation are "
    "orange on the Expenses sheet of the division files.",
    "Yeniden doğrulanmalı": "Must be confirmed again",
    "Açıklama yok": "No explanation",
    "Kapanış kaynağı eksik; önemlilik kontrolü yapılamadı.":
    "Closing source missing; materiality could not be checked.",
    "Önemlilik eşiğini aşan sapma yok.": "No variance above the materiality threshold.",
    "Gerçekleşen": "Actual",
    "Gerçekleşen − bütçe": "Actual − budget",
    "Yıllık bütçe": "Annual budget",
    "Yıl sonu tahmini": "Year-end forecast",
    "gerçekleşen + kalan bütçe (TL)": "actual + remaining budget (TL)",
    "aylık ortalama gidiş (TL)": "monthly average run rate (TL)",
    "Ortalama gidiş − yıllık bütçe (TL)": "Run rate − annual budget (TL)",
    "{m}–{m} {n} (TL)": "{m}–{m} {n} (TL)",
    "{m}–{m} {n}": "{m}–{m} {n}",
    "{n} (TL)": "{n} (TL)",
    "{m} {n} (TL)": "{m} {n} (TL)",
    "Gerçekleşen gider": "Actual cost",
    "Bütçe gider": "Budget cost",
    "Gerçekleşen işlem adedi": "Actual transactions",
    "Bütçe işlem adedi": "Budget transactions",
    "Gerçekleşen birim maliyet (TL/işlem)": "Actual unit cost (TL/transaction)",
    "Bütçe birim maliyet (TL/işlem)": "Budget unit cost (TL/transaction)",
    "Hacim etkisi (TL)": "Volume effect (TL)",
    "Birim maliyet etkisi (TL)": "Unit cost effect (TL)",
    "Hacim etkisi = (gerçekleşen adet − bütçe adet) × bütçe birim maliyeti. Birim maliyet etkisi = gerçekleşen gider "
    "− bütçe birim maliyeti × gerçekleşen adet. Toplamları gerçekleşen − bütçe farkını verir.":
    "Volume effect = (actual count − budget count) × budget unit cost. Unit cost effect = actual cost − budget unit "
    "cost × actual count. Together they give the actual − budget difference.",
    "Güncel bütçe (TL)": "Current budget (TL)",
    "İlk bütçe (TL)": "Original budget (TL)",
    "Güncel − ilk bütçe (TL)": "Current − original budget (TL)",
    "Gerçekleşen − güncel bütçe (TL)": "Actual − current budget (TL)",
    "Gerçekleşen − ilk bütçe (TL)": "Actual − original budget (TL)",
    "İlk bütçeye göre sapma (%)": "Variance vs original budget (%)",
    "İlk bütçe: bölümün bu yıl okunan ilk kapanış dosyasındaki bütçe. Klasörde Ocak dosyası yoksa ilk bulunan ay "
    "alınır (Girdi Kaydı).":
    "Original budget: the budget in the department's first closing file read this year. If there is no January "
    "file in the folder, the first month found is used (Input Log).",
    "Bölüm bütçeleri · {n} (kapanış {n} dosyasındaki güncel bütçe)":
    "Department budgets · {n} (current budget in the {n} closing file)",
    "Müdürlük bütçeleri · {n} (kapanış {n} dosyasındaki güncel bütçe)":
    "Division budgets · {n} (current budget in the {n} closing file)",
    "Direktörlük bütçeleri · {n} (kapanış {n} dosyasındaki güncel bütçe)":
    "Directorate budgets · {n} (current budget in the {n} closing file)",
    "Ay boşsa bütçe verisi eksiktir; yıl toplamı yalnız {n} ay doluysa hesaplanır.":
    "An empty month means budget data is missing; the year total is calculated only when all {n} months are filled.",
    "Yıl toplamı": "Year total",
    "İlk bütçe yıl toplamı": "Original budget year total",
    "Güncel − ilk (TL)": "Current − original (TL)",
    "Direktörlük": "Directorate",
    "Bütçe değişimi: {n} → {n} kapanış dosyası (güncel − önceki)":
    "Budget change: {n} → {n} closing file (current − previous)",
    "Yalnız bütçesi değişen satırlar. Önceki ay dosyası olmayan bölüm karşılaştırılmaz.":
    "Only rows whose budget changed. Departments without a previous-month file are not compared.",
    "Bütçesi değişen kalemler": "Lines with a changed budget",
    "Toplam değişim (TL)": "Total change (TL)",
    "Önceki ay dosyasındaki yıllık bütçe": "Annual budget in the previous month's file",
    "Kapanış dosyasındaki yıllık bütçe": "Annual budget in the closing file",
    "Değişen ay sayısı": "Number of changed months",
    "Önceki ay dosyasındaki yıllık bütçe (TL)": "Annual budget in the previous month's file (TL)",
    "Kapanış dosyasındaki yıllık bütçe (TL)": "Annual budget in the closing file (TL)",
    "Değişim (TL)": "Change (TL)",
    "Bütçe değişmedi": "Budget unchanged",
    "Değişen kalem yok": "No changed lines",
    "Aylık sapma trendi (gerçekleşen − karşılaştırma bütçesi)": "Monthly variance trend (actual − comparison budget)",
    "Aylık eşik (TL)": "Monthly threshold (TL)",
    "En az üst üste ay": "Minimum months in a row",
    "Kapsam toplamı": "Scope total",
    "Üst üste aleyhte giden kalemler": "Lines unfavourable in a row",
    "Üst üste aleyhte ay": "Unfavourable months in a row",
    "Toplam aleyhte ay": "Total unfavourable months",
    "Seri toplam sapma (TL)": "Run total variance (TL)",
    "Kapanış ayı sapması (TL)": "Closing month variance (TL)",
    "Seri yok": "No runs",
    "Raporun okuduğu dosyalar": "Files read by the report",
    "Kaynak dosya sonradan değişirse boyut veya değiştirilme zamanı farklı olur; aylık raporu ayrı saklamak, o ayın "
    "girdileriyle birlikte arşivlenmesini sağlar.":
    "If a source file changes later, its size or modified time will differ; keeping the monthly report separately "
    "archives it with that month's inputs.",
    "Tür": "Type",
    "Dosya": "File",
    "Dönem": "Period",
    "Boyut (KB)": "Size (KB)",
    "Değiştirilme zamanı": "Modified",
    "Durum": "Status",
    "Ayarlar": "Settings",
    "Okundu": "Read",
    "Maliyet": "Cost",
    "Ciro": "Revenue",
    "Endeks": "Index",
    "Kontrol": "Control",
    "Veri doğrulama ve değişiklik kayıtları": "Data checks and change records",
    "Kontrol bölümü": "Control department",
    "Alınan dip toplam TL": "Total read TL",
    "Kontrol TL": "Control TL",
    "Fark TL": "Difference TL",
    "Kaynak": "Source",
    "Kaynak bölümler": "Source departments",
    "Doğrulandı": "Verified",
    "Doğrulanamadı": "Not verified",
    "Revizyon geçmişi": "Revision history",
    "Kapanış": "Close",
    "Etkilenen ay": "Affected month",
    "Alt gider kalemi": "Cost line",
    "Eski TL": "Old TL",
    "Yeni TL": "New TL",
    "Önceki dosya": "Previous file",
    "Yeni dosya": "New file",
    "Uyarılar": "Warnings",
    "Uyarı": "Warning",
    "Ardışık dosya eksik. Bu kapanış için revizyon karşılaştırması yapılamadı.":
    "Consecutive file missing. No revision comparison was possible for this close.",
    "Kapanış dosyası yok veya kaynak okunamadı": "No closing file, or the source could not be read",
    "Tutar hücresi boş": "Amount cell empty",
    "Dip toplam satırı kalemlerin toplamından farklı": "The total row differs from the sum of its lines",
    "Fark TL: {n}": "Difference TL: {n}",
    "Adet negatif: {n}": "Negative count: {n}",
    "Gider var, işlem adedi {n}": "There is cost but transactions are {n}",
    "bölüm birim maliyet hesabına girmez": "the department is left out of the unit cost calculation",
    "Şirket cirosu boş": "Company revenue empty",
    "Şirket cirosu diğer aylardan {n} kattan fazla farklı": "Company revenue differs from the other months by more than {n} times",
    "Ciro TL: {n}": "Revenue TL: {n}",
    "Okunamadı": "Could not be read",
    "Ciro kontrolü": "Revenue check",
    "Gerçekleşen ciro": "Actual revenue",
    "Bütçe ciro": "Budget revenue",
    # Açıklama sayfaları
    "Ana gider": "Cost group",
    "Alt gider kodu": "Cost line code",
    "Bölüm açıklamaları": "Department explanations",
    "Birleşik bölüm açıklaması": "Combined department explanation",
    "Gider": "Cost",
    "Önceki kapanış": "Previous close",
    "Önceki ay seçimi": "Previous month selection",
    "Son işlem": "Last action",
    "İşlemi yapan": "By",
    "İşlem zamanı": "Time",
    "Kontrol bekliyor": "Awaiting review",
    "Onaylı / bu dönem": "Approved / this period",
}
# Tutarın yazılışına göre ("3.449,4 mn TL" / "812.500 TL") değişen özet cümleleri
for _a in ("{n} mn TL", "{n} TL"):
    LABELS[f"Gider {_a}."] = f"Cost was {_a}."
    LABELS[f"Gider {_a}, bütçeyle aynı."] = f"Cost was {_a}, the same as the budget."
    LABELS[f"Geçen yıl aynı aylar {_a}"] = f"Same months last year {_a}"
    LABELS[f"Yıllık bütçe {_a}"] = f"Annual budget {_a}"
    for _tr, _en in (("üstünde", "over"), ("altında", "under")):
        LABELS[f"Yıllık bütçenin {_a} {_tr}"] = f"{_a} {_en} the annual budget"
        for _b in ("{n} mn TL", "{n} TL"):
            LABELS[f"Gider {_a}, bütçenin {_b} (%{{n}}) {_tr}."] = f"Cost was {_a}, {_b} ({{n}}%) {_en} budget."
            LABELS[f"Gider {_a}, bütçenin {_b} {_tr}."] = f"Cost was {_a}, {_b} {_en} budget."
            LABELS[f"Kalan aylar bütçede kalırsa yıl {_a} ile kapanır; yıllık bütçenin {_b} {_tr}."] = (
                f"If the remaining months stay on budget the year closes at {_a}, {_b} {_en} the annual budget.")
# İçinde bölüm adı geçen cümleler: ad kaynaktan gelir, olduğu gibi kalır.
_NAMED = [
    (re.compile(r"Bütçeyi en çok aşan bölüm (.+) \(([^()]+ TL)\), en çok altında kalan (.+) \(([^()]+ TL)\)\."),
     "{0} is furthest over budget ({1}), {2} furthest under ({3})."),
    (re.compile(r"Bütçeyi en çok aşan bölüm (.+) \(([^()]+ TL)\)\."), "{0} is furthest over budget ({1})."),
    (re.compile(r"Bütçenin en çok altında kalan bölüm (.+) \(([^()]+ TL)\)\."), "{0} is furthest under budget ({1})."),
]
_SWAP = str.maketrans(",.", ".,")
SHEET_TR = {v: k for k, v in SHEETS.items()}
_MONTH_RE = "|".join(sorted(MONTHS, key=len, reverse=True))
# Dönem (2026-10, 2026-10-31) tek sayı sayılır; sonra işaretli/ayraçlı sayı
_NUM = r"\d{4}-\d{2}(?:-\d{2})?|[-+−]?\d(?:[\d.,]*\d)?"
_TOKEN = re.compile(rf"(?<![^\W\d_])((?:{_MONTH_RE})(?:, (?:{_MONTH_RE}))*)(?![^\W\d_])|{_NUM}")
# Okurken geri çevrilen etiketler: yalnız okuyan kodun aradığı başlıklar. Geri kalan İngilizce metin olduğu gibi
# kalır; tersine çevirmek, İngilizce adlı bir bölümü (ör. "Control") yanlışlıkla Türkçeye çevirebilirdi.
REVERSE = {"Explanation": "Açıklama"}
# Açıklama metninin başındaki durum işareti: iki yönde de çevrilir, kullanıcının yazdığı metne dokunulmaz.
TAGS = {
    "[Kontrol bekliyor — önceki dönemden]": "[Awaiting review — from the previous period]",
    "[Kontrol bekliyor — veri değişti]": "[Awaiting review — data changed]",
    "[Tutar değişti — yeniden doğrulayın]": "[Amount changed — confirm again]",
    "[Kontrol bekliyor": "[Awaiting review",
    "[Tutar değişti": "[Amount changed",
}
_MONTHSET = re.compile(r"(\] \d{4}-\d{2} \| )aylar:")
_MONTHSET_EN = re.compile(r"(\] \d{4}-\d{2} \| )months:")


def _tags(text, back=False):
    for a, b in TAGS.items():
        text = text.replace(b, a) if back else text.replace(a, b)
    return _MONTHSET_EN.sub(r"\1aylar:", text) if back else _MONTHSET.sub(r"\1months:", text)


def _template(text):
    tokens = []

    def take(m):
        if m.group(1):
            tokens.append(("m", ", ".join(MONTHS[x] for x in m.group(1).split(", "))))
            return "{m}"
        tokens.append(("n", m.group(0)))
        return "{n}"

    key = _TOKEN.sub(take, text)
    if not tokens or key not in LABELS:
        return None
    if " TL" in key or "%{n}" in key:  # özet cümleleri: 3.449,4 -> 3,449.4
        tokens = [(k, v.translate(_SWAP) if k == "n" and not re.fullmatch(r"\d{4}(-\d{2})?", v) else v) for k, v in tokens]
    left = {"m": [v for k, v in tokens if k == "m"], "n": [v for k, v in tokens if k == "n"]}
    return re.sub(r"\{([mn])\}", lambda m: left[m.group(1)].pop(0) if left[m.group(1)] else "", LABELS[key]).replace(" mn TL", "m TL")


def tr(text, depth=0):
    """Rapor etiketini İngilizceye çevirir; sözlükte yoksa (kaynak adı, kullanıcı metni) aynen döner."""
    if not isinstance(text, str) or not text.strip() or depth > 3:
        return text
    if any(tag in text for tag in TAGS):
        return _tags(text)
    if text in LABELS:
        return LABELS[text]
    if text in MONTHS:
        return MONTHS[text]
    if ".xls" in text or re.search(r"^[A-Za-z]:\\|^/|\\", text):
        return text  # dosya adı ya da yol
    found = _template(text)
    if found is not None:
        return found
    for pattern, english in _NAMED:
        m = pattern.fullmatch(text)
        if m:
            return english.format(*(g.translate(_SWAP) if g.endswith(" TL") else g for g in m.groups())).replace(" mn TL", "m TL")
    for sep in ("\n", " · ", " / "):
        if sep in text:
            parts = text.split(sep)
            out = [tr(p, depth + 1) for p in parts]
            return sep.join(out) if out != parts else text
    return text


def _quoted(name):
    return "'" + name.replace("'", "''") + "'"


def _rename_refs(formula, renames):
    """Formüldeki sayfa başvurularını yeni adlara çevirir: 'Eski Ad'!A1 ve EskiAd!A1."""
    for old, new in renames.items():
        formula = formula.replace(_quoted(old) + "!", _quoted(new) + "!")
        if re.fullmatch(r"[A-Za-z_][\w.]*", old):
            formula = re.sub(rf"(?<![\w'.]){re.escape(old)}!", _quoted(new) + "!", formula)
    return formula


def _literals(formula, convert):
    """Formüldeki "…" sabit metinlerini çevirir (ör. IF(...;"Aleyhte";"Lehte"))."""
    return re.sub(r'"((?:[^"]|"")*)"', lambda m: '"' + convert(m.group(1).replace('""', '"')).replace('"', '""') + '"', formula)


def _walk_chart(chart, fn_formula, fn_text):
    """Grafiğin başlığını ve seri başvurularını dolaşır."""
    def title(t):
        rich = getattr(getattr(t, "tx", None), "rich", None)
        for p in getattr(rich, "p", None) or []:
            for r in getattr(p, "r", None) or []:
                r.t = fn_text(r.t)
    if chart.title is not None:
        title(chart.title)
        linked = getattr(chart.title.tx, "strRef", None)
        if linked is not None:  # hücreden okunan başlık
            linked.f = fn_formula(linked.f)
            for point in linked.strCache.pt if linked.strCache is not None else []:
                point.v = fn_text(point.v)
    for axis in (getattr(chart, "x_axis", None), getattr(chart, "y_axis", None)):
        if axis is not None and axis.title is not None:
            title(axis.title)
    charts = [chart, *getattr(chart, "_charts", [])]
    for c in charts:
        for s in getattr(c, "series", []) or []:
            for ref in (getattr(s, "val", None), getattr(s, "cat", None), getattr(s, "xVal", None), getattr(s, "yVal", None)):
                for kind in ("numRef", "strRef"):
                    r = getattr(ref, kind, None) if ref is not None else None
                    if r is not None and r.f:
                        r.f = fn_formula(r.f)
            tx = getattr(s, "tx", None)
            if tx is not None and tx.strRef is not None and tx.strRef.f:
                tx.strRef.f = fn_formula(tx.strRef.f)
            if tx is not None and getattr(tx, "v", None):
                tx.v = fn_text(tx.v)


def apply(book, renames, convert, literal=None, cells=None):
    """Sayfa adlarını değiştirir ve metinleri çevirir.

    convert: sabit hücre metni ve veri doğrulama iletileri; literal: formül içindeki "…" metinleri (varsayılan convert);
    cells(ws): o sayfanın sabit hücreleri çevrilsin mi (varsayılan: kimlik sayfası dışında hepsi). Formüllerdeki sayfa
    başvuruları her sayfada yeni adla yazılır; kimlik sayfasına hiç dokunulmaz.
    """
    literal = literal or convert
    cells = cells or (lambda ws: True)
    for ws in book.worksheets:
        if ws.title in renames:
            ws.title = renames[ws.title]

    def formula(f):
        return _literals(_rename_refs(f, renames), literal)

    for ws in book.worksheets:
        if ws.title == INTERNAL:
            continue  # kimlik sayfası makine içindir (rapor türü, bölüm adları); VBA da okur
        own = cells(ws)
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if hasattr(v, "ref") and isinstance(getattr(v, "text", None), str):
                    v.text = formula(v.text)  # dizi formülü openpyxl'de nesnedir
                    continue
                if not isinstance(v, str):
                    continue
                if cell.data_type == "f" or v.startswith("="):
                    cell.value = formula(v)
                elif own:
                    new = convert(v)
                    if new != v:
                        cell.value = new
        for dv in ws.data_validations.dataValidation:
            if dv.formula1:
                if dv.type == "list" and dv.formula1.startswith('"'):
                    if own:
                        dv.formula1 = '"' + ",".join(convert(x) for x in dv.formula1.strip('"').split(",")) + '"'
                else:
                    dv.formula1 = formula(dv.formula1)
            if own:
                for attr in ("prompt", "promptTitle", "error", "errorTitle"):
                    if getattr(dv, attr, None):
                        setattr(dv, attr, convert(getattr(dv, attr)))
        for rng in ws.conditional_formatting:
            for rule in rng.rules:
                rule.formula = [formula(f) for f in (rule.formula or [])]
        for chart in getattr(ws, "_charts", []):
            _walk_chart(chart, formula, convert if own else (lambda t: t))
    for name in list(book.defined_names.values()):
        if name.attr_text:
            name.attr_text = _rename_refs(name.attr_text, renames)
    for ws in book.worksheets:
        for name in list(getattr(ws, "defined_names", {}).values()):
            if name.attr_text:
                name.attr_text = _rename_refs(name.attr_text, renames)


def language(book):
    if INTERNAL in book.sheetnames and book[INTERNAL][LANG_CELL].value == "dil=en":
        return "en"
    return "tr"


def english_formats(book):
    """Sayı biçimindeki "mn" kısaltması: hücrede ve grafik etiketinde "m" olur."""
    for ws in book.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.has_style and '" mn' in cell.number_format:
                    cell.number_format = cell.number_format.replace('" mn', '"m')
        for chart in ws._charts:
            for part in getattr(chart, "_charts", None) or [chart]:
                for series in part.series:
                    if series.dLbls is not None and '" mn' in (series.dLbls.numFmt or ""):
                        series.dLbls.numFmt = series.dLbls.numFmt.replace('" mn', '"m')


def to_english(book):
    """Türkçe üretilmiş raporu bellekte İngilizceye çevirir (kaydetmeden önce çağrılır)."""
    if language(book) == "en":
        return book
    renames = {ws.title: SHEETS[ws.title] for ws in book.worksheets if ws.title in SHEETS}
    apply(book, renames, tr)
    english_formats(book)
    if INTERNAL in book.sheetnames:
        book[INTERNAL][LANG_CELL] = "dil=en"
    return book


def to_turkish(book):
    """İngilizce raporu okumak için bellekte Türkçe adlara döndürür (sayfa adları ve sabit etiketler)."""
    if language(book) != "en":
        return book
    renames = {ws.title: SHEET_TR[ws.title] for ws in book.worksheets if ws.title in SHEET_TR}

    def back(text):
        return REVERSE.get(text) or (_tags(text, back=True) if "[A" in text else text)

    apply(book, renames, back)
    book[INTERNAL][LANG_CELL] = None
    return book
