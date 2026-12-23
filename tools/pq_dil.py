"""Power Query şablonunun İngilizcesi: python tools/pq_sablon.py --dil en

Şablon Türkçe üretilir, sonra burada çevrilir (python/rapor_dili.py ile aynı yol: sayfa adı değişince formül, veri
doğrulama, koşullu biçim ve grafik başvuruları da yeni adla yazılır).

Çevrilmeyenler, çünkü sorgular ve formüller bunları metniyle arar:
* "Veri", "Açıklamalar" ve "Açıklama Onayı" sayfalarının adı ve tablo başlıkları: Butce_Veri ve Butce_Aciklama sorguları
  bu adlarla yükler ve okur (müdürlükten dönen dosyadaki "Açıklamalar" sayfası dahil);
* gizli yardımcı sayfalar (_H, _Liste, _Bolum…): anahtar ve eşleştirme sütunları;
* onay durumları (Bekliyor, Onaylandı…) ve kapsam seçimi "Tümü": sorgu ve liste kaynakları Türkçedir;
* formül içindeki sabit metinler, yalnız aşağıdaki LITERALS listesinde olanlar dışında (anahtarlar "Girdi|1" gibi).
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

try:
    import openpyxl  # noqa: F401
except ImportError:  # tek başına çalıştırıldığında paketteki wheels'ten yükle (CI'da pip kurulumu yok)
    from bootstrap import dependencies
    dependencies()

KEEP_SHEETS = {"Veri", "Açıklamalar", "Açıklama Onayı"}
SHEETS = {
    **{k: v for k, v in rapor_dili.SHEETS.items() if k not in KEEP_SHEETS},
    "Kontrol Paneli": "Control Panel",
    "Kalem Ayrıntısı": "Line Detail",
    "Veri Kontrolü": "Data Check",
    "Revizyonlar": "Revisions",
    "Uyarılar": "Warnings",
    "Dağıtım": "Distribution",
}
PROTECT = {"Tümü", "Bekliyor", "Onaylandı", "Reddedildi", "Bu döneme aktar"}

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
    "Tümü (all) = directorate report; choosing a division gives that division's report.",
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
    "Boş = Ayarlar.xlsx (Rapor › onemlilik_tutari) veya {n}.": "Empty = Ayarlar.xlsx (Rapor › onemlilik_tutari) or {n}.",
    "Önemlilik oranı": "Materiality rate",
    "Boş = Ayarlar.xlsx veya %{n}. Tutar VE oran birlikte aşılmalı.":
    "Empty = Ayarlar.xlsx or {n}%. Amount AND rate must both be exceeded.",
    "Özet kalem sayısı": "Summary line count",
    "Yönetici Özeti'nde gösterilecek en büyük aleyhte/lehte kalem sayısı (en çok {n}).":
    "Number of largest unfavourable/favourable lines shown on the Executive Summary (at most {n}).",
    "Onaylayan (adınız)": "Approver (your name)",
    "Açıklama Onayı'nda yaptığınız işlemler bu adla kaydedilir.": "Your actions on Açıklama Onayı are recorded with this name.",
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
    "Cost groups and lines × departments; explanations from the Açıklamalar sheet",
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
    "Explanations returned by divisions (Butce_Aciklama query), approval and action history",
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
    "Load destination of the Butce_Veri query (A{n}). Do not type here: cells next to the table shift the formulas",
    "Filtreleri B{n}:B{n} açılır listelerinden seçin. Kapsam ve aylar Kontrol Paneli'nden gelir. Eksik aylık tutarlar {n} "
    "sayılır; kesin toplamlar Genel Özet'tedir.":
    "Choose the filters from the drop-down lists in B{n}:B{n}. Scope and months come from the Control Panel. Missing "
    "monthly amounts count as {n}; exact totals are on the General Summary.",
    "Seçili ayların şirket cirosu": "Company revenue for the selected months",
    "Kırmızı: bütçe aşıldı · Yeşil: bütçe altında. Açıklamalar 'Açıklamalar' sayfasından gelir.":
    "Red: over budget · Green: under budget. Explanations come from the 'Açıklamalar' sheet.",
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
    '"Tümü" ya da kapsamdaki bir bölüm': '"Tümü" (all) or a department in scope',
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
    "monthly values. Explanation: Açıklamalar sheet, same department and cost code.",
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
    "{n}. In the new file: Data › Queries & Connections › Butce_Veri › right-click › Edit › Advanced Editor.",
    "{n}. MudurlukDosyasi satırına aşağıdaki değeri yazın › Bitti › Kapat ve Yükle. Kaydedip müdürlüğe gönderin.":
    "{n}. Type the value below in the MudurlukDosyasi line › Done › Close & Load. Save it and send it to the division.",
    "{n}. Müdürlük açıklamaları dosyadaki Açıklamalar sayfasına yazar ve dosyayı geri gönderir.":
    "{n}. The division writes the explanations on the file's Açıklamalar sheet and sends the file back.",
    "{n}. Dönen dosyaları açıklama klasörüne koyun; ana raporda Tümünü Yenile › Açıklama Onayı sayfasında onaylayın.":
    "{n}. Put the returned files in the explanation folder; in the main report, Refresh All › approve on the Açıklama Onayı sheet.",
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
    "Boş = Ayarlar (trend_aylik_esik) veya önemlilik tutarı / 12. Şu an: ": "Empty = Settings (trend_aylik_esik) or materiality amount / 12. Now: ",
    "Boş = Ayarlar (trend_en_az_ay) veya 3. Şu an: ": "Empty = Settings (trend_en_az_ay) or 3. Now: ",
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
}


NOTES = [
    ("Açıklamalar", "O1", "Type the department and cost code, then the explanation in column D. The Expenses and Material Variances "
     "sheets of this file read it from here. Explanations written in a division file are collected by the Butce_Aciklama query of "
     "the main report when the file is sent back. The hidden columns I–M fill in by themselves. Column headings stay in Turkish "
     "because the query reads them: Bölüm = department, Gider kodu = cost code, Gider kalemi = cost line, Açıklama = explanation, "
     "Yazan = written by, Tarih = date, Durum = status."),
    ("Açıklamalar", "O3", "Material variances awaiting explanation"),
    ("Açıklama Onayı", "AC1", "The Butce_Aciklama query loads into cell A1 of this sheet. You fill in the Durum (status, yellow) and Onay "
     "notu (approval note) columns; Refresh All keeps them and adds each action to the history with your name from the Control Panel. "
     "The report shows only explanations whose Durum is Onaylandı (approved) and Kontrol is Güncel (current). Bekliyor = waiting, "
     "Reddedildi = rejected, Bu döneme aktar = carry the previous close's explanation to this close as approved. Do not change the "
     "saved status column."),
]


def _label(text):
    if not isinstance(text, str) or text in PROTECT:
        return text
    if text in LABELS:
        return LABELS[text]
    key = re.sub(r"\d{4}-\d{2}(?:-\d{2})?|[-+−]?\d(?:[\d.,]*\d)?", "{n}", text)
    if key in LABELS:
        nums = iter(re.findall(r"\d{4}-\d{2}(?:-\d{2})?|[-+−]?\d(?:[\d.,]*\d)?", text))
        return re.sub(r"\{n\}", lambda m: next(nums), LABELS[key])
    return rapor_dili.tr(text)


def to_english(wb):
    renames = {ws.title: SHEETS[ws.title] for ws in wb.worksheets if ws.title in SHEETS}
    keep = set(KEEP_SHEETS)

    def cell_ok(ws):
        return not ws.title.startswith("_") and ws.title not in keep

    rapor_dili.apply(
        wb,
        renames,
        convert=_label,
        literal=lambda s: LITERALS.get(s, s),
        cells=cell_ok,
    )
    rapor_dili.english_formats(wb)
    for row in wb[SHEETS["Yönetici Özeti"]].iter_rows():  # %0,25 yerine 0.25%
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("=") and '"%"&FIXED(' in cell.value:
                cell.value = re.sub(r'"%"&(FIXED\(ABS\(.+?\)\*100,\d\))', r'\1&"%"', cell.value)
    # Türkçe kalan sayfalardaki açıklama notları (sorgu bunları okumaz) ve ekranda görünen ay adları
    for sheet, address, text in NOTES:
        wb[sheet][address] = text
    for cell in wb["_H"][19]:
        if cell.value in rapor_dili.MONTHS:
            cell.value = rapor_dili.MONTHS[cell.value]
    return wb


def verify(tr_path, en_path):
    """LibreOffice'te iki şablonu yeniden hesaplar; formül sonuçlarını karşılaştırır. Fark sayısını döndürür."""
    import shutil
    import subprocess
    import tempfile

    from openpyxl import load_workbook

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        for name, src in (("TR.xlsx", tr_path), ("EN.xlsx", en_path)):
            shutil.copy(src, tmp / name)
        subprocess.run(
            ["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir",
             str(tmp / "out"), str(tmp / "TR.xlsx"), str(tmp / "EN.xlsx")],
            check=True, capture_output=True, timeout=900,
        )
        source = load_workbook(tr_path)
        tr_vals = load_workbook(tmp / "out" / "TR.xlsx", data_only=True)
        en_vals = load_workbook(tmp / "out" / "EN.xlsx", data_only=True)
    differences, checked = [], 0
    for ws in source.worksheets:
        a, b = tr_vals[ws.title], en_vals[SHEETS.get(ws.title, ws.title)]
        for row in ws.iter_rows():
            for c in row:
                if not (isinstance(c.value, str) and c.value.startswith("=")):
                    continue
                checked += 1
                va, vb = a[c.coordinate].value, b[c.coordinate].value
                if isinstance(va, (int, float)) and isinstance(vb, (int, float)):
                    same = abs(va - vb) <= 1e-6 * max(1, abs(va))
                else:
                    same = va == vb or (isinstance(va, str) and isinstance(vb, str) and vb in (
                        _translated(va), _label(va), re.sub(r"%(\d[\d.,]*)", r"\1%", _translated(va))))
                if not same:
                    differences.append((ws.title, c.coordinate, va, vb))
    return checked, differences


def _translated(text):
    """Formül sonucu metnin beklenen İngilizcesi: sabit parçaları LITERALS ile değiştirilmiş hâli."""
    out = LITERALS.get(text, text)
    for k in sorted(LITERALS, key=len, reverse=True):
        if len(k) > 2 and k in out and k not in LITERALS.values():
            out = out.replace(k, LITERALS[k])
    return re.sub(r"\b(" + "|".join(rapor_dili.MONTHS) + r")\b", lambda m: rapor_dili.MONTHS[m[1]], out)


if __name__ == "__main__":
    if "--dogrula" in sys.argv:
        tr_path, en_path = Path(sys.argv[2]), Path(sys.argv[3])
        checked, diff = verify(tr_path, en_path)
        for d in diff[:30]:
            print("FARK", *d)
        print(f"{checked} formül karşılaştırıldı; {len(diff)} fark.")
        sys.exit(1 if diff else 0)
