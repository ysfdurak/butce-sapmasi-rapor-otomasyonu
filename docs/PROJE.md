# Bütçe Sapması Rapor Otomasyonu — proje dokümanı (hâkimiyet rehberi)

Projenin merkez belgesi: ne yaptığı, neden böyle kurulduğu, nasıl doğrulandığı ve nasıl savunulacağı. Hesap kurallarının tek kaynağı [VERI_VE_HESAP.md](VERI_VE_HESAP.md), kararların kaydı [ORTAK_KARARLAR.md](ORTAK_KARARLAR.md), kısa mülakat kartı [MULAKAT.md](MULAKAT.md); burada tekrar edilmez, bağlantı verilir.

## 0. Nasıl okunur

| Katman | Süre | Ne okunur |
|---|---|---|
| Özet | 15 dk | 1, 2, 9 |
| Tur | 1 saat | 1–4, 5.1–5.2, 7 |
| Derin | birkaç oturum | 5'in tamamı, VERI_VE_HESAP.md, 11a |

| Bölüm | Okudum | Kendi cümlemle anlattım | Bozup düzelttim |
|---|---|---|---|
| 2. Sorun ve kararlar | | | — |
| 5.1 Tek hesap katmanı ve "pano = rapor" | | | |
| 5.2 Hacim ve birim maliyet ayrıştırması | | | |
| 5.3 Konumların otomatik bulunması | | | |
| 5.4 Rapor dili (TR ⇄ EN) | | | |
| 5.5 Üç sürümün eşitliği | | | |
| 7. Testler | | | |

## 1. Bir bakışta

| | |
|---|---|
| **Ne** | Farklı Excel dosyalarındaki bölüm giderlerini tek kapanışta toplayan; gerçekleşeni bütçe ve önceki yılla karşılaştıran; önemli sapma, yıl sonu tahmini, hacim/birim maliyet etkisi ve açıklama takibiyle direktörlük ve müdürlük raporları üreten araç |
| **Kimin için** | Kontrol ve finans ekipleri, bölüm/müdürlük yöneticileri; aylık kapanışta elle yapılan raporu dakikalara indirir |
| **Sürümler** | Python (yerel web arayüzü + Excel raporları), Excel Power Query (makrosuz şablon), Excel VBA (bakım modunda) |
| **Canlı demo** | https://butce.ysfdurak.com/demo/ (İngilizce: `?lang=en`) |
| **Depo** | https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu |
| **Sürüm** | 5.12.2 (30 Aralık 2026); makro 5.11.10 (yayınlanmadı). Değişiklikler: [SURUM_NOTLARI.md](SURUM_NOTLARI.md) |
| **Boyut** | ~10.600 satır Python (testler ve araçlar hariç), ~7.400 satır VBA (15 modül), Türkçe ve İngilizce ikişer Power Query sorgusu, `python/tests` altında 29 test dosyası (24 Aralık 2026'da sayıldı) |
| **Durum** | Sentetik veriyle üç sürüm doğrulandı; gerçek kurum verisiyle pilot yok |

## 2. Sorun ve senin kararların

**Sahadaki sorun.** Bu araç, işyerindeki kendi Power BI maliyet analizi panondan doğdu (kurum verisi olduğu için olduğu gibi gösterilemiyor). Aylık kapanışta her bölümün gider dosyası ayrı gelir; bütçe revizyonu ayrı bir blok olarak değil, *aynı bütçe hücrelerine farklı değer* olarak gelir. Kimin neyi, ne zaman değiştirdiği ancak bir önceki kapanışla karşılaştırarak bulunur. Dip toplam mutabakatı, sapma açıklamalarının toplanması ve müdürlük raporlarının hazırlanması elle yapılır.

**Kullanıcının (senin) kararları:**

1. Üç sürüm farklı kişiler içindir (Python kurabilen, yalnız makro açabilen, makrosu kapalı olan) ve **özellikte eşit** tutulur.
2. Revize bütçe ayrı blok değildir; değişim önceki ay kapanış dosyasıyla karşılaştırılarak bulunur. Bölüm/müdürlük/direktörlük bütçe tabloları ve aydan aya bütçe değişimi görünümü.
3. Organizasyon değişiklikleri (bölüm, müdürlük) ortak **Ayarlar.xlsx**'te yönetilir; kodda bölüm adı yok.
4. Makrosuz Power Query yolu tam eşitlikte olsun (tek tuşla rapor ve pano); şirkette Excel 2021 var ama bütün sürümlerle uyumlu kalsın. Şirkette Power BI lisansı yok.
5. Önemlilik eşiği tutar **ve** oran birlikte aşılınca (kullanıcı seçimi); varsayılanlar yalnız öneri.
6. Otomatik açıklama mevcut kullanıcı açıklamasının üstüne yazmaz; önceki dönem açıklamaları onay bekleyen taslak olarak gelir.
7. Aralık 2026: makro **bakım modunda** (yalnız hata düzeltmesi; Office internetten gelen dosyada makroyu engellediği için kurumda Power Query daha az takılır). Power Pivot veri modeli + DAX ölçüleri + Power BI şablonu eklendi. Her sürüm İngilizce de çalışsın.
8. Aracı şirket bilgisayarında kullanabilmek istiyorsun; telefondan geliştirildiği için gerçek kaynak dosyası paylaşılmadı, örnek veri sentetik.

**Benzerlerinden farkı:**

| Benzer | Farkı |
|---|---|
| Elle Excel + pivot | Revizyon, dip toplam mutabakatı ve açıklama takibi yok; her ay yeniden kurulur |
| Power BI | Kurumda lisans yok; açıklama toplama ve müdürlük dosyası dağıtımı yok |
| Kurumsal planlama yazılımı (SAP BPC, Anaplan) | Pahalı, uzun proje; bu araç mevcut Excel dosyalarının üstünde çalışır |

## 3. Mimari ve veri akışı

```mermaid
flowchart LR
  M[Maliyet Excel'leri] --> R
  K[Kontrol/ciro Excel'i] --> R
  E[Endeks Excel'i] --> R
  A[Ayarlar.xlsx] --> R
  R[butce.py: okuma, konum bulma, revizyon] --> MD[model.py: Decimal hesap]
  MD --> UI[app.py: 127.0.0.1 HTTP + web/app.js pano]
  MD --> AN[analiz.py + kalem.py: önemli sapma, tahmin, hacim/birim]
  AN --> X[Excel raporları: direktörlük + müdürlükler]
  X -->|rapor_dili.to_english| XE[İngilizce rapor]
  N[(notes.db: açıklamalar, onay izi)] <--> UI
  subgraph Excel sürümleri
    PQ[Power Query: Butce_Veri.pq] --> PS[Şablon + Pano formülleri]
    VBA[VBA: 15 modül, bakım modu]
  end
```

- **Python:** hesap tek yerde (`model.py`, `Decimal`); arayüz yalnız biçimlendirir. Sunucu **yalnız 127.0.0.1**'de dinler (ağdan erişilemez).
- **Power Query:** aynı okuma kurallarını M dilinde uygular; pano formülleri `SUMIFS` ile gizli `_Pano Veri` sayfasından toplar, makro gerekmez.
- **VBA:** aynı kurallar; `Kurulum.vbs` modülleri kitaba ekler.

### 3a. Veri modeli dersi

Kaynak satırı "bölüm × gider kalemi × ay × (gerçekleşen | bütçe)" düzeyindedir. Raporlar bunu farklı düzeylere toplar:

| Düzey | Anahtar | Örnek kullanım |
|---|---|---|
| Kalem | bölüm, alt gider, ay | Kalem ayrıntısı, önemli sapma |
| Bölüm | bölüm, ay | Hacim/birim maliyet, dip toplam mutabakatı |
| Müdürlük / Direktörlük | Ayarlar'daki eşleme | Dosya dağıtımı, bütçe tabloları |

İşlem adedi ve personel satırları gider toplamına **katılmaz** (operasyon göstergesidir). Depo benzetmesi: palet (kalem) → koridor (bölüm) → bina (müdürlük) → kampüs (direktörlük); sayım listesi (işlem adedi) stok değerine eklenmez.

## 4. Teknoloji seçimleri

| Karar | Seçilen | Elenenler ve neden |
|---|---|---|
| Para hesabı | `Decimal` | `float`: 0,1 + 0,2 ≠ 0,3; milyonluk toplamlarda kuruş kayar ve mutabakat tutmaz |
| Arayüz | Yerel HTTP sunucusu + düz JS/SVG | Streamlit/Dash: kurulum ağır, kurum bilgisayarında pip yok; Electron: büyük paket |
| Bağımlılık | Pakette hazır wheel'ler (`bootstrap.py`) | `pip install`: kurum proxy'sinde takılır |
| Excel yazma | openpyxl | xlsxwriter: mevcut dosyayı okuyamaz (rapor geri okunur: açıklamalar) |
| Açıklama kaydı | SQLite | Excel dosyası: aynı anda yazma ve onay izi zor |
| Makrosuz sürüm | Power Query + formül pano | Pivot tablo: yenileme makro ister; Power BI: lisans yok |
| Demo | Pyodide (aynı Python kodu) | JS'e yeniden yazma: ikinci hesap motoru, sapma riski |

## 5. Kod turu (ders biçiminde)

### 5.1 Tek hesap katmanı ve "pano = rapor" testi

1. **Neden var:** Aynı sayı iki yerde hesaplanırsa bir gün ayrışır. Nitekim "İlk bütçe" seçiliyken pano güncel bütçeyle, Excel raporu ilk bütçeyle hesaplıyordu.
2. **Kavram:** "Tek doğru kaynağı." Hesap yalnız `python/model.py`'de; JavaScript yalnız biçimlendirir ve çizer. Depo benzetmesi: stok sayısı yalnız WMS'te tutulur, panodaki ekran ondan okur; ekran kendi sayımını yapmaz.
3. **İçeride ne oluyor:** `model.py` ilk satırı: `"""Excel-independent dashboard calculations. Monetary arithmetic stays Decimal."""`, `D = Decimal`. Bir istek: tarayıcı `/api/...` → `app.py` (127.0.0.1) → `model.py` Decimal toplar → JSON'da sayı → `web/app.js` biçimler (`1.234,56`). Test, panodaki toplamları üretilen Excel raporundaki toplamlarla karşılaştırır.
4. **Karar ve sonucu:** JS hiçbir tutar hesaplayamaz; yeni bir gösterge Python'a eklenmek zorunda. Bedeli küçük, kazancı büyük: üç sürümün beklenen değerleri tek yerden doğrulanır.
5. **Yanlış / doğru:**

```js
// Yanlış: tarayıcıda toplamı yeniden hesaplamak
const toplam = satirlar.reduce((a, s) => a + s.gerceklesen, 0);   // float, Python'la ayrışabilir
// Doğru: toplam sunucudan gelir, tarayıcı yalnız biçimler
el.textContent = tl(yanit.toplam.gerceklesen);
```

6. **Kendin dene:** `cd python && python run_tests.py`. Sonunda `OK` yazar. "pano = rapor" testini bozmak için 11a'ya bak.
7. **Kontrol:** "Tahmin" ile "bütçe" farkı nedir? <details><summary>Cevap</summary>Tahmin yalnız yıl sonu tahmini için; sapma her zaman seçili bütçeye (güncel ya da ilk) göre.</details>

### 5.2 Hacim ve birim maliyet ayrıştırması

1. **Neden var:** "Bütçeyi 210 bin TL aştık" yöneticiye yetmez: iş mi arttı, yoksa iş başına maliyet mi?
2. **Kavram:** Sapma iki parçaya bölünür; toplamları sapmaya tam eşittir.
   - **Hacim etkisi** = (gerçekleşen adet − bütçe adet) × bütçe birim maliyeti
   - **Birim maliyet etkisi** = gerçekleşen gider − bütçe birim maliyeti × gerçekleşen adet
3. **Sayıyla örnek** (çalıştırılarak doğrulandı): bütçe 1.000 işlem, 1.000.000 TL (birim 1.000 TL); gerçekleşen 1.100 işlem, 1.210.000 TL.
   - Hacim etkisi = (1.100 − 1.000) × 1.000 = **100.000 TL** (fazla iş)
   - Birim maliyet etkisi = 1.210.000 − 1.000 × 1.100 = **110.000 TL** (iş başına pahalılaşma)
   - Toplam = 210.000 TL = 1.210.000 − 1.000.000 ✓
4. **Karar ve sonucu:** Kalem düzeyinde kalemin bütçesi bölümün bütçe adedine bölünür (`kalem.py`); bir bölümün tüm kalemlerinin etkileri toplamı bölüm satırına eşittir ve bu test edilir. Sıfır/negatif adetli ayda etkiler boş kalır (bölme anlamsız).
5. **Yanlış / doğru:** Yanlış: birim maliyet etkisini (gerçek birim − bütçe birim) × *bütçe* adet ile hesaplamak; iki etki toplamı sapmayı tutturmaz, arada açıklanamayan bir "karma etki" kalır. Doğru: yukarıdaki sıra (hacim bütçe fiyatıyla, fiyat gerçek hacimle).
6. **Kendin dene:** Demoda bir gider satırına tıkla → Kalem ayrıntısı: iki etki ve toplamı. Hesap izi Python ve Excel'de yan yana: [KALEM_IZI.md](KALEM_IZI.md).
7. **Kontrol:** Bütçe adedi olmayan bölümde ne gösterilir? <details><summary>Cevap</summary>Etkiler boş kalır; sapmanın kendisi gösterilmeye devam eder.</details>

### 5.3 Konumların otomatik bulunması

1. **Neden var:** Kaynak dosyalarda tablo yeri (ör. gerçekleşen tarihleri BF59) bir satır kayınca bütün okuma bozulur; kullanıcıdan her ay hücre adresi girmesi beklenemez.
2. **Kavram:** "Bütçe" yazan ve altında tarih/ay olan hücre çapa noktasıdır; diğer her şey ona göre bulunur. Ayarlar'da değer varsa o önceliklidir; yoksa dosyadan bulunur ve "Konum otomatik bulundu" uyarısı yazılır.
3. **İçeride ne oluyor:** `python/konum.py` (Python), `MakroKonum` (VBA), `Butce_Veri.pq` › Otomatik konum (PQ) aynı kuralı uygular: bütçe etiketi → altındaki başlık satırı → soldaki ilk tarih gerçekleşen başlangıcı → en az üç yazı olan en yakın sütun gider adı → "İşlem Adedi" satırı → bir altı ilk gider. Ayrıntı: [VERI_VE_HESAP.md › Konumların otomatik bulunması](VERI_VE_HESAP.md).
4. **Karar ve sonucu:** Ayar kendiliğinden **değiştirilmez**; kayma bulunursa yeni hücre önerilir (ör. "BF59 yerine BF61") ve Tablo düzeni ekranından onaylanır. Sessiz düzeltme yanlış sayfayı okuyabilirdi.
5. **Yanlış / doğru:** Yanlış: sabit `BF59`. Doğru: çapa + kural + belirsizlikte (iki satırda "Bütçe") hata verip konum satırı istemek.
6. **Kendin dene:** Örnek maliyet dosyasında en üste bir satır ekle, yeniden oku: uyarılarda yeni konum görünür, toplamlar değişmez.
7. **Kontrol:** Konum bulunamazsa ne olur? <details><summary>Cevap</summary>Hata, Ayarlar'a konum satırı girilmesini ister; tahminle devam edilmez.</details>

### 5.4 Rapor dili: Türkçe ⇄ İngilizce

1. **Neden var:** İngilizce rapor istendi; ama uygulama raporu sonradan **geri okur** (açıklama yükleme, önceki ay yorumları). İki dil bilen okuyucu kod iki kat hata demektir.
2. **Kavram:** Rapor her zaman Türkçe üretilir; yayından hemen önce `to_english(book)` çevirir. Geri okurken `to_turkish(book)` bellekte Türkçeye döndürür. Okuyan kod tek dil bilir.
3. **İçeride ne oluyor:** `python/rapor_dili.py`
   - Sayfa adları ve sözlükteki etiketler çevrilir; sayfa adı değişince formüller, veri doğrulama, koşullu biçim, tanımlı adlar ve grafik başvuruları da yeni adla yazılır.
   - Kaynaktan gelen adlar (bölüm, gider kalemi) ve kullanıcı açıklamaları **çevrilmez**: kaynakla birebir karşılaştırılırlar.
   - Gizli `_Rapor Kimliği` sayfasının J1 hücresine `dil=en` yazılır; geri okuyan kod dili buradan anlar.
   - Makroda aynı mantık `RaporuCevir` ve " toplamı" → " total" sonek kuralıyla.
4. **Karar ve sonucu:** Doğrulama: aynı örnek veriyle TR ve EN rapor LibreOffice'te yeniden hesaplandı, **102.696 formülün sonucu aynı**. Bedeli: yeni bir rapor etiketi eklenince sözlüğe de eklenmeli (`tools/dil-kontrol.mjs` ve testler yakalar).
5. **Yanlış / doğru:** Yanlış: raporu doğrudan İngilizce üretmek için her yazma satırına `if lang == "en"` koymak. Doğru: tek dilde üret, sonda çevir, geri okurken geri çevir.
6. **Kendin dene:** `python app.py` → rapor penceresinde dil English; ya da komut satırında `--dil en`.
7. **Kontrol:** "Kalem Ayrıntısı" sayfası İngilizcede ne olur ve formüller neden bozulmaz? <details><summary>Cevap</summary>"Line Detail"; sayfa adı değişince ona başvuran formüller de yeniden yazılır.</details>

### 5.5 Üç sürümün eşitliği nasıl korunuyor?

| Kontrol | Nerede | Ne karşılaştırır |
|---|---|---|
| Sentetik beklenen değerler | `python/tests/test_analiz.py`, makroda `MakroTest` | Aynı rakamlar (ör. Ekim kapanışı Ocak–Ekim: gerçekleşen 3.449,38 milyon TL, bütçe 3.440,94, fark −8,44) |
| Power Query (gerçek M motoru, PQTest) | `test.yml` | Sorgu sonucu = Python benzetimi |
| PQ şablonu (LibreOffice ile hesap) | `tools/pqtest/sablon_dogrula.py` | Şablon formülleri = Python motoru; İngilizce şablon = Türkçe şablon |
| Kalem hesap izi | `tools/pqtest/kalem_izi.py` | Python ve Excel yan yana; `KALEM_IZI.md` güncel mi |
| VBA statik denetim | `tools/vba_araclari.py kontrol` | Modül kopyaları, `T(` olmadan `.Caption =` ve sabit metinli `MsgBox` |
| Windows Excel | [CANLI_KONTROL.md](CANLI_KONTROL.md) | Derleme, sentetik test, dil düğmesi |

### 5.6 Hangi sayıya güvenilir: belirsiz tutar ve üzerine yazma

1. **Neden var:** İki sessiz hata bulundu. Metin olarak yazılmış `1,234` 1,234 TL okunuyordu; İngilizce dosyada bu 1.234 TL'dir. Komut satırı aynı klasöre ikinci kez çalışınca müdürlerin rapora yazdığı açıklamalar siliniyordu.
2. **Kavram:** Program emin değilse susmaz. Belirsiz tutarı okur ama hücresini yazar; var olan raporun üstüne ancak açık izinle yazar. Depo benzetmesi: etiketi okunmayan koli rafa konmaz, ayrılır ve not düşülür.
3. **İçeride ne oluyor:** Ayar dosyası İngilizceyse virgül binlik sayılır. Değilse uyarı "Virgülden sonra üç hanesi olan … metin tutar ondalık okundu" der. Komut satırı hedef klasörde rapor görürse durur; bilerek yenilemek için `--uzerine-yaz` gerekir.
4. **Karar ve sonucu:** Yanlış sayıyı otomatik düzeltmek yerine göstermek seçildi; dosyayı düzelten kullanıcıdır. Sınır: Power Query şablonu bu uyarıyı henüz vermez.
5. **Yanlış / doğru:** Yanlış: `float(metin.replace(",", "."))` ve devam. Doğru: çevir, belirsizse hücre adresiyle bildir.
6. **Kontrol:** Kaynakta `12,500` metni var, ne yaparsın? <details><summary>Cevap</summary>Uyarıdaki hücreyi açar, 12,5 mi 12.500 mü olduğuna bakar, hücreyi sayı olarak yazıp kaynakları yenilerim.</details>

### 5.7 Belge de test edilir

README aylarca eski test sayısını yazdı; gerçek sayı iki katına yaklaşmıştı. Elle yazılan sayı her yeni testte eskir. Artık komut yazılır, sayı yazılmaz; `python/tests/test_belge.py` bunu ve makronun belgedeki davranışını denetler. Aynı test İngilizcede 2026 ile 2025'in yer değiştirmesini de yakalar: çeviri şablonu sayıları soldan sağa doldurur, cümle ters kurulursa yıllar da ters çıkar.

### 5a. "Şunu değiştirmek istersem" haritası

| Değişiklik | Dokunulacak yerler |
|---|---|
| Yeni hesap kuralı | `VERI_VE_HESAP.md` → `model.py`/`analiz.py` → PQ (`Butce_Veri.pq` + şablon) → (makro bakım modunda: yalnız hata ise) → sentetik beklenen değer + test |
| Yeni rapor etiketi | Rapor yazan kod → `rapor_dili.py` LABELS → test |
| Yeni arayüz metni | `web/app.js` → İngilizce sözlük → `node tools/dil-kontrol.mjs` |
| Yeni ayar | Ayarlar.xlsx şablonu (her sürümün `ornek/`) → okuyucu → VERI_VE_HESAP.md "Rapor ayarları" tablosu |
| Demo dosyası | `python tools/demo_manifest.py` (CI `manifest.json` güncel mi diye bakar) |

## 6. Sunucu ve yayın

Sunucu yok. Python sürümü kullanıcının bilgisayarında `127.0.0.1`'de çalışır.

| Ne | Nasıl |
|---|---|
| Tarayıcı demosu | Cloudflare Workers statik varlık (`wrangler.jsonc`, depo kökü), `butce.ysfdurak.com`; `_headers` ile CSP |
| Paketler | Python ve Excel paketleri GitHub Releases |
| CI | `test.yml`: Python 3.9/3.13 × Ubuntu/Windows, VBA denetimi, demo manifest, dil sözlüğü, PQTest, LibreOffice şablon doğrulaması; `durum.yml`: DURUM.md tutarlılığı |

## 7. Testler ve kontroller

| Katman | Komut |
|---|---|
| Python | `cd python && python run_tests.py` (paketteki wheel'lerle, pip yok) |
| VBA | `python tools/vba_araclari.py kontrol` |
| Dil | `node tools/dil-kontrol.mjs` |
| Demo açılışı | `node tools/demo-acilis-kontrol.mjs` (engelleyen tek betik, katalog yalnız İngilizcede; [TARAYICI_DEMOSU.md](TARAYICI_DEMOSU.md) → Açılış zinciri) |
| PQ şablonu | `python tools/pqtest/sablon_dogrula.py --aciklama python/ornek/pq_aciklama` (LibreOffice gerekir) |

**Windows örneklem testi (7 Aralık 2026, Windows 11 + Microsoft 365 Excel, elle kurulum):**

| Adım | Beklenen | Gözlenen | Durum |
|---|---|---|---|
| 15 modül derleme | Hatasız | Hatasız | ✓ |
| Sentetik hesap testi | Tüm kontroller geçer | 188/188 | ✓ |
| "English / Türkçe" → İngilizce | Düğmeler, ay listesi, iletiler İngilizce | Düğme yazıları ve ay listesi Türkçe kaldı | Düzeltildi (`T()`) + CI denetimi |
| Rapor sayfaları İngilizce | Expenses, Line Detail… | Birkaç başlık çevrilmiyordu | Düzeltildi (sözlük) |
| Düğmeye ikinci kez basma | Türkçeye dönüş | İleti, düğmeler, ay listesi Türkçe; seçili aylar korundu | ✓ |

Ayrıntı ve kalan maddeler: [CANLI_KONTROL.md](CANLI_KONTROL.md).

### 7a. Ölçülmüş sayılar

| Ölçüm | Değer |
|---|---|
| TR ve EN rapor formül sonucu eşitliği | 102.696 formül, fark 0 (LibreOffice) |
| PQ şablonu ↔ Python | Fark 0 (CI) |
| Makro sentetik test | 188/188 (Windows Excel) |
| İngilizce raporda süre | **[doğrulanacak]** (çeviri yüz binlerce formülü dolaşır; CANLI_KONTROL'de açık madde) |

### 7b. Sorun giderme kitabı

| Belirti | Olası neden | Ne yap |
|---|---|---|
| "Konum bulunamadı" | Kaynak düzeni değişti, "Bütçe" etiketi yok ya da iki yerde | Ayarlar'a konum satırını gir ya da etiketi düzelt |
| Toplam boş | Bir bölümün kapanış kaynağı eksik ya da metin tutar çevrilemedi | Uyarılar sayfasındaki hücre adresine bak |
| "Formül sonucu yok" uyarısı | Kaynak dosya Excel dışında kaydedildi | Dosyayı Excel'de açıp kaydet |
| Dip toplam farkı | Eşleştirme eksik ya da bölüm iki kontrol grubunda | Kaynak önizleme → eşleştirmeler |
| Makro çalışmıyor | Office internetten gelen dosyada makroyu engelledi | Dosya Özellikleri → Engellemeyi kaldır; ya da Power Query sürümünü kullan |
| `Baslat.bat` açılmıyor | Python yok | Bat'ın açıkladığı kurulum seçeneklerinden biri |
| Arayüz başka bilgisayardan açılmıyor | Bilinçli: yalnız 127.0.0.1 | Her kullanıcı kendi bilgisayarında çalıştırır |

### 7c. "Ya şöyle olsaydı"

- **1000 kullanıcı?** Her kullanıcı kendi bilgisayarında çalışır; demo statik + tarayıcıda hesap. Ortak sunucu yok, yük yok.
- **Ortak açıklama havuzu (çok kullanıcı)?** SQLite yerine şirket sunucusunda PostgreSQL, giriş ve yetki (müdürlük kendi satırını görür); VPS'e taşınır. Şu an dosya dağıtımıyla çözülüyor.
- **Veri 10 kat (100+ bölüm)?** Hesap doğrusal; asıl süre Excel yazma ve İngilizce çevirinin formül dolaşması. Ölçülmedi **[doğrulanacak]**.
- **Power BI lisansı gelirse?** Power Pivot veri modeli ve DAX ölçüleri + Power BI şablonu hazır (V5.8.0).

## 8. Bilinen sınırlar ve sonraki adımlar

- Gerçek kurum verisiyle pilot yok; Power Query şablonu gerçek veriyle denenmedi (gerçek veri olmadan yapılamaz).
- VBA bakım modunda; bir süre kullanan çıkmazsa bir sonraki büyük sürümde kaldırılacak.
- Fatura detayını ayrı sayfaya taşıma ve otomatik açıklama üretimi açık ikinci aşama ([ORTAK_KARARLAR.md](ORTAK_KARARLAR.md)).
- 🧪 **Burada bir test daha yapalım:** Windows'ta İngilizcede "Rapor oluştur": sayfa adları, toplamların Türkçe raporla aynılığı (3.449.383.390,31 TL) ve süre.
- ⚠️ **Şöyle daha iyi olur:** İngilizce çeviri süresi uzunsa formül dolaşmayı yalnız değişen sayfalarla sınırlamak.

## 9. Mülakat soruları

Kısa kart: [MULAKAT.md](MULAKAT.md) (10 soru). Ek olarak:

1. **Neden üç sürüm?** Kurumda herkes Python kuramaz; makro bazı yerlerde kapalı; Power Query makrosuz ve her Excel'de var. Aynı kurallar, aynı beklenen değerler.
2. **Makroyu neden bakım moduna aldın?** Office internetten gelen dosyada makroyu varsayılan engelliyor; PQ aynı işi makrosuz yapıyor. Üç sürümü eşit tutmanın bedeli büyüyordu.
3. **Para hesabında neden Decimal?** Float ikili tabanda 0,1'i tam tutamaz; milyonluk toplamda kuruş farkı mutabakatı bozar.
4. **Revize bütçeyi nasıl buluyorsun?** Aynı hücrenin önceki kapanış dosyasındaki değeriyle karşılaştırarak; "İlk bütçe" yılın ilk okunan kapanışıdır.

**Zor sorular:**

- *"Kodu yapay zekâ yazdıysa sen ne yaptın?"* — Sorunu kendi Power BI panomdan getirdim; revize bütçenin aynı hücrede geldiğini, önemlilik eşiğinin tutar VE oran olduğunu, açıklamaların onaysız taşınmaması gerektiğini ben belirledim. Pano ile raporun ayrıştığı hatayı yakalayıp kalıcı test istedim; makroyu Windows'ta deneyip çevrilmeyen düğmeleri buldum.
- *"Neden doğrudan Power BI değil?"* — Kurumda lisans yok; açıklama toplama ve müdürlük dosyası dağıtımı Power BI'ın işi değil. Veri modeli hazır, lisans gelirse geçilir.
- *"Üç sürümü eşit tutmak sürdürülebilir mi?"* — Değildi; bu yüzden makroyu dondurdum. Eşitliği el emeğiyle değil, ortak beklenen değerler ve CI karşılaştırmalarıyla koruyorum.
- *"Örnek verin gerçekçi mi?"* — İlk hâli değildi: fiyatlar yılda %9,5 artıyordu. 22 Aralık 2026'da geçmiş yıllar TÜFE'ye göre yeniden ölçeklendi (`tools/ornek_enflasyon.py`); beklenen değerler Python motorundan yazılıyor (`tools/beklenen_uret.py`) ve test ikisinin ayrışmasını engelliyor. 2026 tutarları bilerek aynı bırakıldı: eski Windows denemeleri geçerli kalsın diye.
- *"Gerçek veri olmadan nasıl emin oluyorsun?"* — Emin değilim; sentetik veri gerçek dosya düzenini taklit ediyor ama pilot yapılmadı. Belgede açıkça yazıyor.

## 10. Kendini test et

1. Sapma işareti nedir, pozitif ne demek? <details><summary>Cevap</summary>Gerçekleşen − bütçe; pozitif = Aleyhte (bütçe aşımı).</details>
2. Bütçesi sıfır olan kalemde önemlilik nasıl uygulanır? <details><summary>Cevap</summary>Oran tanımsız; yalnız tutar eşiği.</details>
3. Ocak kapanışında önceki yılın Aralık dosyası neden okunur? <details><summary>Cevap</summary>Geçen yılın gerçekleşenlerinde sonradan yapılan revizyonları göstermek için.</details>
4. Rapor İngilizceyken açıklama yükleme neden çalışır? <details><summary>Cevap</summary>`to_turkish` geri okurken bellekte Türkçe adlara döndürür; `_Rapor Kimliği` J1'de dil yazılı.</details>
5. Pano neden makrosuz çalışır? <details><summary>Cevap</summary>Formüller gizli `_Pano Veri` sayfasından SUMIFS ile toplar; pivot yenilemesi gerekmez.</details>

## 11. Elle yapılacak alıştırma

**Küçük değişiklik:** `ozet_kalem_sayisi` varsayılanını 5'ten 7'ye çıkar; VERI_VE_HESAP.md tablosunu güncelle; testi çalıştır, hangi beklenen değerlerin değiştiğini gör.

**5 dakikalık demo akışı** (https://butce.ysfdurak.com/demo/):
1. Genel durum: toplam sapma ve OPEX/ciro (sorun: kapanış raporu elle).
2. Sapma öncelikleri: tutar VE oran eşiği.
3. Bir kaleme tıkla: hacim ve birim maliyet etkisi (5.2'deki örnek gibi anlat).
4. Bölüm analizi: endekslenmiş birim maliyet.
5. Rapor üret: direktörlük + 4 müdürlük dosyası; `?lang=en` ile İngilizce.

### 11a. Bozarak öğren laboratuvarı (yerel kopyada)

| Boz | Beklenen belirti | Düzelt |
|---|---|---|
| `model.py`'de bir toplamı `float()` ile yap | Sentetik beklenen değer testi kuruş farkıyla düşer | `Decimal`'e döndür |
| Hacim etkisinde bütçe adedi yerine gerçekleşen adet kullan | `test_kalem.py` eşitlik testi düşer | Formülü düzelt |
| `rapor_dili.py`'de "Kalem Ayrıntısı" etiketini sil | İngilizce rapor testi Türkçe sayfa adı bulur | Geri ekle |
| Bir makro düğmesinde `.Caption = T("...")` yerine sabit metin | `vba_araclari.py kontrol` hata verir | `T(` ekle |

### 11b. Kendi cümlenle anlat

(1) Revize bütçenin nasıl bulunduğu; (2) hacim/birim maliyet ayrıştırması, sayı örneğiyle; (3) neden tek hesap katmanı; (4) rapor dili gidiş-dönüşü; (5) makroyu neden dondurduğun.

## 12. Kavram sözlüğü

| Terim | Sade anlamı | Depo benzetmesi |
|---|---|---|
| Sapma | Gerçekleşen − bütçe | Plan ile gerçekleşen sevkiyat farkı |
| Lehte / Aleyhte | Bütçe altı / bütçe aşımı | Plandan az / fazla harcama |
| Önemlilik eşiği | Açıklama istenen sapma büyüklüğü | Sayım farkında araştırma eşiği |
| Revize bütçe | Yıl içinde değişen bütçe | Güncellenen hedef |
| OPEX/ciro | İşletme giderinin cironun yüzde kaçı olduğu | Satılan her 100 TL'nin depo maliyeti |
| Endeks | Fiyat değişimini düzelten katsayı | Enflasyona göre düzeltilmiş birim maliyet |
| Decimal | Ondalığı tam tutan sayı tipi | Hassas terazi |
| Power Query (M) | Excel'in veri alma ve dönüştürme dili | Mal kabulde etiketleme hattı |
| SUMIFS | Koşullu toplam formülü | "Şu koridorda şu ürünün toplamı" |

## 13. Soru bankası

| Soru | Cevap |
|---|---|
| Opex/ciro kısmı nerede? | V5.9.0'da Genel durum sayfasında OPEX/ciro şeridi var (TR/EN). |
| Makroyu kaldıralım mı? | Bakım moduna alındı; kullanan çıkmazsa bir sonraki büyük sürümde kaldırılır. |
| Bütün sürümler İngilizce mi? | Evet: Python arayüzü ve raporlar, makro (dil düğmesi), Power Query İngilizce şablonu. Kaynak adları çevrilmez. |
| Makronun Türkçeye dönüşü denendi mi? | Evet, 7 Aralık 2026 Windows Excel'de; düğmeler, ay listesi, iletiler döndü, seçili aylar korundu. |

## 14. Değişiklik günlüğü

| Tarih | Değişiklik |
|---|---|
| 2027-01-01 | Demo telefonda daha hızlı açılır: head'de engelleyen tek betik `demo/i18n-yukle.js`, katalog yalnız İngilizcede; `bridge.js`, `i18n.js` defer. Yerel Lighthouse FCP/LCP TR 3,4 → 1,5 sn, EN 3,3 → 1,6 sn. Motorun dili oturumla saklanır (bilgisayarda İngilizce açılış Türkçe örnekle başlıyordu). Hesaplar değişmedi. |
| 2026-12-24 | V5.12.0: yeni sürüm haberi, yönetici özeti, İngilizce düzeltmeleri; paketler yayımlandı |
| 2026-12-30 | V5.12.2: "Yeni şirket tanıt" klasör yazılınca bozulmuyor; açılışta basılan düğme ne yapılacağını söylüyor |
| 2026-12-28 | V5.12.1: metin yazılmış eksi tutarlar artıya çevrilmez (üç sürüm); makro 5.11.7 gerçek Excel'de denendi |
| 2026-12-24 | Yeni sürüm haberi: `python/guncelleme.py` + `web/guncelleme.js`. Neden sorarak: BT tablosu "dışarıya hiçbir şey gitmez" diyordu; sessizce ağa çıkmak o sözü bozardı. Neden tarayıcı değil Python okuyor: sayfanın güvenlik kuralı (`connect-src 'self'`) dış adresi kapalı tutuyor. Makroda yalnız bağlantı var: ağa çıkan makro güvenlik yazılımına takılabilir. Aralık `ARALIK_GUN` (7; kör testler bitince 1). |
| 2026-12-24 | BUT-05: yüzde işareti dile göre tek yerden (`app.js › pct`), sığmayan üst düğmeler başlığın altına iner. |
| 2026-12-24 | Boyut ve sürüm bugünkü koda göre; belirsiz tutar, üzerine yazma ve belge testi eklendi (5.6, 5.7). |
| 2026-12-23 | V5.11.0: Tanımlar ekranı, örnek veri TÜİK enflasyonuyla, grafik düzeltmeleri; paketler yayımlandı |
| 2026-12-16 | V5.10.0: eksik veri ekranda ve raporda adıyla yazılır, açıklamalar kaybolmaz, demo yenilenince kayıtlar durur. |
| 2026-12-07 | Doküman oluşturuldu (V5.9.0: OPEX/ciro, makro bakım modu, İngilizce sürümler, Windows makro testi). |
