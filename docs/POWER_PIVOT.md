# Power Pivot veri modeli ve Power BI raporu

Bu yol, Power Query'nin okuduğu veriyi Excel'de **Power Pivot veri modeline** (yıldız şema + DAX ölçüleri) ve aynı modeli **Power BI**'a taşır. Var olan raporlara dokunmaz, onların yanına gelir:

| Yol | Hesap nerede | Ne zaman |
| --- | --- | --- |
| Python / makro | Python motoru, VBA | Hazır Excel raporları ve müdürlük dosyaları |
| Power Query şablonu | Hücre formülleri (SUMPRODUCT, INDEX/MATCH) | Makrosuz, her Excel sürümünde aynı rapor sayfaları |
| **Power Pivot (bu sayfa)** | **Veri modeli + DAX** | Serbest analiz: PivotTable, dilimleyici, KPI kartları; aynı model Power BI'da |
| **Power BI** | Aynı veri modeli + DAX | Power BI lisansı olan yerde etkileşimli rapor |

Şirkette Power BI lisansı olmasa da Excel 2016 ve sonrası Power Pivot'u içerir. Yani aynı DAX ölçüleri lisanssız Excel'de çalışır, lisans gelince hiçbir şey yeniden yazılmadan Power BI'a geçer.

İlgili sayfalar: [Ölçü kataloğu (DAX metinleri)](OLCULER.md) · [Beklenen değerler](MODEL_BEKLENEN.md) · [Power Query yolu](POWER_QUERY.md)

---

## 1. Excel'de kurulum (bir kez, birkaç dakika)

Gerekenler: Windows, masaüstü Excel 2016 veya sonrası (2021 ve Microsoft 365 dahil), bu deponun bir kopyası.

**Adım 1 — Depoyu indirin.** [Depoyu ZIP olarak indirin](https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu/archive/refs/heads/main.zip) ve örneğin `C:\Butce\depo` klasörüne açın. Git kullanıyorsanız:

```powershell
git clone https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu C:\Butce\depo
```

**Adım 2 — Kurulum betiğini çalıştırın.** Başlat menüsünde **PowerShell** açın:

```powershell
cd C:\Butce\depo
powershell -ExecutionPolicy Bypass -File powerpivot\Model_Kur.ps1 -Ayar "C:\Butce\depo\python\ornek\Ayarlar.xlsx"
```

Kendi verinizle çalışacaksanız `-Ayar` kendi `Ayarlar.xlsx` dosyanızın tam yolu olur. Betik Excel'i arka planda açar ve şunları kurar: 7 sorgu (her biri bir model tablosu), 6 ilişki, 25 ölçü ve Pano sayfası. Sonucu `Ayarlar.xlsx`'in yanına `Butce_PowerPivot.xlsx` olarak kaydeder. İsteğe bağlı parametreler:

| Parametre | Ne yapar |
| --- | --- |
| `-Cikti "C:\Butce\Rapor.xlsx"` | Farklı dosya adı ya da yer (var olan dosyanın üzerine yazmaz) |
| `-Kapanis "2026-09"` | En son değil, belirli bir kapanış |
| `-Goster` | Excel'i görünür açar; adımları izlemek için |

**Adım 3 — Veriyi yükleyin.** Betik bittiğinde dosya kendiliğinden açılır; **Veri › Tümünü Yenile**'ye basın (örnek veriyle 1–2 dakika). Kurulum yapıyı (sorgular, ilişkiler, ölçüler, Pano) birkaç dakikada kurar ama maliyet dosyalarını okuyan Gider ve Adet tablolarını boş bırakır: betik üzerinden yüklenince Excel bu tablolarda dakikalarca bekliyordu, aynı yükleme menüden çok daha hızlı. Yenileme bitince **Pano** sayfasında kartlar, müdürlük tablosu ve aylık grafik dolu olmalı. Örnek veriyle **Gerçekleşen 3.449.383.390**, **Bütçe 3.440.938.980**, **Önemli Sapma Sayısı 150** görünür. Bütün beklenen değerler [MODEL_BEKLENEN.md](MODEL_BEKLENEN.md) sayfasında.

Çıkan dosyada **makro yoktur**. Betik yalnız kurulum sırasında, sizin bilgisayarınızda çalışır.

> Şirket bilgisayarında PowerShell betikleri tamamen kapalıysa aşağıdaki [Elle kurulum](#5-elle-kurulum-betik-çalışmazsa) adımlarını kullanın.

## 2. Power BI'da açma

Gerekenler: [Power BI Desktop](https://aka.ms/pbidesktopstore) (Microsoft Store, ücretsiz).

1. Power BI Desktop'ta **Dosya › Aç** ile `powerbi\Butce_Sapma.pbip` dosyasını seçin.
2. **Giriş › Verileri dönüştür › Parametreleri düzenle** ile **AyarYolu** değerini `Ayarlar.xlsx` dosyanızın tam yolu yapın. **KapanisParametresi** boş kalırsa en son kapanış kullanılır.
3. **Giriş › Yenile.** Gizlilik düzeyi sorulursa her kaynak için **Kuruluş**'u seçin.
4. **Bütçe sapması** ve **Yıl sonu ve birim maliyet** sayfaları dolar. Sayılar Excel'dekilerle aynı olmalıdır.

Desktop `.pbip` ya da TMDL için "önizleme özelliği" uyarısı verirse şu yolu izleyin: **Dosya › Seçenekler ve ayarlar › Seçenekler › Önizleme özellikleri**. Orada *Power BI Project (.pbip) save option*, *Store semantic model using TMDL format* ve *Store reports using enhanced metadata format (PBIR)* seçeneklerini açın, Desktop'u yeniden başlatın. Ayrıntı: [Power BI Desktop projeleri](https://learn.microsoft.com/power-bi/developer/projects/projects-overview).

Rapor açılmaz ama model açılırsa (görsel biçimi hatası), şu klasörü silip yeniden açın: `powerbi\Butce_Sapma.Report\definition`. Desktop boş bir raporla açılır ve model, ölçüler ve ilişkiler yerinde kalır. Bu durumu bana yazın, rapor dosyasını düzeltirim.

## 3. Her ay kullanım

| Ne zaman | Excel | Power BI |
| --- | --- | --- |
| Yeni kapanış dosyaları klasöre konduğunda | **Veri › Tümünü Yenile** | **Giriş › Yenile** |
| Belirli bir ayı görmek | Ay dilimleyicisi (Ctrl ile çoklu seçim) | Ay Adı dilimleyicisi |
| Müdürlük / bölüm / gider grubu | Dilimleyiciler | Dilimleyiciler |
| Kendi analiziniz | **Ekle › PivotTable › Bu çalışma kitabının veri modelinden** | Yeni görsel, alanları sürükleyin |

Pano yalnız **kapanış yılının kapanmış aylarını** gösterir. Bu kapsam PivotTable'larda rapor filtresiyle, Power BI'da sayfa filtresiyle sağlanır (Dönem = Bu yıl, Ay Durumu = Kapandı). Geçmiş yılları incelemek için bu filtreyi kaldırın.

## 4. Nasıl çalışır

```
Ayarlar.xlsx ─┐
maliyet/*.xlsx├─► Butce_Veri (tek tablo, 48 sütun, ~3.400 satır) ─┬─► Gider   (olgu: bölüm × kalem × ay)
Kontrol.xlsx  │        powerquery/Butce_Veri.pq                  ├─► Bölüm   (boyut)
Endeks.xlsx  ─┘                                                  ├─► Kalem   (boyut)
                                                                 ├─► Takvim  (boyut)
                                                                 ├─► Adet    (olgu: bölüm × ay)
                                                                 ├─► Ciro    (olgu: ay)
                                                                 └─► Ayar    (eşikler)
                                            powerquery/model/*.pq          │
                                                                 25 DAX ölçüsü (tools/model_tanim.py)
```

**Neden her tablo kendi sorgusu ve neden `Expression.Evaluate`?** İlk sürümde 7 model tablosu ayrı bir `Butce_Veri` sorgusuna başvuruyordu. Windows'ta gerçek Excel denemesi (8 Aralık 2026) iki sorun gösterdi: her tablo `Butce_Veri`'nin 22 bloğunun hepsini yeniden hesaplıyordu, Excel'in gizlilik denetimi (Formula.Firewall) de sorguyu kaynaklara göre bölüp ara belleği kullanamıyordu; yalnız Gider tablosu 13 dakikada bitmedi. Şimdi [`powerpivot/Model_Sorgu.ps1`](../powerpivot/Model_Sorgu.ps1) her tablo için `Butce_Veri`'yi sorgunun içine gömer ve yalnız gereken blokları bırakır (M tembel değerlendirildiği için Bölüm tablosu maliyet dosyalarını hiç açmaz). Metin `Expression.Evaluate` ile çalıştırılır; aynı denemede Gider tablosu bu yolla ~1,5 dakikada Veri Modeline yüklendi. CI, gerçek M motorunda tam olarak bu metni çalıştırıp Python sonuçlarıyla karşılaştırır.

**Yıldız şema.** Ortada sayıların durduğu olgu tablosu (Gider) yer alır. Çevresinde onu dilimlemeye yarayan boyut tabloları (Bölüm, Kalem, Takvim) bulunur. Her ilişki boyuttan olguya tek yönlü süzer: "Müdürlük = Depolama" seçimi Bölüm tablosunu daraltır, o da Gider'deki satırları daraltır. Power Query şablonundaki tablo "geniş" biçimdeydi (G1…G12 sütunları). Veri modeli "uzun" biçim ister (her ay bir satır), çünkü DAX satır toplar, sütun toplamaz. `Model_Gider.pq` bu çevirmeyi yapar: 312 geniş satırı 12 aya açar.

**Neden AyNo?** Takvimin anahtarı `AyNo = Yıl × 12 + Ay − 1`. Ardışık bir tamsayı olduğu için "bir yıl önce" yalnızca `AyNo − 12` demektir. Hazır zaman zekâsı işlevleri (SAMEPERIODLASTYEAR) günlük ve kesintisiz bir tarih tablosu ister. Bizim verimiz aylık olduğundan bu yol hem daha sade hem Excel 2016'da da çalışır.

**Boş ay kuralı DAX'ta.** Python ve makroda "bir ay boşsa toplam boş" kuralı var (sıfır saymak sapmayı olduğundan iyi gösterir). DAX'ın `SUM`'ı boşları atlar, kuralı kendiliğinden uygulamaz. Bu yüzden Gerçekleşen ölçüsü önce sayar: kapanmış bir ayda boş tutar ya da kapsamda kapanış dosyası olmayan bir bölüm varsa sonuç boş döner. Kapanmamış aylar (Kasım, Aralık) sorgu tarafında boş bırakılır. Böylece "henüz gelmedi" ile "eksik geldi" birbirinden ayrılır.

**Sütun adları neden "… Tutar"?** Power BI'da bir ölçü, aynı tablodaki bir sütunla aynı adı taşıyamaz. Sütun `Gider[Gerçekleşen Tutar]`, ölçü `[Gerçekleşen]` olur. Kullanıcı yalnız ölçüyü görür, ham sütunlar gizlidir. Bu bilinçli bir karardır: ham sütun sürüklenip toplanırsa boş ay kuralı atlanır. Power BI modeli "örtük ölçüye" de izin vermez (`discourageImplicitMeasures`).

**Tek tanım, iki ürün.** Tablolar, ilişkiler ve ölçüler tek bir dosyada durur: [`tools/model_tanim.py`](../tools/model_tanim.py). [`tools/model_uret.py`](../tools/model_uret.py) bundan Excel kurulumunun okuduğu `powerpivot/model.json` dosyasını, Power BI'ın TMDL dosyalarını, rapor sayfalarını ve [ölçü kataloğunu](OLCULER.md) üretir. Excel ile Power BI birbirinden ayrışamaz. CI, üretilen dosyaların güncel olduğunu her gönderimde denetler.

**Power BI projesi neden metin dosyaları?** `.pbix` ikili bir dosyadır; Git'te farkı görülmez, kodla üretilemez. `.pbip` (Power BI Project) aynı içeriği metin olarak tutar: model TMDL, rapor PBIR (JSON) biçimindedir. Bu sayede ölçüler kod incelemesinden geçer ve CI'da denetlenir.

### Ölçü örnekleri (tamamı: [OLCULER.md](OLCULER.md))

```dax
Önceki Yıl Gerçekleşen :=
VAR Aylar = VALUES ( Takvim[AyNo] )            -- şu an seçili aylar (ör. 2026 Ocak, Mart, Mayıs)
RETURN
    CALCULATE (
        [Gerçekleşen],
        FILTER ( ALL ( Takvim ), CONTAINS ( Aylar, Takvim[AyNo], Takvim[AyNo] + 12 ) )
    )                                           -- 12 ay öncesi: 2025 Ocak, Mart, Mayıs
```

`ALL ( Takvim )` takvimdeki bütün seçimi kaldırır. `FILTER` ise yalnız "12 ay sonrası seçili olan" ayları geri koyar. Python'daki "önceki yıl da yalnız aynı aylarla" kuralı böylece birebir uygulanır.

```dax
Önemli Sapma Sayısı :=
VAR Tutar = [Önemlilik Tutarı]
VAR Oran = [Önemlilik Oranı]
VAR Kalemler =
    FILTER (
        SUMMARIZE ( Gider, 'Bölüm'[Bölüm], Kalem[Kod] ),   -- veride var olan bölüm × kalem çiftleri
        VAR S = [Sapma]                                    -- bağlam geçişi: her çift için ayrı hesap
        VAR B = [Bütçe]
        RETURN NOT ISBLANK ( S ) && NOT ISBLANK ( B )
            && ABS ( S ) >= Tutar && ( B = 0 || ABS ( DIVIDE ( S, B ) ) >= Oran )
    )
RETURN COUNTROWS ( Kalemler ) + 0
```

Bir ölçü (`[Sapma]`), `FILTER`'ın satır bağlamı içinde çağrılınca DAX o satırı filtreye çevirir; buna **bağlam geçişi** denir. Her bölüm × kalem çifti kendi sapmasıyla değerlendirilir. Eşikler Ayarlar.xlsx'ten gelir, DAX'a sayı yazılmaz.

## 5. Elle kurulum (betik çalışmazsa)

1. Yeni bir Excel dosyası açın. **Veri › Veri Al › Diğer Kaynaklardan › Boş Sorgu › Gelişmiş Düzenleyici**'ye [`powerquery/Butce_Veri.pq`](../powerquery/Butce_Veri.pq) dosyasının tamamını yapıştırın. `AyarDosyasi` satırını kendi yolunuzla düzeltin. Sorguyu `Butce_Veri` adıyla kaydedip **Kapat ve Şuraya Yükle… › Yalnızca Bağlantı Oluştur** deyin.
2. [`powerquery/model/`](../powerquery/model/) klasöründeki 7 sorgu için aynı işlemi yapın. Ad olarak dosya adındaki `Model_` önekini atın: `Gider`, `Bölüm`, `Kalem`, `Takvim`, `Adet`, `Ciro`, `Ayar`. Her birinde **Kapat ve Şuraya Yükle… › Yalnızca Bağlantı Oluştur** seçin ve **Bu veriyi Veri Modeline ekle** kutusunu işaretleyin.
3. **Veri › Veri Modelini Yönet** (Power Pivot penceresi) › **Diyagram Görünümü**'nde [OLCULER.md › İlişkiler](OLCULER.md#ilişkiler-hepsi-çoktan-bire-tek-yönlü-filtre) listesindeki 6 ilişkiyi sürükleyerek kurun.
4. **Power Pivot › Ölçüler › Yeni Ölçü** ile [OLCULER.md](OLCULER.md)'deki ölçüleri **sırayla** ekleyin. Her ölçü kendinden önce eklenenleri kullanır.
5. **Ekle › PivotTable › Bu çalışma kitabının veri modelinden** ile kendi panonuzu kurun.

## 6. Doğrulama: neler otomatik, neler elle

| Ne | Nasıl | Nerede |
| --- | --- | --- |
| Model sorguları doğru tabloyu üretiyor mu | Gerçek M motoru (PQTest) ile çalıştırılıp Python benzetimiyle hücre hücre karşılaştırılır (en son kapanış · direktörlük; 2026-09 · Depolama) | CI, Windows |
| Ölçülerin anlamı Python motoruyla aynı mı | Ölçülerin Python karşılığı, motorun yıl sonu tahmini, yıllık bütçe ve 150 önemli sapmasıyla (bölüm bölüm) aynı | `python/tests/test_model.py` |
| DAX yalnız var olan alan ve ölçülere başvuruyor mu | Ölçü metinleri taranır; tanımsız sütun ya da sırası gelmemiş ölçü testi düşürür | `python/tests/test_model.py` |
| TMDL okunabiliyor mu | Microsoft'un kendi kütüphanesi (TOM) ile okunur, yazılır, yeniden okunur; ölçüler model.json ile aynı | CI, Windows (`tools/pbi/TmdlDogrula`) |
| Rapor JSON'u geçerli mi | Microsoft'un yayımladığı PBIR şemalarıyla doğrulanır; görsellerin kullandığı her alan modelde var | CI (`tools/pbi/pbir_dogrula.py`) |
| **DAX gerçekten aynı sayıyı veriyor mu** | **Elle:** Excel ve Power BI'da [MODEL_BEKLENEN.md](MODEL_BEKLENEN.md) tablosuyla | Windows, kullanıcı |

Son satırın elle yapılmasının nedeni şu: DAX motoru yalnız Excel'in ve Power BI'ın içinde çalışır, CI'da (Linux ya da Windows sunucusunda) çalıştırılamaz. Bu yüzden ölçülerin anlamı otomatik denetlenir, DAX'ın bu anlamı doğru uyguladığı ise bir kez gerçek programda görülür.

## 7. Bilinen sınırlar

- **Modelde olmayanlar:** endeksli birim maliyet ve reel iyileşme, revizyon listesi, trend (üst üste aleyhte), açıklama takibi, kontrol mutabakatı. Bunlar Python / makro / Power Query raporlarında kalır; model serbest analiz içindir.
- **Excel'de sıralama:** Power Pivot'ta "sütuna göre sırala" kodla atanamaz. Excel panosu bu yüzden `Ay Sıralı` ("01 Ocak") sütununu kullanır. Power BI'da `Ay Adı` ay numarasına göre sıralanır.
- **Yenileme süresi:** Her model tablosu kaynakları kendisi okur; maliyet dosyalarını yalnız Gider ve Adet okur. Klasörde çok ay varsa yenileme uzar.
- **Ayarlar yolu ve kapanış kurulumda sabitlenir:** Sorgular `Expression.Evaluate` içinde tek metin olduğu için Power Query düzenleyicisinde adım adım değiştirilemez. Ayarlar dosyasının yeri değişirse betiği yeniden çalıştırın (eski dosyayı silin ya da `-Cikti` ile yeni ad verin).
- **Power BI raporu kodla üretildi:** İlk açılışta Desktop doğrular ve gerekirse dosyaları kendi biçimine çevirerek kaydeder. Bu normaldir. Değişiklikleri `tools/model_uret.py` yeniden üretirken ezer, bu yüzden kalıcı rapor değişikliğini üreticide yapın.

## 8. Öğrenme notları

- **Olgu ile boyut ayrımı:** Sayıların durduğu tablo (Gider) ile ona bakmanın yollarını tutan tablolar (Bölüm, Kalem, Takvim) ayrılır. Boyut tablosunda her anahtar bir kez geçer (ilişkinin "1" tarafı). Bu tekillik CI'da da test edilir.
- **Filtre bağlamı:** PivotTable'ın her hücresi ayrı bir filtreyle hesaplanır (ör. Müdürlük = Depolama, Ay = Mart). Ölçü bu filtreyi görür. `CALCULATE` filtreyi değiştirmenin tek yoludur.
- **Satır bağlamı ve bağlam geçişi:** `FILTER`, `SUMX` gibi işlevler satır satır dolaşır. Satır içinde bir ölçü çağrılırsa satır filtreye dönüşür (Önemli Sapma Sayısı örneği).
- **Şöyle daha iyi olur:** Gerçek kurum verisinde Takvim'i ayrı bir "tatil / iş günü" bilgisiyle zenginleştirmek, günlük maliyet ve işlem adedi analizine yol açar. Bu da birim maliyeti iş günü başına anlatmayı sağlar.
- **Burada bir test daha yapalım:** Örnek veride hiç boş ay yok. Kendi verinizde bir bölümün bir ayını boşaltıp yenileyin. O bölümün ve üst müdürlüğün Gerçekleşen'i boşalmalı, diğer müdürlükler etkilenmemeli.
