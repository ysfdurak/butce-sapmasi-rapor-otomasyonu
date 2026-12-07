# Windows canlı kabul kontrolü

Kutular Windows'ta kullanıcı tarafından işaretlenmek üzere bilerek boştur. Örnek `Ayarlar.xlsx`, Ekim 2026 kapanışı ve Ocak–Ekim aylarıyla deneyin; beklenen değerler [Başlangıç](BASLANGIC.md#beklenen-demo-değerleri) sayfasındadır.

## V5 — iki sürüm için ortak

- [x] Rapor klasöründe beş dosya var; her dosya **Yönetici Özeti** sayfasıyla açılıyor ve tek sayfa (yatay) PDF olarak yazdırılabiliyor. *(7 Aralık 2026, Windows Excel makrosuyla üretilen İngilizce rapor, dosyadan denetlendi: 5 dosya, ilk sayfa Executive Summary, yatay ve sayfaya sığdır ayarlı. PDF'e yazdırma elle denenmedi.)*
- [x] Genel raporda Önemli Sapmalar 150 satır (75 aleyhte); ilk satır Toplama / Ücret giderleri, −20.764.946,98 TL, **Lehte** (yeşil). *(7 Aralık 2026: 150 satır + eşik dipnotu, 75 Unfavourable, ilk satır Toplama / Ücret giderleri −20.764.946,98 Favourable.)*
- [x] Depolama müdürlük dosyasında Önemli Sapmalar'ın **Açıklama durumu** sütunu `Açıklama gerekli`; Giderler'deki ilgili açıklama hücreleri turuncu. Bir hücreye açıklama yazınca durum `Açıklandı` oluyor. *(7 Aralık 2026, dosyadan: 75 satır "Explanation required", Expenses'te 75 turuncu hücre, durum formülü hücre doluysa "Explained" yazar. Hücreye elle yazma denenmedi.)*
- [x] Yıl Sonu Tahmini direktörlük satırı: yıllık bütçe 4.108.586.425,59; tahmin 4.117.030.835,77; aylık ortalama gidiş 4.139.260.068,37. *(7 Aralık 2026: üç değer birebir aynı.)*
- [x] Hacim ve Birim Maliyet direktörlük satırında hacim etkisi + birim maliyet etkisi = gerçekleşen − bütçe (8.444.410,18). *(7 Aralık 2026: 55.686.819,31 + (−47.242.409,13) = 8.444.410,18.)*
- [x] **Kalem Ayrıntısı** (V5.6, makro): Gider kodu filtresinde 1 seçilince görünen satırların toplamı gerçekleşen 845.437.105,52, bütçe 843.367.397,13, hacim etkisi 13.648.730,22, birim maliyet etkisi −11.579.021,83, köprü farkı 0,00. Bölüm filtresi Giriş, kod 3: hacim −1.760.939,53, birim maliyet 1.879.419,62. *(7 Aralık 2026, sayfa verisinden süzülerek: tüm değerler birebir, köprü farkı 0. Excel filtresiyle elle denenmedi.)*
- [x] **Kalem Ayrıntısı** (Power Query şablonu): `B3`=1, `B4`=Tümü iken özet yukarıdaki değerlerle aynı; `B4`=Giriş, `B3`=3 iken aylık kaynak tablosunda 10 ay var. *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, gerçek Power Query motoru, örnek veri: B3=1, B4=Tümü: 843.367.397,13 / 845.437.105,52 / 13.648.730,22 / −11.579.021,83, köprü 0; B4=Giriş, B3=3: hacim −1.760.939,53, birim maliyet 1.879.419,62, aylık kaynak tablosunda Ocak–Ekim 10 ay.)*
- [ ] Ayarlar.xlsx'te `onemlilik_tutari` 250.000 ve `onemlilik_orani` 0,05 yapınca önemli sapma sayısı artıyor; `onemlilik_orani` 10 yapınca açık hata mesajı çıkıyor.
- [ ] Bir maliyet dosyasında bir tutarı metin olarak (`'1.234,56`) yazın: Kontrol ve Revizyon › Uyarılar'da hücre adresiyle "sayıya çevrildi" uyarısı var ve toplam değişmiyor.
- [ ] Maliyet dosyasının en üstüne iki satır ekleyin: uyarıda `BF61` / `EZ60` önerisi görünüyor.
- [ ] Bir açıklamayı onaylayın: Açıklama Durumu sayfasında Son işlem, İşlemi yapan (Windows kullanıcınız) ve İşlem zamanı dolu.
- [ ] 21'den fazla rapor üretince girdi arşivinde en fazla 20 çalışma kalıyor.

- [x] Raporun ikinci sayfası **Pano**: filtreler Tümü iken gerçekleşen 3.449.383.390,31. Müdürlük = Depolama ve Gider grubu = Personel Giderleri seçince gerçekleşen 500.718.327,50, bütçe 415.183.233,99. Grafikler filtreyle değişiyor. *(7 Aralık 2026: Tümü 3.449.383.390,31; `_Pano Veri`den Depolama + Personel Giderleri 500.718.327,50 / 415.183.233,99; formül "All"ı joker yapıyor. Açılır listeden seçip grafik değişimi elle denenmedi.)*

## Makrosuz Power Query yolu

- [x] [Rehberdeki](POWER_QUERY.md) adımlarla sorgu şablonun `Veri!$A$1` hücresine yükleniyor; Kontrol Paneli'nde veri satırı > 0. *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, gerçek Power Query motoru, örnek veri: Boş Sorgu › Gelişmiş Düzenleyici; sorgu `Butce_Veri.pq`'yi diskten okuyup `Expression.Evaluate` ile çalıştırdı (elle yapıştırmayla aynı kod, yalnız AyarDosyasi yolu değişti), gizlilik sorusu çıkmadı; Kapat ve Şuraya Yükle › `=Veri!$A$1`: 3.379 satır, kapanış Ekim 2026, 96 uyarı, 150 önemli sapma (makro raporuyla aynı), doğrulanamayan kontrol 0. İlk açılışta Power Query ".NET yükleniyor" ile ~1 dk bekledi.)*
- [x] Genel Özet direktörlük toplamı (Ocak–Ekim): gerçekleşen 3.449.383.390,31, bütçe 3.440.938.980,13. *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, gerçek Power Query motoru, örnek veri: 3.449.383.390,31 / 3.440.938.980,13 birebir.)*
- [x] Kapsam = Depolama, ay seçimi değiştirilince tüm sayfalar yenilemeden güncelleniyor; Pano grafikleri değişiyor. *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, gerçek Power Query motoru, örnek veri: Kapsam Depolama: önemli sapma 150→75, uyarı 96→24; "Yalnız kapanış ayı": yalnız Ekim, Genel Özet yalnız Depolama bölümleri ve toplamı (113.780.876,61), Pano aynı değerlerle güncellendi; yenileme gerekmedi.)*
- [ ] Yeni ay dosyası klasöre konup **Tümünü Yenile** yapılınca kapanış ayı ve Revizyonlar güncelleniyor.

## Excel makro

- [ ] `Kurulum.vbs` Türkçe mesajlarla `Butce_Kontrol_Makro_V5.xlsm` oluşturuyor. Tekrar çalıştırınca "güncelle" seçeneği yedek alıp modülleri değiştiriyor; panel seçimleri ve yorumlar korunuyor.
- [x] Alt+F11 › Debug › Compile VBAProject hatasız; on beş modül (MakroAnaliz, MakroSurum, MakroKonum, MakroDil ve MakroDilSozluk dahil) yüklü. *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, elle kurulumla: 15 modül derlendi, sentetik test 188/188.)*
- [x] **Sentetik hesap testi** tüm kontrolleri geçiriyor (V5 analiz değerleri dahil). *(7 Aralık 2026, Windows 11 + Microsoft 365 Excel, elle kurulumla: 15 modül derlendi, sentetik test 188/188.)*
- [x] **İngilizce (V5.8, 7 Aralık 2026 Windows 11 + Microsoft 365 Excel'de Claude denedi, elle kurulum yoluyla):** 15 modül derlendi; sentetik hesap testi 188 kontrolden geçti; "English / Türkçe" düğmesi dili değiştiriyor; panel ve Çalışma Merkezi düğmeleri, ay listesi, iletiler ve rapor sayfaları İngilizce. Denemede bulunup düzeltilenler: düğme yazıları ve ay listesi çevrilmiyordu (T() eksikti), sentetik test iletisi Türkçe kalıyordu, "Kalem Ayrıntısı" sayfa adı ve birkaç başlık (Aylar…, Sonra TL, Yeni kaynak, Birim, Kaynak dosya, "… toplamı") çevrilmiyordu, dil düğmesi ve ay listesi Kaynaklar notunun üstüne biniyordu. Kalan Türkçe yalnız veri (bölüm, gider adları) ve gösterge adıyla kurulan "Seçili dönem <gösterge>" başlığı.
- [x] **Türkçeye dönüş (7 Aralık 2026, Windows 11 + Microsoft 365 Excel, Claude denedi):** Düğmeye ikinci kez basınca bilgi iletisi Türkçe geldi; Kontrol Paneli ve Çalışma Merkezi düğmeleri ile ay listesi Türkçeye döndü; seçili aylar (Ocak–Ekim) korundu.
- [x] İngilizcede Rapor oluştur: sayfa adları İngilizce (Expenses, Executive Summary…); Genel Özet ve Giderler toplamları Türkçe raporla aynı (3.449.383.390,31 TL); Pano filtreleri ("All") ve formüllü sütunlar (Favourable/Unfavourable) çalışıyor; grafikler boş değil. Süreyi not edin (çeviri yüz binlerce formülü dolaşır). **7 Aralık 2026, Windows 11 + Microsoft 365 Excel (Claude):** 5 dosya, sayfa adları İngilizce (Executive Summary, Dashboard, General Summary, Expenses, Line Detail…); 3.449.383.390,31 TL Executive Summary, Dashboard, General Summary, Year-end Forecast, Volume and Unit Cost ve Line Detail'de; Dashboard filtreleri All, yön formülü Favourable/Unfavourable/On budget (Türkçe kalan formül yok), Dashboard'da 2, Trend'de 1 grafik. İki İngilizce çalıştırma hücre hücre aynı (fark yalnız arşiv klasörü yolu ve zaman). **Süre değişken:** öğleden sonra 43 sn (genel rapor 13 sn, müdürlük başına ~7 sn); akşam aynı veriyle iki kez ~7,5 dk (genel 2–4 dk, müdürlük ~45–60 sn). Dizüstü büyük olasılıkla pildeydi; prize takılıyken bir kez daha ölçülmeli. Bulunan: panel durum satırı İngilizcede "Tamamlandı. 5 dosya; 96 uyarı." diye Türkçe kalıyordu (sözlükte iki sayılı şablon yoktu); düzeltildi ve `vba_araclari.py kontrol` artık sayıyla birleştirilen durum iletilerinin şablonunu arıyor.
- [ ] İngilizce müdürlük raporlarına açıklama yazıp Açıklamaları birleştir: birleşik dosya İngilizce, "Cost Line Explanations" sayfası açıklamaları içeriyor. Python'un ürettiği İngilizce raporlarla da deneyin.
- [ ] Türkçe Excel'de Genel Özet ve Giderler'in renkli sapma biçimleri hatasız uygulanıyor.
- [ ] Rapor sırasında bir hata oluşturun (ör. çıktı klasörünü silin): hata mesajından sonra Excel otomatik hesaplama ve ekran güncellemesi geri gelmiş.
- [ ] Çalıştırma Geçmişi'nden bir satırı yeniden üretin: paneldeki yıl/ay seçimi değişmeden kalıyor.
- [ ] Yorum akışı: [Açıklamalar](YORUM_KULLANIMI.md) sayfasındaki 10 yorumluk senaryo; taslak sütunu G. Kaydedip kapatıp açınca onaylar ve geçersiz kararları korunuyor.

## Python dashboard

ZIP'i tamamen çıkarıp Baslat.bat ile açın. Standart başlangıç Ekim 2026, Ocak–Ekim, bütün bölümlerdir. Python kurulu değilken Baslat.bat kurulum seçeneklerini Türkçe açıklıyor.

- [ ] Personel grafik başlıkları kaynak Excel'deki ilk dört adla, işlem tablosu/kart adı beşinci satır başlığıyla eşleşiyor. Aynı satırın bölüm bazında adı farklıysa tek bölüm seçiminde doğru ad görünüyor.
- [ ] Kaynaklar'da ayar Excel'ini ve üç kaynak konumunu Gözat ile seç. Konumları kaydet ve yenile sonrasında yedek yolu gösteriliyor; kapatıp açınca aynı yollar korunuyor.
- [ ] Kaynaklar penceresinde yedi bölüm eşleştirme alanı, ana gider grupları, gider birleştirmeleri ve ortak sayfa kayıtlarının tamamı görünüyor.
- [ ] Ayara yeni bölüm/müdürlük ekleyip kaynak sayfasını tamamla; yenileyince yeni kayıt Tümü kapsamına giriyor. Silme ve ad değiştirme de listeye yansıyor. Eşleştirmesiz kaynak adı açıkça uyarılıyor.

- [x] İlk ekranda 7 sayfa ve 6 ortak listbox var; kartlar 3.440,94 / 3.449,38 / −8,44 / −%0,25 gösteriyor. Tutarlar milyon TL. *(7 Aralık 2026, aynı Python uygulaması gerçek Chromium'da otomatik gezildi (Linux; Windows'a özgü kısım yok): 7 sayfa, 6 ortak filtre, kartlar 3.440,94 / 3.449,38 / −8,44 / −%0,25, milyon TL.)*
- [x] Ortak listelerde seçim yapıp sayfa değiştirince seçim korunuyor. Ocak/Mart/Mayıs için gerçekleşen 913,19 ve bütçe 1.094,64 milyon TL. *(7 Aralık 2026, aynı Python uygulaması gerçek Chromium'da otomatik gezildi (Linux; Windows'a özgü kısım yok): Ocak/Mart/Mayıs → gerçekleşen 913,19, bütçe 1.094,64; Personel'e gidip dönünce seçim ve kartlar aynı.)*
- [ ] 2025 + 2026 seçince genel kartlarda yalnız gerçekleşen var. İşlem/Bölüm Analizi tablolarında 2026'nın bütçe metrikleri duruyor.
- [ ] Genel çizgi grafiğinde her ay kendi değerini gösteriyor. Alt/üst sınır ve +/−/↑/↓ çalışıyor; uzun grafik yatay kayıyor.
- [ ] Personel 4 ayrı grafik. Bütçe çizgi, gerçekleşenler farklı yıl renkleriyle sütun. Sayılar ondalıksız. Çok yıl seçince grafik genişliyor.
- [ ] İşlem adedinde yıllar +/− ile açılıyor; geçen yıl değişimi mevcut. Başlangıç gerçekleşen 69.216.031, bütçe 67.920.000.
- [ ] Detay Durum ana giderleri + ile açıyor, toplam en altta; halkada yalnız yüzdeler var. 2024/2025/2026 seçip gider gerçekleşeninin üzerine gelince o giderin üç yıllık çizgisi görünüyor.
- [ ] Bölüm gider tablosunda milyon TL birimi açık, müdürlük toplamı kendi bölümlerinden sonra geliyor.
- [ ] BM genel iyileşme −%1,52. BM yerel bölümünde yalnız Giriş seçilince ağırlık %100, iyileşme yaklaşık −%0,93; genel kart değişmiyor. *(7 Aralık 2026, Chromium'da: genel iyileşme −%1,52 ve Giriş satırı −%0,93 doğru. Yerel bölümde yalnız Giriş seçme etkileşimi denenmedi; madde açık.)*
- [ ] OPEX yerel bölümünde yalnız Tartım seçince kendi tablosu daralıyor; BM'nin Giriş seçimi korunuyor. Üst ortak filtreler değişmiyor.
- [x] Öncelik sayfasında brüt aşım 230,82 milyon TL, 9 aşan bölüm, 234 kayıt, ilk beş payı %23,56. *(7 Aralık 2026, aynı Python uygulaması gerçek Chromium'da otomatik gezildi (Linux; Windows'a özgü kısım yok): 230,82; 9 bölüm; 234 kayıt; %23,56.)*
- [ ] İlk aşım kaydına açıklama yazıp Seçimi kaydet; uygulamayı kapat/aç. Aynı ay kümesinde açıklama ve seçim korunuyor; başka ay kümesinde o açıklama taşınmıyor.
- [ ] Rapor oluştur'da masaüstünde seçtiğin klasöre 5 Excel kaydediliyor; tam klasör yolu doğru. Aynı ay kümesinde yazdığın açıklama müdürlük ve genel dosyaya taşınıyor.
- [ ] Açıklama yükle ile ornek/aciklama klasöründeki dört müdürlük dosyası seçilince 24 açıklama alınıyor; yanlış ay kümesinde reddediliyor.
- [ ] Doğrulama/revizyonda 26 değişiklik, bölüm ve alt gider adlarıyla görünüyor.
- [ ] Kendi kaynak kopyalarında yeni bölüm/müdürlük ekleyip Kaynakları yenile; listeler, satırlar ve rapor sayıları otomatik artıyor.
- [ ] 2027 kaynaklarıyla kapanışı 2027 seçince bütçe 2027, önceki yıl 2026 oluyor; konumları sağa kayan ciro/bütçe/endeks okunuyor.
- [x] Pencereyi daraltınca kartlar ve tablolar kullanılabilir; taşan tablolar kendi içinde kayıyor. *(7 Aralık 2026, aynı Python uygulaması gerçek Chromium'da otomatik gezildi (Linux; Windows'a özgü kısım yok): 390 px genişlikte sayfada yatay taşma yok (0 px). Windows'ta pencere daraltma elle denenmedi.)*

Son iki veri senaryosu için tüm kaynakların tarihleri/dosya dönemleri/eşleştirmeleri birbiriyle tutarlı olmalı.
