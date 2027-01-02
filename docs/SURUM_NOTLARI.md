# Sürüm notları

## Sıradaki sürüm

- **Demo telefonda daha hızlı açılır (tarayıcı demosu):** Sayfanın ilk görüntüsü üç betiğin sırayla inmesini bekliyordu; İngilizce sözlük Türkçe açılışta da iniyordu. Yerel ölçümde (yavaş 4G kısıtlaması) ilk görüntü Türkçede 3,4 → 1,5 sn, İngilizcede 3,3 → 1,6 sn. İngilizce açılışta ilk görüntü de İngilizce. Bilgisayarda İngilizce açılan demo artık İngilizce örnek setle başlar (önceden Türkçe örnek çevrilerek gösteriliyordu; telefonda zaten böyleydi); dil değiştirince aynı sekmede açıklamalar kaybolmaz. Hesaplar değişmedi. **Koruma:** `tools/demo-acilis-kontrol.mjs`, `tools/demo_tarayici_test.py`.
- **Geçmişteki tarih okunuyor (makro 5.11.9):** Çalıştırma Geçmişi'nde başlangıç zamanı `46385,49` gibi sayı görünüyordu; artık `29.12.2026 11:40` yazar. Eşleştirme Kaydı'ndaki son onay da aynı. Güncelleme eski satırları da düzeltir. **Koruma:** `tools/test_vba_araclari.py`. **Sınır:** düzeltilmiş hâl gerçek Excel'de henüz açılmadı.
- **`Kurulum.vbs` iletisi:** Kurulum Çalışma Merkezi sayfasında bitiyor, ileti ise Kontrol Paneli'ndeki düğmeyi söylüyordu; artık önce o sayfaya geçileceğini yazar.
- **Metin yazılmış "0.500" yarım okunur, 500 değil (Python, Power Query, makro 5.11.8):** Sıfırla başlayan sayı binlik grubu olamaz. Kaynağında metin olarak duran `0.500` ya da `-0.125` olan raporda toplam değişir; `1.234` eskisi gibi bin iki yüz otuz dörttür, sayı biçimindeki hücreler hiç değişmez. İngilizce ayarda `0,500` okunamayan tutar olarak Kontrol sayfasında yazar. **Koruma:** `python/tests/test_analiz.py` (0,000–0,999 arası bin değer iki yazımla), Power Query eşitliği `tools/pqtest/metin_sayi.py`.
- **Eksi toplamın eksisi yazar (Python, Power Query, makro 5.11.9):** İade ya da yansıtma ağırlıklı kapsamda Yönetici Özeti −779,9 mn TL'yi "Gider 779,9 mn TL" yazıyor, geçen yıla göre artışı "azalış" gösteriyordu (kartlar doğruydu). Kalıptaki Power Query şablonunu yenileyin. **Koruma:** `python/tests/test_analiz.py` `NegativeTotalTests`.
- **Makro düğmeleri ekranda durur (makro 5.11.10):** "İnceledim, kaydet", "Düzeni doğrula ve kaydet", çalıştırma geçmişinin ve Çalışma Merkezi'nin sağdaki düğmeleri geniş sütunların arkasında kalıyor, dizüstü ekranında görünmüyordu. Hepsi artık solda, tablonun üstünde. Eşleştirme İncelemesi'nde başlık satırı aşırı yüksek açılmıyor. **Koruma:** `tools/vba_araclari.py` `button_place_checks`.
- **İki sekmede açıklama ezilmiyor:** Aynı kalemin açıklaması öteki sekmede değiştiyse kayıt durur ve söylenir. Pencereyi yeniden açınca güncel açıklama ve kaydedilmeyen metniniz birlikte görünür. **Koruma:** `python/tests/ekran/iki_sekme_aciklama_testi.py`.
- **Kayıtlı görünüm İngilizce ekranda da açılır:** "Personel" ya da "Ocak" adlı görünümün adı çevriliyor, görünüm açılmıyor ve silinmiyordu. **Koruma:** `python/tests/ekran/gorunum_adi_testi.py`.
- **Aynı anda kaydedilen görünümler kaybolmuyor.** **Koruma (ikisi):** `python/tests/test_dashboard.py` `HTTPTests`.

## V5.12.2 — 30 Aralık 2026 (yeni şirket tanıtma ve açılış)

- "Yeni şirket tanıt" penceresinde klasör adresi elle yazılınca "Dosyaları tara" ve "Örnek şirketle dene" düğmeleri çalışmıyordu; düzeldi. "Gözat" ile seçenler etkilenmiyordu.
- Veriler gelmeden bir düğmeye basınca ekranda İngilizce teknik bir hata yazıyordu. Artık verilerin hazırlandığını ya da okunamadığını söyler.
- Hesaplar, raporlar ve makro değişmedi.

## V5.12.1 — 28 Aralık 2026 (metin yazılmış eksi tutarlar)

- **Eksi tutar artıya çevrilmiyor (Python, Power Query, makro 5.11.7):** Kaynakta metin olarak duran `(1.000,50)`, `2.500,25-` ve tipografik eksili `−750,10 TL` artık eksi okunur. Önceki sürümde `(250)` gibi bir iade ya da düzeltme gidere eklenebiliyordu. Etkisi: kaynağında metin yazılmış eksi tutar olan raporlarda toplam değişir; sayı biçimindeki tutarlarda değişmez. Çevrilen hücreler eskisi gibi Kontrol ve Revizyon sayfasında yeriyle yazılır. **Koruma:** `python/tests/test_eksi_yazimi.py`, `tools/pqtest/metin_sayi.py`, makronun sentetik hesap testi. **Gerçek Excel denemesi:** sentetik test 198/198, beş rapor beklenen tutarlarla aynı.

## V5.12.0 — 24 Aralık 2026 (yeni sürüm haberi, okunur yönetici özeti, baştan sona İngilizce)

- **Yeni sürüm haberi (Python, makro 5.11.6):** İndirilen paket yenisi çıkınca haber vermiyordu. Python sürümü açılışta bir kez sorar; izin verilirse haftada bir GitHub'dan yalnız sürüm numarasını okur ve ekranın üstünde ince bir şerit gösterir ("İndirme sayfasını aç", "Daha sonra", "Bu sürümü atla"). İzin yoksa ağa çıkmaz, internet yoksa sessiz kalır. Makrodaki **Yeni sürüm var mı?** yalnız indirme sayfasını açar; internete bağlanan makro kurumun güvenlik yazılımına takılabilir. Kurum `guncelleme.json` ile ikisini de kapatır. **Sınır:** Power Query şablonunda haber yok; makro düğmesi gerçek Excel'de henüz denenmedi. **Koruma:** `python/tests/test_guncelleme.py`.
- **Sayfa dosyaları sıkıştırılıp gönderilir (Python):** Yerel sunucu metin yanıtlarını gzip ile verir, açılış kısalır. **Koruma:** `python/tests/test_sikistirma.py`.
- **Pano grafiği donmuş satırlara binmiyor (Python, makro 5.11.5):** Aylık grafik donmuş ilk yedi satırdan başlıyor, bölme çizgisi grafiğin üstünden geçiyor ve sayfa kayınca grafik kesiliyordu. Grafikler artık bölmenin altında. **Koruma:** `test_analiz.py`.
- **Yönetici özeti: sütunlar tutarla orantılı (Python, Power Query, makro 5.11.4):** Excel yakın değerlerde ekseni sıfırdan başlatmıyordu; 358 mn, 393 mn'nin üçte biri gibi görünüyordu. Özet ve Pano sütunları sıfırdan başlar. Tek ay seçilince iki sütun bütün sayfayı kaplamıyor (Python, makro). Cümle "Sayım bütçeyi aştı" derken kalem tablosu "Yok" yazıyordu; artık "Önemlilik eşiğini aşan kalem yok" yazar. Power Query şablonunda bu yazı gerçek Excel'de yarım kalıyordu; başlık satırına alındı. **Koruma:** `test_grafik_yerlesimi.py`. Hesaplar değişmedi.
- **Yüzde tek türlü, üst düğmeler sayfanın içinde (Python, tarayıcı demosu):** Aynı ekranda "(%20,54)" ile "-0,25%" yan yana yazıyordu; Türkçede işaret artık hep önde (-%0,25), İngilizcede sonda (-0.25%). 1280 pikselde "Rapor oluştur" düğmesi sayfa kenarını aşıyordu; sığmayan düğme sırası başlığın altına iner. **Koruma:** `python/tests/test_arayuz_grafik.py`. (Portföy denetimi BUT-05.)
- **Belgeler koda uyduruldu, İngilizcede iki yıl yer değiştirmiyor:** README ve DOGRULAMA'daki eski test sayısı kalktı; VERI_VE_HESAP makronun uyarı sayımını doğru anlatıyor (5.10.6'dan beri üç sürüm aynı). İngilizce arayüzde önceki yılı olmayan kaynakta "no previous-year (2026) cost for 2025" yazıyordu. **Koruma:** `python/tests/test_belge.py`. (Portföy denetimi BUT-04.)

Gerçek Excel'de iki dilde yapılan denemenin (23 Aralık 2026) düzeltmeleri. Hesaplar değişmedi: Power Query şablonunda 81.951 sayı iki dilde birebir aynı, toplamlar beklenenle eşit.

- **Komut satırı müdürlerin açıklamalarını silmiyor (Python):** Aynı komut aynı klasöre ikinci kez çalıştırılınca raporlar uyarısız yenileniyor, içine yazılmış açıklamalar gidiyordu. Artık durur ve nedenini söyler; bilerek üzerine yazmak için `--uzerine-yaz`. `--cikti` adına uzantı yazılmazsa `.xlsx` eklenir. Uygulama penceresi zaten her seferinde yeni klasör açar.
- **"1,234" sessizce bin kat küçük okunmuyor (Python, makro 5.11.3):** Metin olarak yazılmış ve virgülden sonra üç hanesi olan tutar yine ondalık okunur, ama hangi hücrelerde olduğu ayrı bir uyarıyla yazılır. Ayar dosyası İngilizceyse binlik sayılır, uyarı çıkmaz. **Sınır:** Power Query şablonu bu uyarıyı henüz vermez.
- **İngilizce kullanım baştan sona İngilizce (Python, Power Query, makro 5.11.2):** Rapor başlıkları İngilizceydi; ayar dosyası, örnek bölüm ve gider adları, makronun panel sayfaları ve şablonun bazı sayfaları Türkçe kalıyordu.
  - **Örnek set:** `python/ornek_en` ve `makro/ornek_en` (Settings, Control, Index, costs…); sayılar Türkçe örnekle aynıdır. Üretim: `python tools/ornek_en.py`.
  - **Ayar dosyası ve kaynaklar iki dilde okunur:** sayfa, sütun, kod ve kaynak başlıkları (Budget, Opex Total…). Var olan Türkçe dosyalar değişmeden çalışır. Bölüm ve gider adları veridir, çevrilmez.
  - **Makro:** dil düğmesi panel sayfalarının adlarını ve etiketlerini de çevirir; örnek seçiliyse o dilin örneğine geçer. İngilizcede dosya ve klasör adları da İngilizcedir (Reports_, Division_).
  - **Power Query:** İngilizce şablonun kendi sorguları var (`Budget_Data.pq`, `Budget_Explanations.pq`).
  - **Gerçek Excel'de iki dilde denendi (makro 5.11.2):** 22.824 sayı aynı, yalnız okunan dosyaların boyutu farklı. Dil değişince ve rapor bitince bulunduğunuz sayfada kalırsınız; kurulum bitince geçersiz kalan notlar kalkar; sütun genişleyince düğmeler esnemez.
  - **Düzeltilen hata:** İngilizce şablonda "Original budget" seçimi etkisizdi, güncel bütçeyi gösteriyordu; onaylı açıklamalar da rapora geçmiyordu.
  - **Koruma:** `python/tests/test_ingilizce.py` (görünen her hücrede Türkçe arar, üç sürümün sözlüğü aynı mı), `tools/pq_dil.py --dogrula` (iki dilde her formül, seçimlerle), `tools/vba_araclari.py kontrol` (her panel metninin İngilizcesi var mı), PQTest'te İngilizce senaryolar.
- **Grafiklerde ay adları ve tutarlar görünür (Python raporu, Power Query şablonu):** Gerçek Excel'de eksen yazıları hiç çıkmıyordu; LibreOffice gösterdiği için testte görünmüyordu. Şablonda önceki yıl çizgisi boş aylarda sıfıra inmiyor. **Koruma:** `python/tests/test_grafik_yerlesimi.py`.
- **İngilizce Power Query şablonu pakette:** Belgede bağlantısı vardı ama dosya depoda ve pakette yoktu. Kalan Türkçe metinler ve ay adları çevrildi. **Koruma:** aynı test + `tools/pq_dil.py --dogrula`.
- **Yönetici Özeti baştan çizildi (Python, Power Query, makro 5.10.6):** Sayfa iki sütunluk bir sayı listesiydi. Şimdi üstte sonucu söyleyen üç cümle, dört kart ve etiketli üç grafik (aylara göre gider, bütçeden en çok ayrılan bölümler, gider grupları) var; kalem tabloları ve tam tutarlı göstergeler altta. Bütün göstergeler yerinde, değer artık D sütununda. Power Query şablonunda kalem tablosu tek ve en altta, çünkü satır sayısı seçimle değişir. **Koruma:** `test_analiz.py` grafik verisinin toplamını göstergeyle karşılaştırır.
- **Makro raporunda uyarı sayısı Python ile aynı:** Makro, geçmiş kapanış dosyası olmadığını söyleyen bilgi satırlarını da sayıp 96 yazıyordu, şimdi 0. İngilizce Pano'da ay adları tarihe dönmüyor. **Koruma:** `tools/vba_araclari.py kontrol`.
- **Üst üste aleyhte giden kalemler gerçek Excel'de boş geliyordu (Power Query şablonu):** Seri uzunluğu formülü dosyadan açılınca dizi olarak hesaplanmıyor, sayı hep 0 çıkıyordu (Python'da 7). Dizi formülü olarak yazıldı. Gerçek Excel'in hesapladığı 114.080 hücre beklenenle bire bir. **Koruma:** `test_powerquery.py`.
- **Pano ve Trend grafiklerinde veri etiketi var:** Her çubukta tutar yazar (büyük tutarlar mn TL), değer ekseni ve kılavuz çizgileri kalktı. Pano'daki önceki yıl çizgisi etiketsiz: etiketleri çubuklarınkinin üstüne biniyordu, tutarı yandaki tabloda. **Koruma:** `test_analiz.py` etiketi olmayan çubuğu yakalar.
- **İngilizce makro raporu hızlandı (makro 5.10.5):** Beş rapor 183 saniyeden 50 saniyeye indi (Türkçesi 36 saniye); aynı metin bir kez çevrilir. Birim Maliyet'te Türkçe kalan başlık çevrildi.

## V5.11.0 — 23 Aralık 2026 (farklı şirket program içinde tanıtılır, gerçek enflasyonlu örnek veri)

- **Tanımlar ekranı: başka bir şirket program içinde tanıtılır (yalnız Python ve tarayıcı demosu, 15 Aralık 2026):** Maliyet klasörü seçilir; program sayfaları tarar ve hangisinin bölüm gideri, ciro/dip toplam ya da endeks olduğunu önerir, kullanıcı onaylar. Organizasyon seviyeleri (direktörlük, müdürlük, müdürlük altı, lokasyon) yeniden adlandırılır ya da kapatılır; filtreler, tablolar, rapor sayfaları ve dosya adları buna uyar. Giderlerin rapor adı ve grubu ekranda düzenlenir. Kaydetmeden önce dosyalar tam okunur ve toplamlar gösterilir. Maliyet, ciro ve endeks tek dosyada olabilir; dosya adında ay yoksa dosya kapanış ayının dosyası sayılır. Ciro, endeks, işlem adedi ya da personel yoksa ilgili ekran gizlenir.
  - **Ayar dosyası:** Tanımlar Ayarlar.xlsx'te isteğe bağlı **Tanımlar** sayfasına yazılır; sayfa yoksa her şey eskisi gibidir (eski örneğin sonuçları birebir aynı). Var olan ayarın yedeği alınır; yeni şirkette var olan dosyanın üzerine yazılmaz; siz düzenlerken değişen ayarın üzerine yazılmaz.
  - **Sınır:** Power Query şablonu ve makro Tanımlar sayfasını henüz okumaz. Her sayfası bir bölüm olan dosyalar okunur; bütün bölümlerin alt alta durduğu liste düzeni okunmaz.
  - **Koruma:** `tests/test_tanimlar.py` ikinci örnek şirketin toplamlarını programın okuyucusunu kullanmadan, doğrudan hücrelerden hesaplayıp karşılaştırır.
- **Örnek veri gerçek enflasyonla artıyor (22 Aralık 2026):** 2020–2025 gider ve ciro yılda %9,5 artıyordu; artık aynı ayların TÜİK tüketici fiyat endeksiyle artar, endeks tablosu da odur. 2026 gerçekleşen (3.449.383.390,31 TL) ve bütçe (3.440.938.980,13 TL) aynıdır. Önceki yılın aynı ayları 3.004.130.754,88 → 2.505.942.552,86 TL, genel birim maliyet iyileşmesi −%1,52 → −%1,50. Hesap kuralı değişmedi.
- **Makro 5.10.3:** yalnız sentetik testin iki beklenen değeri değişti.
- **Koruma:** `python/tests/test_ornek_enflasyon.py` (yıllık artış fiyat artışına yakın, endeks TÜFE ile aynı, beklenen değer dosyaları örnek veriyle uyumlu).
- **Grafik ekseni okunur (makro 5.10.4):** Türkçe bölge ayarlı Excel'de Pano grafiğinin ekseni "450000000,000" yazıyordu; artık "450.000.000". **Koruma:** `tools/vba_araclari.py` grafik biçiminde sabit ayraç görünce durur.
- **Grafik başlığı ve göstergesi çizimin üstüne binmez (Python raporu, Power Query şablonu).** **Koruma:** `python/tests/test_grafik_yerlesimi.py`.

Yeni örnek veri makroda ve Power Query şablonunda gerçek Excel'de henüz denenmedi. 5.10.0 makro paketi 22 Aralık 2026'da gerçek Excel'de denendi: 15 modül derlendi, sentetik test 188/188, 5 rapor 36 saniyede, toplamlar ve Kalem Ayrıntısı beklenenle birebir.

## V5.10.0 paketine giren son değişiklikler — 22 Aralık 2026'da yayımlandı

- **Güvenlik, yalnız tarayıcı demosu (22 Aralık 2026):** Python motorunun adresi demo bağlantısından değiştirilebiliyordu; seçenek kaldırıldı, motor yalnız demonun kendi adresinden yüklenir; worker'ın kendi güvenlik başlığı (`_headers`) da dış adresten kod yüklemeyi engeller. Python, Power Query ve makro sürümleri etkilenmez.
- **Demo kurum ağında da açılıyor:** Python motoru cdn.jsdelivr.net yerine demonun kendi adresinden gelir (`demo/pyodide/`). **Koruma:** `tools/demo_tarayici_test.py` dış adresleri kapatarak koşar.
- **Sapmanın yönü ekranda yazılı:** Genel durumdaki "Bütçe − gerçekleşen" ve "Bütçe sapma oranı" kartlarında sayının yanında **Aleyhte** (bütçe aşıldı) ya da **Lehte** (bütçenin altında) yazar (İngilizce: Unfavourable / Favourable). Ekrandaki fark eski sayfa ve makroyla uyum için "Bütçe − gerçekleşen" kalır; raporun "Gerçekleşen − bütçe" sayısıyla işaret farkı artık yön sözcüğüyle okunur. Ekranda 0,00 görünen fark yönsüzdür; işlem adedi kartlarında yön sözcüğü yoktur.
- **Tekerlek sayıyı değiştirmiyor:** Kapanış yılı/ayı ve grafik dikey aralığı alanı seçiliyken sayfa tekerlekle kaydırılınca değer değişiyordu (2026 → 2025); artık alan bırakılır, sayfa kayar.
- **Ortak ekran testi her PR'da:** `python/tests/ekran/ekran.json` (dokuz ekran TR/EN telefon ve bilgisayar düzeni, TR/EN sayı eşitliği, filtre değiştirildikçe yön sözcüğünün işaretle tutarlılığı) `test.yml` › `ekran` işinde koşar.

## V5.10.0 — 16 Aralık 2026 (eksik veride dürüst sonuç, kaybolmayan açıklamalar)

Çok gözlü incelemede bulunan ve tarayıcıda yeniden üretilen hatalar. Hesap kuralları ve temiz örnek verinin sonuçları değişmedi (gerçekleşen 3.449.383.390,31 TL, bütçe 3.440.938.980,13 TL); değişen, verinin eksik ya da hatalı olduğu durumda ne gösterildiğidir.

- **Eksik veri "sorun yok" gibi görünmüyor:** Boş hücre, eksik dosya ya da kapanıştan sonraki ay seçiliyken ekran "bütçeyi aşan kayıt yok" ve "0 kayıt" diyordu. Artık tam olan kayıtlar sıralanır, sıralanamayanlar bölüm adıyla yazılır. Bütçe tutarı tamsa görünür; gerçekleşenin yanında "11/12 bölümün toplamı" ve eksik bölümler durur. OPEX / ciro, eksik bölümle hesaplanıp olduğundan iyi görünmez: boş kalır ve nedeni (eksik bölüm, boş ciro hücresi, önceki yıl verisi) yazılır.
- **Excel raporunda kısmi toplam yok:** Pano ve Gider Seçim Paneli eksik bölümleri 0 sayıp toplam gösteriyordu; artık o toplamlar boş, bölüm adları kırmızı satırda. Kaynağı hiç olmayan müdürlüğün Yönetici Özeti "0 kalem" yerine "Veri yok" der. Pano filtresi listede olmayan metni kabul etmez, eşleşmeyen seçimi bildirir.
- **Yazılan açıklama kaybolmuyor:** "Açıklama yükle" elle yazılmış metnin üstüne sormadan yazmıyor; korunan kayıtlar listelenir, istenirse tek düğmeyle değiştirilir. Tutarı sonradan değişen açıklama rapordan sessizce düşmüyor: "[Tutar değişti — yeniden doğrulayın]" etiketiyle kalır, ekranda ve toplu düzenlemede eski ve yeni tutarla görünür. Birleştirmede grup toplamı ve TOPLAM satırına yazılanlar da taşınır. Açıklama penceresi Escape ya da × ile kapanırken yazılan metni sorar.
- **Tarayıcı demosu yenilenince sıfırlanmıyor:** Açıklamalar, görünümler ve yüklenen dosyalar aynı sekmede sayfa yenilense ya da dil değişse de durur; dil düğmesi açık sayfayı ve seçimi taşır ([ayrıntı](TARAYICI_DEMOSU.md)).
- **Kontrol merkezi hücreyi söylüyor:** Boş tutar, dip toplamı tutmayan sütun, negatif adet, gideri olan ayda 0 işlem, boş ya da birimi şüpheli ciro adresiyle listelenir. Dip toplam farkında konum artık hep D18 değil, farkın olduğu hücredir. Okunamayan dosya adıyla yazılır ve diğer dosyaların okunmasını durdurmaz.
- **İş pencereleri:** Rapor ve birleştirme sürerken ilerleme pencerenin içinde; hata olursa form, girilen değerlerle geri gelir. Yenileme ve rapor sonucu kaç bölümün okunduğunu ve açık konu sayısını yazar. "Kaydet ve yenile"den sonra "Hesap nasıl oluştu?" açılır.
- **Raporun uyarı sayısı:** Geçmiş kapanış dosyası olmadığını söyleyen bilgi satırları sayılmaz (örnekte 96 → 0); Power Query şablonunda da aynı. Kaynak eksilince sayı artık azalmaz, artar.
- **Adlar ve görünüm:** Bütçe Değişimi'nde iki sütun da aynı yılın bütçesiydi ama "Önceki yıl / Güncel yıl" yazıyordu: "Önceki ay dosyasındaki / Kapanış dosyasındaki yıllık bütçe" oldu; "Değişen ay" → "Değişen ay sayısı" (Python, Power Query ve makro 5.10.2). Ay sütunları ### göstermez. Önemli Sapmalar'da kontrol bekleyen metin "Açıklandı" sayılmaz; direktörlük dosyasında durum dosyadaki açıklamaya göre yazılır. İngilizce raporda grafik başlıkları çevrilir.
- **Ekran:** Personel toplamı "adam-ay" olarak adlandırıldı, "Aylık ortalama" görünümü eklendi; kaynakta olmayan personel bütçesi etiketli ve kesikli çizilir. Bölüm sayacı bütün filtrelerden sonra sayar. Arama Türkçe harf istemez ve sonuç yoksa bunu söyler. Olmayan "Ayarlar" menüsüne yönlendirme kaldırıldı.
- **İngilizce:** Sunucudan gelen hata ve sonuç iletileri ile demo bandı çevrildi.
- **Formül sonuçları raporun içinde:** Pano ve Gider Seçim Paneli formülleri sonuçsuz kaydediliyordu; Excel açarken hesaplar ama posta önizlemesi, Korumalı Görünüm ya da dosyayı okuyan başka bir program boş gösteriyordu. `python/sonuc.py` bu formülleri hesaplayıp sonucu formülün yanına yazar; tanımadığı formülü tahmin etmez, boş bırakır. Excel yine açılışta kendisi hesaplar. Grafiklerin kendi önbelleği yazılmaz.
- **Rapor sayfa düzeni:** Ardışık aylar "Ocak–Ekim 2026" diye yazılır (önceden ay ay sayılıyor, tutar sütunları 62 karakter oluyordu); tutar sütunları sayının genişliğinde. Bütün görünür sayfalar yatay A4, yinelenen başlık satırı ve sayfa genişliğine sığdırmayla yazdırılır.
- **Bütçesi olmayan yılın raporu:** Pencere baştan söyler; Yönetici Özeti boş bütçe satırları yerine önceki yılla farkı yazar. Ekranda OPEX / ciro ve birim maliyet, önceki yılı kaynakta olan her yıl için karşılaştırılır (bütçe yılıyla aynı formül).
- **Birleştirme:** Eksik müdürlük dosyası varsa ileti müdürlüğün adını yazar.
- **Açıklamalar:** "Açıklamaları toplu düzenle" bu dönemin açıklamalarını da düzenletir; başka ay seçimine yazılmış açıklamalar sayısı ve aylarıyla anılır, tek tıkla o seçime geçilir.
- **Grafik, telefon, klavye, ekran okuyucu:** Grafikler kartın gerçek genişliğine çizilir, kapanış ayı kesilmez; sığmayan grafik son aydan açılır ve kaydırılabildiği yazılır. Telefonda dil ve doğrulama düğmeleri görünür, sayfa yana taşmaz, çubuk adları çubuğun üstünde, aşım listesi kart olarak. Odak, sayfa yeniden çizilince kaybolmaz; grafik, pencere ve açma düğmelerinin kendi adı, grafiklerin gizli veri tablosu var.
- **Koruma:** `python/tests/test_eksik_veri.py` (31 test), `python/tests/test_sonuc.py`, `tools/sonuc_dogrula.py` (formül sonuçları LibreOffice ile karşılaştırılır, CI `powerquery-sablon`), `tools/demo_tarayici_test.py` (demonun uçtan uca denemesi, CI `demo-tarayici`), `tools/dil-kontrol.mjs` artık Python kaynaklarındaki iletileri tarar ve İngilizcesi olmayanı hata sayar; `sablon_dogrula.py` uyarı sayısını iki sürümde karşılaştırır. Değişen eski test: `test_pano_sheet_filters_with_formulas` (düz SUMIFS beklentisi kısmi toplamı doğru sayıyordu).
- **Bilinen fark:** Makro (bakım modu) Pano'da eksik ayı 0 saymayı ve bilgi satırlarını uyarı saymayı sürdürür.

### Önceki yayınlanmamış değişiklikler

- **Kaynak dosyaları önizlemesi ve "Excel'de aç" (yalnız Python ve tarayıcı demosu, 15 Aralık 2026):** Kaynaklar penceresinden bütün kaynak dosyalar sayfa sayfa görülür; programın okuduğu hücreler renklidir, tıklanan hücrenin adresi, tam değeri ve kullanımı yazar. "Excel'de aç" dosyayı bilgisayardaki Excel'de açar (demoda indirir). Excel'den dönünce değişen dosya işaretlenir ve yenileme önerilir. Uygulama içinde düzenleme bilerek yok: formül, biçim ve doğrulama bozulabilir, aynı dosya Excel'de de açıksa iki taraf birbirini ezebilir. Sonucu kaydedilmemiş formül hücreleri ayrıca bildirilir. **Koruma:** `tests/test_onizleme.py` işaretli hücrelerin toplamını hesabın okuduğu değerlerle karşılaştırır.
- **Ayar dosyası Excel'de açıkken kaydetme:** Windows'un ham "WinError 5" iletisi yerine ne yapılacağı yazılır; dosya değişmez.
- **Konum ya da düzen kaydından sonra yanlış "değişti":** Uygulama ayarı geçici kopyadan okuyup yerine koyuyordu; kaynak parmak izinde geçici yol kaldığı için hemen ardından "Hesap nasıl oluştu?" "Kaynak dosyaları değişmiş" diyordu. Parmak izi artık asıl dosyayı gösterir. Test: `tests/test_onizleme.py`.
- **Telefonda sayfa genişliği:** Genel durumdaki yakınlaştırma düğmeleri 390 px ekranda sayfayı 461 px'e genişletiyor, bütün pencereler sağa kayıyordu; düğmeler alt satıra geçer.

- **Tarayıcı demosu: anlaşılır başlatma hatası ve telefonda dokunma alanı (8 Aralık 2026, ortak ajan):** Python motoru (Pyodide) cdn.jsdelivr.net'ten indirilemeyince (kurum ağları sık engeller) ekranda "Failed to fetch dynamically imported module: https://cdn…" yazıyordu. Artık TR/EN olarak ağın CDN'i engelliyor olabileceği ve tam sürümün indirilebileceği söyleniyor; motor yüklenemediğinde her isteğin döndüğü ham hata da aynı iletiye çevriliyor (`demo/bridge.js`). Telefonda düğmeler 21 px'ti; dokunmatik ve dar ekranda en az 44 px (`python/web/style.css`, `demo/demo.css`). **Koruma:** ysfdurak.com `statik-ajan.yml` her Pazartesi demoyu gezgin/telefon/erişilebilirlik personalarıyla dener (ham "Failed to fetch" metni ve 32 px altı dokunma alanı bulgu sayılır).

- **Kurulum.vbs eski paketi yeni dosyanın üstüne sessizce kurmuyor (Windows denemesi, 8 Aralık 2026):** Canlı kontrolde paketin `vba` klasöründe bir önceki günün modülleri dururken `Kurulum.vbs` "güncelle" ile çalıştırıldı; betik o modülleri kurdu ve elle alınmış düzeltmeler (İngilizce düğme yazıları) uyarısız geri gitti. Betik doğru davrandı, ama kullanıcı eski bir zip'i açıp kurarsa aynı şey olur. Artık `MakroOrtak.MAKRO_SURUM` (5.9.1) var; betik dosyadaki sürümü paketteki sürümle karşılaştırır, paket daha eskiyse "Yine de eski sürüm kurulsun mu?" diye sorar (varsayılan Hayır; Hayır'da dosya değişmez). Sürümü olmayan eski dosyalarda soru çıkmaz. **Koruma:** `tools/vba_araclari.py kontrol` modüller değişip `MAKRO_SURUM` artmazsa CI'da düşer (`makro/vba_surum.json` özeti, `python tools/vba_araclari.py surum` ile kaydedilir); `tools/test_vba_araclari.py` hem bu denetimi hem Kurulum.vbs'teki gerçek `SurumOku`/`SurumSira` kodunu Windows'ta `cscript` ile sınar (5.10.0 > 5.9.9 sayı olarak).

- **Baslat.bat bozuk Python'u atlıyor (Windows denemesi, 7 Aralık 2026):** Anaconda Python, Anaconda Prompt dışında açılınca `_sqlite3` DLL'ini bulamıyor; uygulama ham hatayla kapanıyordu. `Baslat.bat` artık her aday Python'da (`py -3.13`, `py -3.14`, `py -3`, `python`) önce `import sqlite3` dener, çalışmayanı atlar; hiçbiri çalışmazsa Anaconda Prompt'tan çalıştırma ya da python.org'dan kurma adımlarını yazar. `bootstrap.py` de aynı durumda traceback yerine ne yapılacağını gösterir (ayrıntı `Baslatma_Hatasi.txt`'te). Windows'ta yeni ileti denendi. Test: `tests/test_bootstrap.py` (düzeltme olmadan düşüyor).

## V5.9.0 — Aralık 2026 (OPEX / ciro öne çıktı, makro bakım modunda)

- **OPEX / ciro Genel durumda:** Oran önceden yalnız Bölüm analizi sekmesinde ikinci düğmenin ("OPEX / ciro oranı") arkasındaydı; kullanıcı bulamadı. Genel durum sayfasına "OPEX / şirket cirosu" bölümü eklendi: gerçekleşen ve bütçe oranı, önceki yıla ve bütçeye göre iyileşme (oran düştükçe olumlu, yeşil). "Bölüm bazında OPEX / ciro →" düğmesi Bölüm analizini doğrudan oran görünümünde açar. Değerler Bölüm analizindeki tablonun genel toplam satırıdır (aynı hesap, ayrı bir hesap yok). Ciro yoksa ne yapılacağını yazar. İngilizcesi sözlükte.
- **Makronun İngilizcesi Windows'ta denendi (hata düzeltmesi, bakım modu kapsamında):** Gerçek Excel'de düğme yazıları ve ay listesi Türkçe kalıyordu; sentetik test iletisi çevrilmiyordu; makro raporunda "Kalem Ayrıntısı" sayfası ve birkaç başlık Türkçe kalıyordu; "<ad> toplamı" satırları artık "<ad> total" olur (geri okurken Türkçeye döner). Dil düğmesi ay listesinin sağına alındı, ay listesi kısaltıldı (Kaynaklar notunun üstüne biniyordu). Sentetik test 188/188; ayrıntı [CANLI_KONTROL.md](CANLI_KONTROL.md).
- **Koruma: çevrilmeyen düğme yazısı CI'da yakalanır.** `tools/vba_araclari.py kontrol` artık `.Caption = ...` satırında `T(` yoksa ve `MsgBox "..."` sabit metinle çağrılıyorsa hata verir (Windows denemesinde düğmeler bu yüzden Türkçe kalmıştı).
- **Makro sürümü bakım modunda:** Yeni özellikler yalnız Python sürümüne ve Power Query şablonuna eklenir; makroya yalnız hata düzeltmesi gelir. Neden: (1) Makronun varlık sebebi "Python kurulamayan bilgisayar"dı; bu ihtiyacı artık Power Query şablonu makrosuz karşılıyor (Excel 2016+, kurulum ve makro izni gerekmez, karşılaştırma tablosu [POWER_QUERY.md](POWER_QUERY.md)). (2) Her özellik üç yerde yapılıyordu; yaklaşık 6.300 satır VBA gerçek Excel'de otomatik test edilemiyor. (3) Office internetten gelen dosyalarda makroları varsayılan olarak engelliyor; kurumda en çok takılan yol buydu. Makro çalışmaya devam eder; bir süre kullanan çıkmazsa bir sonraki büyük sürümde depodan kaldırılır (kaldırılmadan önce Power Query'de eksik kalan bir iş varsa önce oraya taşınır).

## V5.8.0 — Aralık 2026 (İngilizce arayüz)

- **Arayüz İngilizce de açılır:** Masaüstü uygulaması ve tarayıcı demosu `?lang=en` ile İngilizce açılır; kenar çubuğunun altındaki "English / Türkçe" düğmesi dili değiştirir, seçim tarayıcıda saklanır. Sayılar İngilizce biçimde (1,234.56) yazılır. Kaynak kod ve Python hesap kodu değişmedi: `python/web/i18n.js`, ekrana yazılan her metni boyamadan önce `python/web/i18n-en.js` sözlüğüyle çevirir (MutationObserver). Sözlük anahtarı ekrandaki Türkçe metindir; değişen sayılar `{n}`, ay adları ve ay listeleri `{m}` yer tutucusuyla eşleşir. Eşleşme sırası: birebir, şablon, " · " parçaları, cümleler, "a: b". Dosya adı ve yol (".xlsx", "C:\\…") çevrilmez, çünkü kaynak dosyanın gerçek adıdır.
- **Neden bu yol:** `app.js` yaklaşık 1.500 satır ve metinlerin çoğu HTML şablonlarının içinde; her metni bir çeviri işlevine sarmak büyük ve hataya açık bir değişiklik olurdu. Ekran katmanında çeviri, hesap kodunu ve Türkçe kullanımı hiç etkilemez; eksik bir metin Türkçe görünür, uygulama bozulmaz.
- **Excel raporları da İngilizce olabilir:** Rapor penceresinde "Rapor dili" (varsayılan: arayüz dili); komut satırında `--dil en`. Raporlar önce her zaman Türkçe üretilir ve uygulamanın kendi kontrolleri (açıklamaları yazma, dosyaları doğrulama) Türkçe adlarla biter; yayından hemen önce `python/rapor_dili.py` raporu çevirir: görünür sayfa adları, başlıklar, notlar, açılır liste ve formül içindeki sabit metinler. Sayfa adı değişince formüller, veri doğrulama, koşullu biçim, tanımlı adlar ve grafik başvuruları da yeni adla yazılır. Kaynak dosyalardan gelen adlar (bölüm, müdürlük, gider kalemi) ve kullanıcı açıklamaları çevrilmez, çünkü rapor geri okunurken bunlar kaynakla birebir karşılaştırılır. Gizli `_Rapor Kimliği` sayfası çevrilmez (rapor türünü Excel makrosu da okur); `J1` hücresine `dil=en` yazılır.
- **İngilizce rapor geri okunabilir:** Açıklama yükleme, önceki ayın yorumlarını getirme ve açıklama birleştirme İngilizce raporu `butce.load_report` ile bellekte Türkçe adlara döndürüp okur. Birleşik rapor, genel raporun dilinde kalır.
- **Doğrulama:** Örnek genel rapor TR ve EN olarak LibreOffice'te yeniden hesaplandı: 102.696 formülün sonucu iki dilde aynı, hata yok. Test: `python/tests/test_rapor_dili.py` (sayfa adları, eski adla formül kalmaması, grafik başvurusu, geri okuma, önceki ay yorumlarının EN dosyadan TR ile aynı gelmesi, İngilizce raporlarla açıklama birleştirme).
- **Excel makrosu (V5.8):** Paneldeki "English / Türkçe" düğmesi dili seçer (kontrol dosyasında gizli `MRV_Dil` adıyla saklanır). İngilizcede iletiler, düğmeler, dosya pencereleri ve durum çubuğu `T()` ile, raporlar kaydedilmeden hemen önce `RaporuCevir` ile çevrilir; sayfa adını Excel değiştirdiği için formül, grafik ve tanımlı ad başvuruları kendiliğinden yeni adı izler. Açıklama birleştirme ve önceki ay yorumları İngilizce raporu `RaporuTurkceAc` ile bellekte Türkçe adlara döndürüp okur; Python ile aynı işaret (`_Rapor Kimliği!J1 = dil=en`) kullanıldığı için iki sürümün İngilizce raporları birbirine okunur. Türkçede hiçbir şey değişmez (`T()` metni olduğu gibi döndürür). Sözlük modülü `MakroDilSozluk` üretilir: `makro/dil/arayuz_en.tsv` (iletiler) + `python/rapor_dili.py` (rapor etiketleri); `python tools/vba_araclari.py kontrol` güncelliğini CI'da denetler. Windows'ta Excel'i olmayan cp1254 karakterleri (−, ≥, →) `ChrW` ile yazılır.
- **Power Query şablonu:** `powerquery/Butce_Rapor_Sablonu_EN.xlsx` (`python tools/pq_sablon.py --dil en`, kural `tools/pq_dil.py`). Görünür sayfa adları ve etiketler, Kontrol Paneli seçimleri ve formüllerin ekrana yazdığı metinler (Aleyhte → Unfavourable…) çevrilir. Sorguların adıyla okuduğu yerler Türkçe kalır: Veri, Açıklamalar ve Açıklama Onayı sayfaları ve başlıkları, gizli yardımcı sayfalar, onay durumları ve "Tümü"; formüldeki anahtar metinler ("Girdi|1", "Müdürlük toplamı") çevrilmez. Doğrulama: örnek veriyle TR ve EN şablon LibreOffice'te yeniden hesaplandı, 236.726 formülün sonucu aynı; CI her çalışmada tekrarlar.
- **Makronun sınırı:** Çalışma sayfalarının (Çalışma Merkezi, Yorum İnceleme, Tablo Düzeni…) hücre etiketleri Türkçe kalır: kod bazı hücreleri metniyle okur ("Bu dönem", "Evet"); çevirmek bu kontrolleri bozardı. Makronun İngilizcesi Windows Excel'de henüz denenmedi: [canlı kontrol listesi](CANLI_KONTROL.md) Excel makro bölümü.
- **Sınırlar:** Kullanıcının yazdığı açıklamalar ve kaynak adları çevrilmez. Arama, ekranda görünen İngilizce adlarla da eşleşir.
- **Desteklenen kaynak:** Girişteki anahtar yönlendirmesi dil seçimini (`?lang=en`) korur. Dil dosyaları masaüstü sunucusundan da anahtarla sunulur.
- **Test:** `tools/dil-kontrol.mjs` (çeviri kuralları, 14 örnek ekran metni, her sözlük girdisinde yer tutucu sayısı), `python/tests/test_arayuz_dili.py` (yönlendirme dili korur; dil dosyaları yalnız oturumla sunulur). Elle: tüm sayfalar, kalem ayrıntısı, kontrol merkezi, kaynaklar, doğrulama ve rapor penceresi İngilizcede tarandı; kalan Türkçe metin yalnız dosya adları ve kullanıcı metni.

## V5.7.6 — Kasım 2026 (kurulum sonrası ilk açılış, anlaşılır hata metinleri)

- **Panel "Kurulum bekleniyor"da kalmıyor:** Kurulum.vbs, makrolar kapalı ya da VBA projesine erişim kapalıyken paneli hazırlayamıyordu; kullanıcı Alt+F8 › PanelHazirla'yı bilmezse ay listesi ve düğmeler hiç gelmiyordu. Artık `MakroPanel.Auto_Open` dosya her açıldığında ay listesinin varlığına bakar, yoksa paneli kendisi hazırlar; olmazsa nedenini durum satırına yazar. Windows Excel'de denendi: liste silinip dosya kapatıldı, normal açılışta panel kendiliğinden kuruldu, durum "Hazır" oldu.
- **Hata metinleri yerini söylüyor:** Giderler sayfası okunurken çıkan hatalar artık dosya, sayfa, hücre ve başlığı yazar (ör. "Aynı bölüm iki kez okunuyor: "Giriş" (… › Giderler, F5 "Bütçe - Gerçekleşen TL")"). Önceki metin yalnız çalışma kitabı adını ("Sheet9") veriyordu.
- **Not:** Bu bilgisayarda Excel'in "VBA proje nesne modeline güven" ayarı kapalı olduğu için Kurulum.vbs modülleri ekleyemedi ve elle kurulumu önerdi (beklenen, ayar değiştirilmedi). Elle kurulum (vba_elle'den içe aktarma) çalıştı.

## V5.7.5 — Kasım 2026 (makro sürümü gerçek Excel denemesi)

- **Makro raporu hiç oluşmuyordu (düzeltildi):** Müdürlük raporlarının Giderler sayfasında her bölüm için "… Gerçekleşen TL", "… Bütçe TL", "Bütçe - Gerçekleşen TL" başlıkları var. Açıklama okuyucusu (`MakroAciklama.ExpensePositions`) gerçekleşen sütununu başlıkta "gerceklesen" geçmesine bakarak buluyordu; fark sütunu da bu sözcüğü taşıdığı için her bölüm iki kez sayıldı ve "Rapor oluşturulamadı… Geçersiz bölüm başlığı: SheetN" hatası çıktı. Hata V5.7.1'deki başlık değişikliğiyle geldi; statik denetim ve Python testleri VBA'yı çalıştırmadığı için görünmedi. Koşul artık "bütçe" ile başlayan başlığı dışarıda bırakıyor. Test: `python/tests/test_makro_gider_basliklari.py`.
- **Gerçek Excel'de doğrulanan (Microsoft 365, Windows, 24 Kasım 2026):** örnek ayarlarla Ocak–Ekim 2026; direktörlük raporu + 4 müdürlük raporu üretildi. Gerçekleşen 3.449.383.390,31 TL, bütçe 3.440.938.980,13 TL (Power Query ve Python ile aynı, kuruşu kuruşuna). Ciro kontrolleri "Doğrulandı"; 96 uyarı örnek verideki geriye dönük düzeltmeler (Şubat rakamlarının Ekim dosyasında değişmesi), beklenen.

## V5.7.4 — Kasım 2026 (gerçek Excel denemesi)

- **Power Query şablonu gerçek Excel'de çalışmıyordu (düzeltildi):** Şablonun Veri sayfasında, tablonun sağında AL1 hücresinde bir açıklama notu vardı. Tablo 36 sütunken sorun yoktu; R1..R12 (ilk bütçe) sütunları eklenince tablo 48 sütuna çıktı ve nota çarptı. Excel `Veri!$A$1`'e yüklerken yer açmak için 11 sütun ekledi, şablondaki bütün `Veri!A:A` başvuruları `Veri!L:L`'ye kaydı; Kontrol Paneli "Veri yok" dedi, raporlar boş kaldı. CI şablonu LibreOffice'te veriyi doğrudan yazarak denediği için bunu görmüyordu. Not kaldırıldı (açıklaması Kontrol Paneli › Sayfalar'a taşındı); test boş şablonun Veri sayfasında tek bir dolu hücre olmamasını şart koşuyor.
- **Gerçek Excel'de doğrulanan (Microsoft 365, Windows, 23 Kasım 2026):** örnek veriyle 3.379 satır; Ekim 2026, Ocak–Ekim, Tümü için gerçekleşen 3.449.383.390,31 TL ve bütçe 3.440.938.980,13 TL (beklenen değerler); doğrulanamayan kontrol 0. Butce_Aciklama: aynı dakikada (14:11:13 ve 14:11:24) kaydedilmiş iki dosyadan gerçekten yeni olanı seçildi, çakışma notu yazıldı (V5.7.3 düzeltmesi); "Onaylandı" yenilemeden sonra korundu ve işlem geçmişine eklendi; şablondan hazırlanmamış dosyalar "Dosya okunamadı" satırı olarak listelendi.

## V5.7.3 — Kasım 2026 (denetim D19)

- **Açıklama kaynağı seçimi:** Aynı satır iki dönen dosyada varsa Power Query "en yeni" dosyayı dakikaya yuvarlanmış metinle seçiyordu; aynı dakikada gelen iki dosyada adı alfabetik sonra gelen eski dosya alınabiliyordu. Artık özgün değiştirilme zamanı karşılaştırılır, yalnız tam eşitlikte dosya adı karar verir. Farklı metinler için çakışma uyarısı aynen kalır. `powerquery/Butce_Aciklama.pq` ve Python benzetimi (`tools/pq_aciklama.py`) birlikte değişti; test `python/tests/test_pq_aciklama_secim.py`.

## V5.7.2 — Kasım 2026 (gerçek Excel testinden düzeltmeler)

Windows'ta gerçek Excel'de uçtan uca deneme sırasında bulunan sorunlar:

- **Derleme hatası:** `local` VBA'da değişken adı olamıyor; MakroAnaliz, MakroHesap ve MakroYaz derlenmiyordu. Değişken `yerelKume` oldu.
- **Atlanan çağrılar:** Satır başında `LoadSettings: LoadSnapshots` gibi yazılan satırlarda VBA ilk adı etiket sayıyor ve o prosedürü hiç çalıştırmıyordu (7 yer: ayar okuma, kontrol hesapları, panel okuma). Bu satırlar `Call` ile başlıyor.
- **Denetim aracı:** `tools/vba_araclari.py kontrol` bu iki hatayı artık yakalar (ayrılmış sözcükle değişken adı; prosedür adıyla başlayan etiket satırı). CI her gönderimde çalıştırır.
- **Konum bulma hata metni:** Maliyet konumu dosyadan bulunamazsa mesaj hangi dosya ve sayfada, hangi adımda takıldığını söyler (ör. "İşlem Adedi satırı yok"). Sentetik testte konum testi düşerse diğer testler yine çalışır ve sonuç listesinde görünür.
- **Görünüm:** Test Sonuçları'nda tarih seri sayı yerine `gg.aa.yyyy ss:dd`; Çalışma Merkezi açıklaması ve Kontrol Paneli durum metni kesilmiyor.
- **Belge:** KULLANIM.md kontrol listesinde modül sayısı on üç.

## V5.7.1 — Kasım 2026 (tek kalemin hesap izi)

- **Hesap izi:** Kalem ayrıntısı penceresinde yeni tablo: gerçekleşen (kaynak dosya ve kapanış dönemi, toplanan aylar), **seçili bütçe** (güncel mi ilk mi, hangi dosya ve dönem), fark ve fark %. Power Query şablonunun Kalem Ayrıntısı sayfası da karşılaştırma bütçesini yazar (B6).
- **Düzeltme:** Karşılaştırma bütçesi "İlk bütçe" seçiliyken kaynak hücre listesi ("Hesap nasıl oluştu?" ve kalem ayrıntısı) bütçe hücrelerini kapanış dosyasından okuyordu; tutar ilk bütçeyken hücreler güncel bütçeydi ve mutabakat "tutmuyor" diyordu. Artık bütçe hücreleri bölümün yılın ilk kapanış dosyasından okunur. Test: `tests/test_kalem.py › LineTraceBasisTests` (ilk dosyadaki bütçe değiştirilerek; düzeltme geri alınınca test düşer).
- **Python ve Excel yan yana:** [KALEM_IZI.md](KALEM_IZI.md) iki kalemi (Giriş · kalem 3, Sayım · kalem 1) adım adım ve ay ay iki sürümde gösterir; `tools/pqtest/kalem_izi.py` her gönderimde çalışır, fark ya da eskimiş belge varsa iş düşer.

## V5.7 — Kasım 2026 (Python web arayüzü ve tarayıcı demosu)

- **Sapma iş diliyle yazılır:** Sapma öncelikleri tablosunda eksi işaretli "Sapma" ve "Sapma %" sütunları yerine tek bir **Durum** cümlesi var: "Bütçeyi 17,61 milyon TL aştı (%20,54)". Panodaki hesap `bütçe − gerçekleşen` olduğu için eksi işaret aşım demekti; Excel raporlarındaki `gerçekleşen − bütçe` ve Lehte/Aleyhte kuralıyla karışıyordu. Genel durum kartında da "bütçe aşıldı / bütçenin altında" notu çıkar. Hesap değişmedi.
- **Genel durumda en büyük 3 aşım:** İlk ekranda etkin dönemle birlikte en büyük üç bölüm–alt gider aşımı görünür; aynı satırdan kaynak kalemler ve açıklama açılır, "Tüm aşımlar" düğmesi Sapma öncelikleri sayfasına gider.
- **Filtreler kapalı başlar:** Ortak seçimler tek satırlık özetle (etkin dönem, bölüm sayısı, daraltılan filtreler) görünür; "Filtreleri aç" tek tıkla altı filtreyi açar, tercih tarayıcıda hatırlanır.
- Makro ve Power Query raporları değişmedi: orada sapma zaten `gerçekleşen − bütçe` ve Lehte/Aleyhte sözcüğüyle yazılıyor.
- **Karşılaştırma bazı her yerde yazılı ve raporlarla aynı:** Cümle "Gerçekleşen gider, güncel bütçeyi 17,61 milyon TL aştı (%20,54)" biçiminde; panel alt başlığı ve filtre özeti bazı söyler (güncel bütçe: kapanış dosyası; ilk bütçe: yılın ilk kapanış dosyası). Düzeltme: Ayarlar › `karsilastirma_butcesi` "İlk bütçe" seçiliyken Excel raporları ilk bütçeyle, pano ise güncel bütçeyle hesaplıyordu; pano artık aynı ayarı uygular (`model.py`, test: `tests/test_surum.py` › `DashboardBasisTests`). Revizyon karşılaştırması kaynak dosyalardan yapılmaya devam eder.
- Terim notu: "tahmin" sözcüğü yalnız **yıl sonu tahmini** için kullanılır; sapma her zaman bütçeye (güncel ya da ilk) göredir.

- **Pano = rapor testi:** `tests/test_surum.py › DashboardEqualsReportTests` panodaki toplam gerçekleşen ve bütçeyi, Excel rapor motorunun (`butce.run` ile aynı adımlar) satır toplamlarıyla karşılaştırır; güncel ve ilk bütçe temelinde. Panonun temeli yok saydığı Kasım 2026 hatasını bu test yakalar (geri alınan düzeltmeyle düştüğü doğrulandı).
- **Temel açıklaması:** Karşılaştırma bazı metni artık ne demek olduğunu da söylüyor (ilk bütçe: yıl başında onaylanan; güncel bütçe: yıl içindeki son revizyon); öncelik sayfası değiştirme yerini gösterir (Ayarlar › Rapor › Karşılaştırma bütçesi).
## V5.6 — Kasım 2026

- **Kalem ayrıntısı** (Python web arayüzü ve tarayıcı demosu): Detay durum veya Sapma öncelikleri ekranında alt gider adına tıklayınca bütçe, gerçekleşen, sapma, hacim etkisi, birim maliyet etkisi, bölüm kırılımı, açıklama durumu ve rakamı oluşturan kaynak hücreler (dosya, sayfa, hücre) açılır. Hücre toplamı hesaplanan tutarla karşılaştırılır. [Ayrıntı](KALEM_AYRINTISI.md)
- **Kalem Ayrıntısı sayfası — Power Query ve makro:** PQ şablonunda gider kodu ve bölüm seçilen formüllü sayfa; makro raporunda her bölüm × kalem satırı, filtre ve görünen satır toplamı. Makro sürümü Windows Excel'de henüz denenmedi.
- VBA ve Power Query karşılığı öneri olarak yazıldı; Windows Excel'de denenince eklenecek.
- Arayüz: iki küçük metnin kontrastı WCAG AA'ya yükseltildi (sıra rozeti, kenar çubuğu alt notu).
- Erişilebilirlik: ortak seçim listeleri onay kutusu grubu olarak işaretlendi (iç içe etkileşimli öğe uyarısı giderildi); kaydırılabilir tablo ve geniş grafikler klavyeyle odaklanabiliyor. Bütün sayfalarda axe (WCAG 2 A/AA) hatası yok.

## V5.5 — Kasım 2026

- **Konumlar otomatik bulunur** (Python, makro, Power Query): Ayarlar › Dosya ve Konum Ayarları'ndaki Maliyet, Kontrol ve Endeks konum satırları artık isteğe bağlıdır. Satır yoksa konum dosyadan bulunur ve Uyarılar'a yazılır; Ayarlar'da değer varsa o kullanılır. Eski Ayarlar dosyaları değişmeden çalışır. [Kurallar](VERI_VE_HESAP.md#konumların-otomatik-bulunması-v55)
- Ayardaki konum bir maliyet sayfasında tutmazsa (satır/sütun eklenmişse) o sayfa için konum yeniden bulunur, sayfa okunur ve uyarılır. Power Query zaten "Bütçe" başlığına göre hizalanıyordu.
- Python Tablo düzeni ekranında girilen konum kaynakla uyuşmazsa kayıt reddedilir.
- Makroda yeni modül **MakroKonum** (toplam 13).

## V5.4 — Kasım 2026

Üç sürümde (Python, makro, Power Query) aynı kurallarla ([rehber](POWER_QUERY.md), [hesap](VERI_VE_HESAP.md#v54-bütçe-sürümleri-ve-trend)):
- **Hızlı mod (yalnız Power Query):** `HizliMod = true` yalnız kapanış, önceki ay ve yılın ilk dosyasını okur; revizyonlar yalnız son ay için.
- **Bütçe tabloları:** Bütçe - Bölüm / Müdürlük / Direktörlük sayfaları (güncel bütçe ay ay, yıl toplamı, ilk bütçeye göre fark).
- **Bütçe Değişimi:** önceki ay kapanış dosyasına göre bütçesi değişen satırlar ve kalemler.
- **İlk / güncel bütçe:** ilk bütçe = yılın ilk kapanış dosyasındaki bütçe; karşılaştırma bütçesi Ayarlar › Rapor › `karsilastirma_butcesi` ile (Power Query'de Kontrol Paneli'nden de, Python'da `--butce ilk` ile de) seçilir; **Bütçe Sürümleri** sayfası.
- **Trend:** aylık sapma tablosu ve grafiği; üst üste aleyhte giden kalemler listesi; Yönetici Özeti'nde sayısı.
- Şirkette ilk deneme için [kontrol listesi](PQ_DENEME.md).
- **Girdi Kaydı** sayfası: okunan dosyalar, dönemleri, boyut ve değiştirilme zamanı.
- Python ve makro bu özelliklere eşitlendi (makroda yeni modül **MakroSurum**, toplam 12 modül). Hızlı mod Power Query'nin yenileme süresini kısaltmak içindir; Python ve makro dosyaları zaten tek seferde okur.

## V5.3 — Kasım 2026

Makrosuz yolun eksikleri tamamlandı ([rehber](POWER_QUERY.md)):
- **Müdürlük dosyaları:** `Butce_Veri` sorgusuna `MudurlukDosyasi` satırı; dosyaya yalnız o müdürlüğün verisi yüklenir. Dağıtım sayfası müdürlükleri ve dosya adlarını listeler.
- **Açıklama toplama:** yeni `Butce_Aciklama` sorgusu dönen müdürlük dosyalarını Açıklama Onayı sayfasına toplar; kapanış, ay seçimi ve tutar değişikliği kontrolü.
- **Onay izi:** Durum (Onaylandı / Reddedildi / Bekliyor / Bu döneme aktar) ve onay notu yenilemede korunur; her işlem kişi ve zamanla satırın işlem geçmişine eklenir; kaynak dosyası kaldırılan açıklama silinmez.
- **Girdi kaydı:** okunan dosyaların boyutu ve değiştirilme zamanı; Kontrol Paneli'nde son yenileme.

## V5.2 — Kasım 2026

- **Makrosuz yol tam kapsamlı:** `powerquery/Butce_Rapor_Sablonu.xlsx` + yeni `Butce_Veri.pq`. Python/makro sürümündeki raporların tamamı (Yönetici Özeti, Pano, Genel Özet, Giderler, Birim Maliyet, Önemli Sapmalar, Yıl Sonu Tahmini, Hacim ve Birim Maliyet, Veri Kontrolü, Revizyonlar, Uyarılar) formüllerle üretilir. Kapsam, ay ve eşik seçimleri Kontrol Paneli'nden anında; yeni dosyalar için **Veri › Tümünü Yenile**. Excel 2016 ve sonrasıyla uyumlu. [Rehber](POWER_QUERY.md)
- **CI'da gerçek Power Query motoru:** sorgu Microsoft Power Query SDK (PQTest) ile çalıştırılıp Python benzetimiyle satır satır, şablon formülleri LibreOffice'te hesaplanıp Python raporlarıyla karşılaştırılır.
- Eski pivot tabanlı sorgunun sütunları değişti; şablona yeni sorgu yapıştırılmalıdır.

## V5.1 — Kasım 2026

- **Pano** sayfası (Python ve makro): açılır liste filtreleri, toplam kartları, aylık / gider grubu / bölüm tabloları ve iki grafik. Formül tabanlı; Power BI veya makro gerektirmez.
- **Makrosuz yol:** `powerquery/Butce_Veri.pq` tek Power Query sorgusu ve [kurulum rehberi](POWER_QUERY.md). Python ve makro kullanılamayan bilgisayarlarda dilimleyicili PivotTable panosu kurulur.

## V5 — Kasım 2026

Uzman incelemesindeki revizyonlar Python ve Excel VBA sürümlerine eşdeğer uygulandı.

**Yeni rapor sayfaları (iki sürümde de)**
- **Yönetici Özeti** ilk sayfadır ve tek sayfaya yazdırılır (PDF'e hazır): toplamlar, Lehte/Aleyhte yönü, yıl sonu tahmini, veri kontrolü, en büyük aleyhte/lehte önemli sapmalar.
- **Önemli Sapmalar**: tutar **ve** oran eşiği (Ayarlar.xlsx › `Rapor`). Müdürlük dosyalarında açıklanması gereken hücreler turuncu; açıklama durumu formülle izlenir.
- **Yıl Sonu Tahmini**: gerçekleşen + kalan bütçe ve aylık ortalama gidiş yöntemleri.
- **Hacim ve Birim Maliyet**: bütçe farkının hacim etkisi ve birim maliyet etkisi olarak ayrıştırılması.
- Açıklamalarda **onay izi**: son işlem, işlemi yapan kullanıcı ve zaman; silinmeyen işlem günlüğü.

**Hata düzeltmeleri**
- VBA: `Put` adlı prosedür (VBA'nın ayrılmış komutu) `SetCell` olarak değiştirildi; proje derlenmesini engelliyordu.
- VBA: koşullu biçimler dil bağımsız hücre değeri kuralıyla yazılıyor (İngilizce formül metni Türkçe Excel'de hata verebiliyordu).
- VBA: hesap izi ve tablo düzeni ekranları sayfa adını yükleme ile aynı kuralla (büyük/küçük ve Türkçe harf farkı gözetmeden) buluyor; müdürlük adları da aynı kuralla eşleşiyor.
- VBA: rapor hatasında Excel hesaplama/ekran ayarları her durumda geri yükleniyor; ayar dosyasında eksik `dip_toplam_satiri` veya sayı olmayan gider aralığı artık bağlamsız "Type mismatch" vermiyor.
- VBA: geçmiş çalışmayı yeniden üretmek paneldeki seçimleri değiştirmiyor.
- İki sürüm: Ocak kapanışında önceki yılın Aralık dosyasıyla yıl dönümü revizyonları gösteriliyor.
- Python: bütçe işlem adedi okuması sayfa adını Türkçe harf farkı gözetmeden buluyor.

**Sağlamlık ve kullanım**
- Metin olarak girilmiş tutarlar çevriliyor ve hücre adresiyle uyarılıyor; formül sonucu kayıtlı olmayan kaynak hücreleri uyarılıyor; kaynak düzeni kaydığında yeni başlangıç hücresi öneriliyor.
- Python rapor üretimi yaklaşık 12 kat hızlandı (Ekim örneğinde ~120 sn → ~10 sn).
- VBA: kaynaklar ve rapor satırları blok hâlinde okunup yazılıyor; dosya imzaları önbelleğe alınıyor; yalnız üretilen rapor hesaplanıyor.
- `Kurulum.vbs` Türkçe; mevcut xlsm'yi yedekleyip güncelleyebiliyor, V4'ten yükseltebiliyor ve kod sayfası Türkçe değilse uyarıyor.
- `Baslat.bat` Python bulunamazsa kurulum yollarını açıklıyor.
- Girdi arşivi son 20 çalışmayı tutuyor (`arsiv_saklama_adedi`).
- Konumlu düzende eski satır/sütun ayarları zorunlu değil; örnek Ayarlar.xlsx'te bu ayarlar "eski düzen yedeği" olarak işaretli.

**Bakım**
- Python ve web kodu biçimlendirildi (black, prettier); kullanılmayan eski dashboard kodu kaldırıldı.
- `vba_elle/` kopyaları `tools/vba_araclari.py` ile üretiliyor ve denetleniyor; GitHub Actions Python testlerini ve VBA denetimini çalıştırıyor.
- V2–V4 sürüm belgeleri `docs/arsiv/` klasörüne taşındı; ortak belgeler `docs/` altında tek kopya.

## V4

Önceki kapanış yorumlarını inceleme kuyruğuna alma, toplu düzenleme ve onay, kaynak kapanışın görünmesi ve mevcut dönem yorumlarının korunması eklendi. Ayrıntılar: [arşiv](arsiv/).

Gider verisinden faturaya inen ayrıntı çıkarımı, otomatik neden metni üretimi ve yerel dil modeli deneyi bu paketin çalışma akışında yer almaz ([açık talepler](ORTAK_KARARLAR.md)).
