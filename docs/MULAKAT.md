# Mülakatta sorulabilecek sorular · Bütçe Sapması Rapor Otomasyonu

Bu kart, projeyi kendi ağzınla anlatabilmen için. Cevaplar kısa tutuldu; ayrıntısı belirtilen belgede. Kod yapay zekâ (Claude) ile yazıldı; kapsam, öncelik ve aşağıdaki kararlar senin. Bunu saklama, açıkça söyle: "Ürünü ve kararları ben belirledim, kodu yapay zekâyla yazdım, her kararın nedenini anlatabilirim."

**1. Bu proje ne yapıyor?**
Aylık kapanış dosyalarından bütçe sapma raporlarını üretiyor: önemli sapmalar, yıl sonu tahmini, hacim ve birim maliyet ayrıştırması, yönetici özeti. Python web arayüzü, Excel VBA ve Power Query sürümleri var.

**2. Hesabın doğruluğunu nasıl sağlıyorsun?**
Hesap tek yerde (Python model.py, Decimal ile); arayüz yalnız biçimlendiriyor. Panodaki toplamların Excel raporuyla aynı olduğunu her sürümde bir test denetliyor.

**3. Bu test neden var?**
'İlk bütçe' seçiliyken pano güncel bütçeyle, Excel raporu ilk bütçeyle hesaplıyordu. Hatayı bulup düzelttim ve tekrar etmesin diye 'pano = rapor' testini ekledim; eski kodda test düşüyor.

**4. 'Tahmin' ile 'bütçe' farkı?**
'Tahmin' yalnız yıl sonu tahmini için kullanılıyor; sapma her zaman bütçeye (güncel ya da ilk) göre. Karşılaştırma bazı her cümlede yazıyor.

**5. Sapmayı nasıl anlatıyorsun?**
İş diliyle: 'Gerçekleşen gider, güncel bütçeyi 17,61 milyon TL aştı (%20,54)'. Eksi işaretini kullanıcı çözmek zorunda kalmıyor.

**6. Hacim ve birim maliyet ayrıştırması?**
Sapmanın ne kadarı iş hacminden, ne kadarı birim maliyetten geliyor ayrılıyor; kalem ayrıntısında bölüm toplamına eşitliği test ediliyor.

**7. Teknik yapı?**
Python (yalnız loopback HTTP arayüzü), openpyxl, SQLite açıklama kaydı; tarayıcı demosu Pyodide ile aynı Python kodunu çalıştırıyor.

**8. Açıklamalar nasıl yönetiliyor?**
Sapma açıklamaları aynı ay, dönem ve tutar eşleşmesiyle taşınıyor, onay izi tutuluyor.

**9. Kimin için?**
Kontrol ve finans ekipleri; aylık kapanışta elle yapılan raporu dakikalara indiriyor.

**10. Neyi farklı yapardın?**
Pano ile rapor arasındaki tutarlılık testini ilk günden koyardım.


**Power Pivot / Power BI veri modeli (V5.10)**

**Neden ayrıca bir veri modeli?** Şablon formülleri sabit rapor sayfaları için iyi, ama "Depolama'nın Mart'taki personel gideri geçen yıla göre?" gibi serbest bir soru için yeni formül gerekiyor. Veri modelinde aynı soru dilimleyiciyle cevaplanıyor. Şirkette Power BI lisansı yok; Power Pivot Excel'in içinde. Aynı DAX lisans gelince Power BI'da değişmeden çalışıyor.

**Yıldız şemayı nasıl kurdun?** Olgu tablosu Gider (bölüm × kalem × ay), boyutlar Bölüm, Kalem ve Takvim. Power Query'nin geniş tablosundaki 12 ay sütununu satıra açtım, çünkü DAX satır toplar. Takvim anahtarı AyNo = Yıl×12+Ay−1, böylece "geçen yıl" AyNo−12 oluyor.

**DAX'ta boş ay kuralını nasıl korudun?** SUM boşları atlar, sıfır gibi davranır. Gerçekleşen ölçüsü önce kapanmış ayda boş tutar ya da kapanış dosyası olmayan bölüm var mı diye sayıyor; varsa toplam boş. Kapanmamış aylar ayrı işaretli, "henüz gelmedi" ile "eksik geldi" karışmıyor.

**Önemli sapmayı DAX'ta nasıl saydın?** Veride var olan bölüm × kalem çiftlerini SUMMARIZE ile alıp her çift için [Sapma] ve [Bütçe] ölçüsünü çağırıyorum; bu bağlam geçişi. Eşik Ayarlar'dan geliyor. Sonuç Python motoruyla aynı: 150 kalem.

**DAX'ı nasıl test ettin?** DAX motoru CI'da yok. Bu yüzden üç katman kurdum: ölçülerin anlamını Python'da yazıp motorla karşılaştırdım; model sorgularını gerçek M motorunda çalıştırıp hücre hücre karşılaştırdım; Power BI modelini Microsoft'un kendi kütüphanesiyle okuttum. Kalan tek adım, DAX'ın gerçek programda aynı sayıyı verdiğini bir kez elle görmek. Beklenen değer tablosu hazır.

**Excel ile Power BI'ı nasıl aynı tuttun?** Tablolar, ilişkiler ve ölçüler tek bir tanım dosyasında. Excel kurulumu da Power BI projesi de buradan üretiliyor ve CI eskimiş üretimi yakalıyor.

## Bu projede verdiğim kararlar (sorun → karar → bedel)

- **Tek hesap katmanı:** Arayüz ve Excel ayrışabilirdi → hesap yalnız Python'da → JavaScript tarafı hesap yapamıyor.
- **Veri modeli tek tanımdan:** Excel ve Power BI ayrı ayrı yazılsa ayrışırdı → ikisi tek tanımdan üretiliyor → rapor görselleri de koddan üretildiği için Desktop'ta yapılan görsel değişiklik üreticiye taşınmalı.
- **Pano = rapor testi:** Temel farkı gözden kaçmıştı → toplamlar her sürümde karşılaştırılıyor → örnek veri dışındaki durumları sınamıyor.

---
Son güncelleme: 2 Aralık 2026.
