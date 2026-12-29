# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/` altındaki proje rehberindedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 5.12.1 |
| **Son doğrulama** | 2026-12-29 · `Kurulum.vbs` (paket 5.12.1, makro 5.11.7) gerçek Excel'de: VBA erişimi kapalıyken uyarıyla durdu, açıkken sıfırdan kurdu ve var olan dosyayı yedekleyip güncelledi; iki durumda sentetik test 198/198, raporda 68 beklenen tutarın 68'i aynı · önceki: 2026-12-28 · V5.12.1: eksi yazımları; makro 5.11.7 gerçek Excel'de (Microsoft Excel, Windows 11): sentetik hesap testi 198/198, 5 rapor üretildi, direktörlük raporunda 17 özet satırının 17'si beklenenle aynı, `(1.000,50)`, `2.500,25-` ve `−750,10 TL` yazılı kaynakta genel toplamlar değişmedi, panel İngilizceye geçti; `Kurulum.vbs` yeniden denenmedi · önceki: 2026-12-24 · V5.12.0: 281 Python testi, yeni sürüm şeridi TR/EN bilgisayar ve telefonda; makronun "Yeni sürüm var mı?" düğmesine gerçek Excel'de basılmadı · önceki: 2026-12-22 · örnek veri gerçek enflasyona göre yenilendi (211 Python testi, VBA araç kontrolü; makro gerçek Excel'de yeniden koşulmadı) · önceki: 2026-12-19 · kullanıcı kararı: sapma kartlarında Aleyhte/Lehte, tekerlek düzeltmesi, ortak ekran testi (yerelde düzen 9 denetim 0 bulgu, yön kuralı eski kodda kırmızı yenide yeşil) · önceki: 2026-12-16 · V5.10.0: eksik veride dürüst sonuç ve kaybolmayan açıklamalar; 193 Python testi, demonun uçtan uca denemesi (75 kontrol), rapor formül sonuçlarının LibreOffice ile karşılaştırması, Power Query şablon karşılaştırması (LibreOffice) ve dil denetimi geçti; gerçek Excel'de denenmedi · önceki: 2026-12-14 · Geri bildirim ver: Excel makro 5.10.0 panel düğmesi ve yerel Python arayüzünde ortak düğme; kurum geri-bildirim.json; Python testleri 146+5 geçti, vba_araclari kontrol 0 sorun · önceki: 2026-12-08 · tarayıcı demosu: CDN engelinde TR/EN anlaşılır başlatma iletisi, telefonda 44 px düğmeler; ortak ajan (gezgin, telefon, erişilebilirlik) 0 bulgu; 146 Python testi, dil denetimi geçti · önceki: 2026-12-07 · V5.9.0 OPEX / ciro Genel durumda (TR/EN tarayıcıda denendi); makro İngilizcesi Windows Excel'de denendi (sentetik test 188/188, rapor sayfaları İngilizce); V5.8.0 İngilizce rapor: örnek rapor TR/EN LibreOffice'te yeniden hesaplandı, 102.696 formül aynı |
| **Test** | `pytest` + VBA araç kontrolü + demo manifest denetimi + arayüz dili denetimi (`tools/dil-kontrol.mjs`) + demo uçtan uca (`tools/demo_tarayici_test.py`) |
| **Demo** | https://butce.ysfdurak.com/demo/ |
| **Yayın** | Tarayıcı demosu Cloudflare; Python/Excel paketleri GitHub Releases |
| **Bilinen sınır** | Gerçek kurum verisiyle pilot yok. VBA sürümü bakım modunda (yeni özellik yok); hata düzeltmesinden sonra Windows’ta elle denenmeli. |
| **Sonraki adım** | Makroda Türkçeye geri dönüşü Windows’ta dene; Power Query şablonunu gerçek kurum verisiyle dene (örnek veriyle gerçek Excel'de 7 Aralık 2026'da denendi). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
