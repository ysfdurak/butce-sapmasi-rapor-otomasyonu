# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/` altındaki proje rehberindedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 5.9.0 |
| **Son doğrulama** | 2026-12-07 · V5.9.0 OPEX / ciro Genel durumda (TR/EN tarayıcıda denendi); makro İngilizcesi Windows Excel'de denendi (sentetik test 188/188, rapor sayfaları İngilizce); V5.8.0 İngilizce rapor: örnek rapor TR/EN LibreOffice'te yeniden hesaplandı, 102.696 formül aynı |
| **Test** | `pytest` + VBA araç kontrolü + demo manifest denetimi + arayüz dili denetimi (`tools/dil-kontrol.mjs`) + PQTest (Butce_Veri, açıklama, veri modeli) + TMDL (TOM) + PBIR şeması |
| **Demo** | https://butce.ysfdurak.com/demo/ |
| **Yayın** | Tarayıcı demosu Cloudflare; Python/Excel paketleri GitHub Releases |
| **Bilinen sınır** | Gerçek kurum verisiyle pilot yok. VBA sürümü bakım modunda (yeni özellik yok); hata düzeltmesinden sonra Windows’ta elle denenmeli. DAX ölçüleri CI'da çalıştırılamaz; Excel ve Power BI Desktop'ta MODEL_BEKLENEN.md ile doğrulanmalı. |
| **Sonraki adım** | Power Pivot modelini (`powerpivot/Model_Kur.ps1`) ve `powerbi/Butce_Sapma.pbip`'i Windows'ta MODEL_BEKLENEN.md ile karşılaştır; Makroda Türkçeye geri dönüşü Windows’ta dene; Power Query şablonunu gerçek kurum verisiyle dene (örnek veriyle gerçek Excel'de 7 Aralık 2026'da denendi). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
