# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/` altındaki proje rehberindedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 5.8.0 |
| **Son doğrulama** | 2026-12-02 · Power Pivot / Power BI veri modeli: Python testleri, M motoru (PQTest), TOM ve PBIR şema denetimi CI'da |
| **Test** | `pytest` + VBA araç kontrolü + demo manifest + PQTest (Butce_Veri, açıklama, veri modeli) + TMDL (TOM) + PBIR şeması |
| **Demo** | https://butce.ysfdurak.com/demo/ |
| **Yayın** | Tarayıcı demosu Cloudflare; Python/Excel paketleri GitHub Releases |
| **Bilinen sınır** | Gerçek kurum verisiyle pilot yok; VBA sürümü her değişiklikte Windows’ta elle denenmeli; DAX ölçüleri CI'da çalıştırılamaz, Excel ve Power BI Desktop'ta MODEL_BEKLENEN.md ile bir kez elle doğrulanmalı. |
| **Sonraki adım** | Windows’ta Power Pivot kurulumu (`powerpivot/Model_Kur.ps1`) ve `powerbi/Butce_Sapma.pbip` ile beklenen değer kontrolü (kullanıcı). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
