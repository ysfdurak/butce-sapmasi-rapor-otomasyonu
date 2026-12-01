# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/` altındaki proje rehberindedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 5.7.6 |
| **Son doğrulama** | 2026-12-01 · GitHub proje denetim kaydı (GH-001…038) gözden geçirmesi, CI yeşil |
| **Test** | `pytest` + VBA araç kontrolü + demo manifest denetimi |
| **Demo** | https://butce.ysfdurak.com/demo/ |
| **Yayın** | Tarayıcı demosu Cloudflare; Python/Excel paketleri GitHub Releases |
| **Bilinen sınır** | Gerçek kurum verisiyle pilot yok; VBA sürümü her değişiklikte Windows’ta elle denenmeli. |
| **Sonraki adım** | Windows’ta Excel makrosunu son sürümle yeniden dene (kullanıcı). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
