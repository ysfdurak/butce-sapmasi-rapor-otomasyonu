# Tarayıcı demosu

Adres: https://butce.ysfdurak.com/ (Cloudflare Workers; kök adres `/demo/`'ya açılır)
Eski adres: https://ysfdurak.github.io/butce-sapmasi-rapor-otomasyonu/demo/ (GitHub Pages, çalışmaya devam eder)

## Yayın (Cloudflare)

Diğer portföy uygulamalarıyla aynı yöntem: depo kökündeki `wrangler.jsonc`, Cloudflare Workers Builds ile `main`'e her gönderimde yayınlanır ve `butce.ysfdurak.com` alan adını kendisi bağlar.

| Dosya | Görevi |
|---|---|
| `wrangler.jsonc` | Worker adı (`butce-sapmasi`), yayın kökü (depo kökü), alan adı |
| `.assetsignore` | Beyaz liste: yalnız `demo/` ve `python/` (testler hariç) yüklenir; makro, Power Query, belgeler yüklenmez |
| `_redirects` | `/` → `/demo/` |
| `_headers` | Güvenlik başlıkları; CSP `demo/index.html` meta etiketinde, çerçeve yasağı burada |

Yayın kökü depo kökü, çünkü demo hesap kodunu `../python/` altından okur (kopya yok). Yeni bir dosya demoya gerekiyorsa `python/` altında olduğu sürece kendiliğinden yayına girer.

**İlk kurulum (bir kez, Cloudflare panelinden):** Workers & Pages → Create → Import a repository → `butce-sapmasi-rapor-otomasyonu` → derleme komutu boş, dağıtım komutu `npx wrangler deploy`. İlk yayından sonra alan adı kendiliğinden bağlanır.

Demo, Python sürümünü **kurulum ve sunucu olmadan** ziyaretçinin tarayıcısında çalıştırır. Hesap kodu (`model.py`, `butce.py`, `analiz.py` …) ve arayüz (`python/web/`) masaüstü sürümüyle **aynı dosyalardır**; demo için kopyalanmaz. Masaüstünde yapılan her düzeltme demoya da yansır.

## Nasıl çalışıyor?

```
Tarayıcı sekmesi                          Web Worker (arka plan)
───────────────                           ──────────────────────
python/web/app.js  ── fetch("/api/…") ─▶  demo/bridge.js isteği yakalar
                                           │ postMessage
                                           ▼
                                          demo/worker.js
                                           • Pyodide (WebAssembly Python 3.14) yüklenir
                                           • manifest.json'daki .py, wheel ve örnek .xlsx
                                             dosyaları sanal diske (/app) yazılır
                                           • demo/adapter.py → app.Handler yönlendirmesi
```

| Dosya | Görevi |
|---|---|
| `demo/index.html` | `python/web/index.html` kabuğunun demo sürümü: yükleme ekranı ve alt bilgi bandı |
| `demo/bridge.js` | `app.js`'in `/api/…` ve `/download/…` isteklerini worker'a yönlendirir; dosya seçimini tarayıcı seçicisine, indirmeleri Blob'a çevirir |
| `demo/worker.js` | Pyodide'i yükler, dosyaları sanal diske yazar, istekleri Python'a iletir |
| `demo/adapter.py` | Masaüstündeki `app.Handler` sınıfını HTTP soketi olmadan çağırır; uzun işleri sırayla çalıştırır |
| `demo/manifest.json` | Yüklenecek dosya listesi; `python tools/demo_manifest.py` ile üretilir |

## Açılış zinciri (1 Ocak 2027)

Telefonda yavaş ağda ilk boyama betikleri bekliyordu. `<meta http-equiv="Content-Security-Policy">` Chrome'un önden tarayıcısını (preload scanner) kapatır; `<head>`'deki her engelleyen `<script src>` bir öncekinin çalışması bitince istenir. Head'de üç engelleyen betik vardı: `bridge.js`, İngilizce katalog (`python/web/i18n-en.js`, 86 KB; Türkçe açılışta da iniyordu) ve `i18n.js`. CSP satırı bilerek durur; `<link rel=preload>` başka projede ilk boyamayı geciktirdi.

- `demo/i18n-yukle.js`: engelleyen tek betik (~6 KB). Kataloğu yalnız İngilizce açılışta `defer` ile yazar (öteki defer betiklerden önce çalışır) ve `<html lang>`'ı hemen `en` yapar. Sayfadaki hazır Türkçe metinleri ayrıştırma sürerken her karenin başında ve ayrıştırma bitince küçük sözlükle çevirir: yalnız ayrıştırma sonunu beklemek başka projelerde ilk kareyi bazen Türkçe gösteriyordu. Dil kuralı `i18n.js` ile aynı (`?lang`, yoksa `butce_dil`, yoksa Türkçe). Masaüstünde aynı işi `python/web/ilk.js` yapar.
- `bridge.js` ve `i18n.js` `defer`; sıra korunur (`bridge.js`, `i18n.js`, `app.js`). `i18n.js` defer ile yüklenince gövdeyi bir kez tarar (gözlemci hazır metinleri görmez); masaüstünde engelleyen betik olarak kalır, orada gövde yoktur.
- **Motorun dili:** önceden `bridge.js` `i18n.js`'ten önce çalıştığı için bilgisayarda İngilizce açılışta motor `lang=tr` ile başlıyor, Türkçe örnek seti iniyordu (telefonda İngilizce). Artık yeni sekmede sayfanın dilinde başlar. Dil değişince aynı sekme oturumu kendi dilinde açılır (`sessionStorage` `butce.oturum.dil`): açıklamalar o örnek setin adlarına bağlıdır, aksi hâlde dil değişince kaybolurdu; ekran metnini `i18n.js` çevirir.

| Yerel Lighthouse (gerçek kısıtlama, sıkıştırmasız statik sunucu) | Önce | Sonra |
|---|---|---|
| Türkçe FCP = LCP (iki ölçüm) | 3353 / 3395 ms | 1563 / 1522 ms |
| İngilizce FCP = LCP (iki ölçüm) | 3280 / 3251 ms | 1591 / 1592 ms |

İngilizce açılışın ilk karesi (Playwright, ResizeObserver ilk geri çağrısı): 12 açılışın (4'ü yavaş ağda) 12'si İngilizce; sözlük boşaltılınca 12'de 10 Türkçe. **Koruma:** `tools/demo-acilis-kontrol.mjs` (engelleyen tek betik yükleyici, katalog doğrudan istenmez, sözlük sayfadaki her hazır metni kapsar ve `i18n.js` çevirisiyle aynı; eski hâlde kırmızı), `tools/demo_tarayici_test.py` → `guvenlik` bölümü: yeni sekmede İngilizce açılış motoru İngilizce başlatır, konsol ve CSP hatası yok (eski hâlde kırmızı). `demo/index.html`'e hazır metin eklenince `demo/i18n-yukle.js` sözlüğüne de eklenir.

## Masaüstünden farkları

- **İş parçacığı yok:** Pyodide thread açamaz. Rapor üretimi istek içinde çalışır; adım metni worker iletisiyle pencereye gelir, güvenli durdurma düğmesi yoktur.
- **Dosya seçimi:** Windows penceresi yerine tarayıcı dosya seçicisi. Seçilen dosyalar sanal diske kopyalanır, hiçbir sunucuya gönderilmez.
- **Çıktı klasörü sanaldır:** Raporlar indirme bağlantısıyla verilir.
- **Kayıtlar sekmeyle sınırlıdır:** Açıklamalar, kayıtlı görünümler, seçim ve yüklenen dosyalar sayfa yenilenince ya da dil değişince korunur, yeni sekmede görünmez. `demo/worker.js` değişen dosyaları tarayıcının IndexedDB deposuna (`butce-demo`) yazar; oturum kimliği `sessionStorage`'dadır. Kapanan sekmenin dosyaları, demo bir sonraki açıldığında silinir; o zamana kadar bu bilgisayarın tarayıcısında durur. Hemen silmek için tarayıcıdan site verileri temizlenir. Depo kullanılamıyorsa (gizli pencere gibi) demo yine çalışır, sekmeden çıkarken tarayıcı sorar.
- **Kapat düğmesi gizlidir.**
- **Kullanım ölçümü ve geri bildirim (yalnız demoda):** `demo/olcum.js` yalnız `ysfdurak.github.io` adresinde ortak ölçüm servisini (olcum.ysfdurak.com) yükler. Giden: açılan sayfa adı (`data-page` düğmeleri), "rapor üretildi" işlemi, aktif süre, cihaz türü, dil. Dosya, tutar, bölüm adı gitmez; çerez yok; DNT/GPC'ye uyulur; adrese `?olcum=kapat` eklenince o tarayıcıda kapanır. Masaüstü sürümünün `python/web/app.js` dosyasına dokunulmadı: sayfa geçişleri belge düzeyinde tıklama dinleyicisiyle yakalanır.

## Bakım

- Uçtan uca deneme: `python tools/demo_tarayici_test.py` (Playwright Chromium; tek bölüm için `--bolum telefon`). Sayfanın kendi adresi dışındaki istekler engellenir. CI'da `demo-tarayici` işi çalıştırır; bir bölüm yarıda kalırsa ekran görüntüsü yapıt olarak yüklenir.

- Örnek veri veya yeni bir `.py` modülü eklenince `python tools/demo_manifest.py` çalıştırın. GitHub Actions listenin güncel olduğunu denetler.
- Pyodide dosyaları `demo/pyodide/<sürüm>/` altındadır, sürüm `demo/worker.js` içindeki `PYODIDE_SURUM` satırındadır; yükseltme adımları `demo/pyodide/README.md`'de. Yerel deneme: `python -m http.server` ile repo kökünü açıp `demo/` adresine girin. Motor adresi bağlantıdan değiştirilemez (güvenlik).
- Yayın: GitHub Pages, `main` dalının kök klasöründen.
