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
