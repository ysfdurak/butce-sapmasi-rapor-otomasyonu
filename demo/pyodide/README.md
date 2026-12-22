# Pyodide (depoda tutulan alt küme)

Tarayıcı demosu Python motorunu **kendi adresinden** yükler. CDN'e istek atılmaz; kurum ağı
cdn.jsdelivr.net'i engellese de demo açılır (Aralık 2026).

- Kaynak: npm `pyodide@314.0.7` paketi, dosyalar değiştirilmedi. SHA-256 değerleri `314.0.7/SHA256SUMS` içinde.
- Lisans: Mozilla Public License 2.0 (`314.0.7/LICENSE-pyodide.txt`). Projenin lisansına tabi değildir.

## Sürüm yükseltme

1. `npm install --no-save --ignore-scripts pyodide@YENİ` ile paketi boş bir klasöre indir.
2. Aynı beş dosyayı `demo/pyodide/YENİ/` klasörüne kopyala, `sha256sum` ile `SHA256SUMS` yaz, eski klasörü sil.
3. `demo/worker.js` içindeki `PYODIDE_SURUM` değerini değiştir.
4. `python tools/demo_tarayici_test.py` çalıştır.
