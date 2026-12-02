# Veri modeli: beklenen değerler (elle kontrol)

Bu sayfa `python tools/model_beklenen.py --yaz` ile örnek veriden üretilir; elle düzenlemeyin.
Power Pivot (Excel) ve Power BI'da aynı seçimle aynı sayıları görmelisiniz. Kurulum: [POWER_PIVOT.md](POWER_PIVOT.md).

Örnek veri: `python/ornek/Ayarlar.xlsx`, kapanış 2026-10. Ölçüler Python motorunun sonuçlarıyla `python/tests/test_model.py` içinde karşılaştırılır (yıl sonu tahmini, önemli sapma sayısı).

| Ölçü | Direktörlük · Ocak–kapanış (dilimleyiciler boş) | Yalnız kapanış ayı | Depolama müdürlüğü · Ocak, Mart, Mayıs | Personel Giderleri grubu · Ocak–kapanış |
| --- | ---: | ---: | ---: | ---: |
| Gerçekleşen | 3.449.383.390 | 358.066.542 | 293.668.364 | 1.555.604.274 |
| Bütçe | 3.440.938.980 | 393.352.302 | 292.546.998 | 1.551.796.011 |
| Sapma | 8.444.410 | -35.285.760 | 1.121.366 | 3.808.264 |
| Sapma % | %0,2 | %-9,0 | %0,4 | %0,2 |
| Yön | Aleyhte | Lehte | Aleyhte | Aleyhte |
| İlk Bütçe | 3.440.938.980 | 393.352.302 | 292.546.998 | 1.551.796.011 |
| Bütçe Değişimi | 0 | 0 | 0 | 0 |
| Önceki Yıl Gerçekleşen | 3.004.130.755 | 308.543.983 | 255.685.463 | 1.354.804.066 |
| Yıllık Değişim % | %14,8 | %16,1 | %14,9 | %14,8 |
| Yıl Başından Gerçekleşen | 3.449.383.390 | 3.449.383.390 | 1.110.288.465 | 1.555.604.274 |
| Yıllık Bütçe | 4.108.586.426 | 4.108.586.426 | 1.097.977.701 | 1.852.891.917 |
| Yıl Sonu Tahmini | 4.117.030.836 | 4.117.030.836 | 1.287.642.474 | 1.856.700.181 |
| Yıl Sonu Farkı | 8.444.410 | 8.444.410 | 189.664.773 | 3.808.264 |
| Gidişe Göre Yıl Sonu | 4.139.260.068 | 4.139.260.068 | 1.332.346.158 | 1.866.725.129 |
| Gerçekleşen Adet | 69.216.031 | 7.968.761 | 5.056.677 | 69.216.031 |
| Birim Maliyet | 49,84 | 44,93 | 58,08 | 22,47 |
| Bütçe Birim Maliyet | 50,66 | 52,87 | 60,64 | 22,85 |
| Gider / Ciro | %19,4 | %17,4 | %5,2 | %8,7 |
| Önemli Sapma Sayısı | 150 | 3 | 0 | 36 |

Seçim nasıl yapılır:

- **Power BI** (`Bütçe sapması` sayfası; sayfa filtresi Dönem = Bu yıl ve Ay Durumu = Kapandı): Ay Adı, Müdürlük ve Gider Grubu dilimleyicileri.
- **Excel Power Pivot** (`Pano` sayfası): aynı alanların dilimleyicileri. Ay seçimini **Ay Adı** dilimleyicisinde Ctrl ile çoklu yapın.

Yıl Başından Gerçekleşen, Yıllık Bütçe, Yıl Sonu Tahmini ve Gidişe Göre Yıl Sonu ay seçiminden bağımsızdır.
