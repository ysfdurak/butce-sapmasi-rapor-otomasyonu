# Bütçe Sapması ve Ay Kapanışı: kurumda kurulum

Windows bilgisayarda çalışır; sunucu, veritabanı ya da internet bağlantısı gerekmez. Veri ve raporlar kullanıcının
seçtiği klasörde kalır. Üç yol var; kurumun kısıtına göre birini seçin:

| Paket ([Sürümler](https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu/releases)) | Ne gerekir | Ne zaman |
|---|---|---|
| `butce-sapmasi-powerquery-<sürüm>.zip` | Yalnız masaüstü Excel (makro **gerekmez**) | **Kurumlar için önerilen**: makrolar kapalı, Python kurulamıyorsa |
| `butce-sapmasi-python-<sürüm>.zip` | Python 3.9+ (openpyxl pakette gelir, pip gerekmez) | Yedi sayfalık yerel pano isteniyorsa |
| `butce-sapmasi-excel-makro-<sürüm>.zip` | Excel + makro izni | Eski kullanıcılar (bakım modunda) |

## 1. İndirip doğrulayın

```powershell
Get-FileHash .\butce-sapmasi-powerquery-<sürüm>.zip -Algorithm SHA256   # SHA256SUMS.txt ile karşılaştırın
```

Zip'i açın; alt klasörlerin düzenini koruyun. İnternetten indirilen dosyalarda Windows "Mark of the Web" işareti
koyar: zip'e sağ tık → **Özellikler → Engellemeyi kaldır** (yoksa Excel makroları ve Power Query dış kaynaklarını engeller).

## 2. Yollar

- **Power Query (makrosuz):** `Butce_Rapor_Sablonu.xlsx`'i açın, `Butce_Veri.pq` sorgusunu yapıştırın, **Veri → Tümünü Yenile**. Ayrıntı: pakette `POWER_QUERY.md`.
- **Python:** `python\Baslat.bat` (Python'u kendisi bulur; Anaconda dışından açılan bozuk Python'u atlar). Tarayıcıda yalnız `127.0.0.1` adresinde açılır. Ayrıntı: `BASLANGIC.md`.
- **Excel VBA:** `makro\Kurulum.vbs` (VBA proje erişimi gerekir) ya da elle kurulum. Ayrıntı: `makro\KULLANIM.md`.

**Önce sentetik veriyle deneyin:** paketlerde örnek veri ve beklenen sonuçlar var (`BASLANGIC.md` → "Beklenen demo değerleri"); kendi verinize geçmeden sonuçların tuttuğunu görün.

## 3. Kurumsal dağıtım

| Yöntem | Not |
|---|---|
| Ağ paylaşımı | Power Query şablonunu salt okunur bir paylaşıma koyun; kullanıcı kendi klasörüne kopyalar. |
| Intune / SCCM | Python paketi: klasörü `C:\Program Files\ButceSapmasi` altına kopyalayan betik + `Baslat.bat` kısayolu. Python'u ayrıca dağıtın (ya da Power Query yolunu seçin). |
| Makro politikası | VBA yolu için "Güvenilir konum" tanımlanmalı; kurumlarda Power Query yolu bu yüzden önerilir. |

## 4. BT için: veri nerede, dışarıya ne gider?

| Soru | Cevap |
|---|---|
| Veri nerede? | Kullanıcının seçtiği kaynak ve çıktı klasörlerinde (Excel dosyaları). Python sürümü yalnız açıklama kaydı için yerel bir SQLite dosyası tutar. |
| Dışarıya ne gider? | Hiçbir veri. Python sürümü yalnız `127.0.0.1`'i dinler; ağdan erişilemez. Yeni sürüm denetimi isteğe bağlıdır: kullanıcı ekrandaki soruya "Evet, bak" demeden (ya da **Yeni sürüm var mı?** düğmesine basmadan) ağ bağlantısı kurulmaz; izinle haftada bir `api.github.com`'dan yalnız son sürümün numarası okunur. |
| Güncelleme? | Kendiliğinden güncellenmez; yeni sürüm aynı yolla dağıtılır. Python sürümü yenisi çıkınca ekranın üstünde haber verir; Excel makrosundaki **Yeni sürüm var mı?** yalnız indirme sayfasını açar. Power Query şablonunda haber yoktur. |
| Sürüm haberini kapatmak | `Baslat.bat`'ın (makroda çalışma kitabının) yanına `guncelleme.json` koyun: `{"kapali": true}`. Soru, denetim ve düğme kalkar; makroda düğme, panel yeniden hazırlanınca kalkar. |

## 5. Kullanıyorsanız haber verin (isteğe bağlı)

[Bir e-posta](mailto:iletisim@ysfdurak.com?subject=B%C3%BCt%C3%A7e%20Sapmas%C4%B1%20kurumda%20kullan%C4%B1l%C4%B1yor) bizi sevindirir
ve güvenlik güncellemelerinden haberdar olmanızı sağlar.

## 6. Lisans

PolyForm Shield 1.0.0: kişisel, okul ve kurum içi kullanım ücretsizdir ve izin gerektirmez (`LICENSE.md`).

---

## English summary

Runs on Windows; no server, database or internet needed; data stays in the user's folders. Three packages on
[Releases](https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu/releases): **Power Query** (Excel only, no macros;
recommended for organisations), **Python** (local dashboard on 127.0.0.1; openpyxl bundled) and **Excel VBA** (maintenance
mode). English users: open `Butce_Rapor_Sablonu_EN.xlsx` with the `Budget_*.pq` queries, or start from `ornek_en/Settings.xlsx`
(Python and macro). Verify with `SHA256SUMS.txt`, unblock the zip (Mark of the Web), try the synthetic data first. No data is sent
out; the Python version may read the latest version number from GitHub once a week, only if the user agrees (put `guncelleme.json` with
`{"kapali": true}` next to `Baslat.bat` to remove it). Licence: PolyForm Shield 1.0.0 (free for personal, school and internal use).
