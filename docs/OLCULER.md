# Ölçü kataloğu (Power Pivot ve Power BI)

Bu sayfa `tools/model_uret.py` ile `tools/model_tanim.py`'den üretilir; elle düzenlemeyin.
Excel'deki Power Pivot modeli ve Power BI projesi **aynı** tabloları, ilişkileri ve DAX ölçülerini kullanır.
Kurulum ve kullanım: [POWER_PIVOT.md](POWER_PIVOT.md).

## Tablolar

| Tablo | Power Query | Ne tutar |
| --- | --- | --- |
| Gider | [`Model_Gider.pq`](../powerquery/model/Model_Gider.pq) | Olgu tablosu: bölüm × gider kodu × ay. Gerçekleşen, güncel bütçe ve ilk (yıl başı) bütçe. |
| Bölüm | [`Model_Bolum.pq`](../powerquery/model/Model_Bolum.pq) | Direktörlük › Müdürlük › Bölüm hiyerarşisi. Kaynak Var = 0: bölümün kapanış dosyası yok. |
| Kalem | [`Model_Kalem.pq`](../powerquery/model/Model_Kalem.pq) | Gider kalemi ve gider grubu (Ayarlar › Gider Eşleştirme, Gider Grupları). |
| Takvim | [`Model_Takvim.pq`](../powerquery/model/Model_Takvim.pq) | Ay düzeyinde takvim. AyNo = Yıl × 12 + Ay − 1; önceki yılın aynı ayı AyNo − 12. |
| Adet | [`Model_Adet.pq`](../powerquery/model/Model_Adet.pq) | Bölüm × ay işlem adedi (gerçekleşen ve bütçe). |
| Ciro | [`Model_Ciro.pq`](../powerquery/model/Model_Ciro.pq) | Şirket cirosu, ay düzeyinde (gerçekleşen ve bütçe). |
| Ayar | [`Model_Ayar.pq`](../powerquery/model/Model_Ayar.pq) | Ayarlar.xlsx'teki sayısal eşikler (önemlilik tutarı ve oranı…). |

## İlişkiler (hepsi çoktan bire, tek yönlü filtre)

| Çok taraf | Tek taraf |
| --- | --- |
| Gider[Bölüm] | Bölüm[Bölüm] |
| Gider[Kod] | Kalem[Kod] |
| Gider[AyNo] | Takvim[AyNo] |
| Adet[Bölüm] | Bölüm[Bölüm] |
| Adet[AyNo] | Takvim[AyNo] |
| Ciro[AyNo] | Takvim[AyNo] |

## Ölçüler

### Sapma

**Gerçekleşen** · TL, ondalıksız · tablo: Gider

Seçili aylarda gerçekleşen gider. Kapanışı geçmiş bir ayda tutar boşsa veya kapsamdaki bir bölümün kapanış dosyası yoksa sonuç boştur (sıfır sayılmaz).

```dax
Gerçekleşen :=
VAR EksikKaynak = CALCULATE ( COUNTROWS ( 'Bölüm' ), 'Bölüm'[Kaynak Var] = 0 )
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), Gider[Kapandı] = 1, ISBLANK ( Gider[Gerçekleşen Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[Gerçekleşen Tutar] ) )
```

**Bütçe** · TL, ondalıksız · tablo: Gider

Seçili aylarda güncel bütçe (kapanış dosyasındaki bütçe). Bütçe yalnız kapanış yılı için vardır.

```dax
Bütçe :=
VAR EksikKaynak = CALCULATE ( COUNTROWS ( 'Bölüm' ), 'Bölüm'[Kaynak Var] = 0 )
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), ISBLANK ( Gider[Bütçe Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[Bütçe Tutar] ) )
```

**Sapma** · TL, ondalıksız · tablo: Gider

Gerçekleşen − bütçe. Pozitif = bütçe aşımı (Aleyhte), negatif = bütçe altı (Lehte).

```dax
Sapma :=
IF (
    ISBLANK ( [Gerçekleşen] ) || ISBLANK ( [Bütçe] ),
    BLANK (),
    [Gerçekleşen] - [Bütçe]
)
```

**Sapma %** · yüzde · tablo: Gider

Sapma / bütçe. Bütçe sıfır veya boşsa boş.

```dax
Sapma % :=
DIVIDE ( [Sapma], [Bütçe] )
```

**Yön** · metin · tablo: Gider

Aleyhte (sapma > 0), Lehte (sapma < 0) veya Bütçede.

```dax
Yön :=
VAR S = [Sapma]
RETURN
    IF ( ISBLANK ( S ), BLANK (), IF ( S > 0, "Aleyhte", IF ( S < 0, "Lehte", "Bütçede" ) ) )
```

**Önemli Sapma Sayısı** · adet · tablo: Gider

Bölüm × gider kalemi düzeyinde |sapma| ≥ önemlilik tutarı VE |sapma / bütçe| ≥ önemlilik oranı olan kalem sayısı. Bütçe sıfırsa yalnız tutar eşiği uygulanır; bütçe yoksa kalem sayılmaz.

```dax
Önemli Sapma Sayısı :=
VAR Tutar = [Önemlilik Tutarı]
VAR Oran = [Önemlilik Oranı]
VAR Kalemler =
    FILTER (
        SUMMARIZE ( Gider, 'Bölüm'[Bölüm], Kalem[Kod] ),
        VAR S = [Sapma]
        VAR B = [Bütçe]
        RETURN
            NOT ISBLANK ( S ) && NOT ISBLANK ( B )
                && ABS ( S ) >= Tutar
                && ( B = 0 || ABS ( DIVIDE ( S, B ) ) >= Oran )
    )
RETURN
    COUNTROWS ( Kalemler ) + 0
```

### Bütçe sürümleri

**İlk Bütçe** · TL, ondalıksız · tablo: Gider

Bölümün bu yıl okunan ilk kapanış dosyasındaki bütçe (yıl başı bütçesi).

```dax
İlk Bütçe :=
VAR EksikKaynak = CALCULATE ( COUNTROWS ( 'Bölüm' ), 'Bölüm'[Kaynak Var] = 0 )
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), ISBLANK ( Gider[İlk Bütçe Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[İlk Bütçe Tutar] ) )
```

**Bütçe Değişimi** · TL, ondalıksız · tablo: Gider

Güncel bütçe − ilk bütçe: yıl içindeki bütçe revizyonlarının toplam etkisi.

```dax
Bütçe Değişimi :=
IF (
    ISBLANK ( [Bütçe] ) || ISBLANK ( [İlk Bütçe] ),
    BLANK (),
    [Bütçe] - [İlk Bütçe]
)
```

### Önceki yıl

**Önceki Yıl Gerçekleşen** · TL, ondalıksız · tablo: Gider

Seçili ayların bir yıl önceki aynı aylarındaki gerçekleşen (Ocak, Mart, Mayıs seçiliyse önceki yılın da yalnız bu üç ayı).

```dax
Önceki Yıl Gerçekleşen :=
VAR Aylar = VALUES ( Takvim[AyNo] )
RETURN
    CALCULATE (
        [Gerçekleşen],
        FILTER ( ALL ( Takvim ), CONTAINS ( Aylar, Takvim[AyNo], Takvim[AyNo] + 12 ) )
    )
```

**Yıllık Değişim** · TL, ondalıksız · tablo: Gider

Gerçekleşen − önceki yıl gerçekleşen.

```dax
Yıllık Değişim :=
IF (
    ISBLANK ( [Gerçekleşen] ) || ISBLANK ( [Önceki Yıl Gerçekleşen] ),
    BLANK (),
    [Gerçekleşen] - [Önceki Yıl Gerçekleşen]
)
```

**Yıllık Değişim %** · yüzde · tablo: Gider

Yıllık değişim / önceki yıl gerçekleşen.

```dax
Yıllık Değişim % :=
DIVIDE ( [Yıllık Değişim], [Önceki Yıl Gerçekleşen] )
```

### Yıl sonu

**Yıllık Bütçe** · TL, ondalıksız · tablo: Gider

Kapanış yılının 12 aylık bütçesi. Ay seçiminden bağımsızdır; bölüm ve kalem seçimine uyar.

```dax
Yıllık Bütçe :=
CALCULATE ( [Bütçe], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl" )
```

**Yıl Başından Gerçekleşen** · TL, ondalıksız · tablo: Gider

Ocak–kapanış ayı gerçekleşen (kapanış yılı). Ay seçiminden bağımsızdır.

```dax
Yıl Başından Gerçekleşen :=
CALCULATE ( [Gerçekleşen], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl", Takvim[Ay Durumu] = "Kapandı" )
```

**Yıl Sonu Tahmini** · TL, ondalıksız · tablo: Gider

Yöntem 1: Ocak–kapanış gerçekleşen + kalan ayların bütçesi.

```dax
Yıl Sonu Tahmini :=
VAR Gerceklesen = [Yıl Başından Gerçekleşen]
VAR Kalan = CALCULATE ( [Bütçe], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl", Takvim[Ay Durumu] = "Açık" )
RETURN
    IF ( ISBLANK ( Gerceklesen ), BLANK (), Gerceklesen + Kalan )
```

**Yıl Sonu Farkı** · TL, ondalıksız · tablo: Gider

Yıl sonu tahmini − yıllık bütçe. Pozitif = yıl sonunda bütçe aşımı bekleniyor.

```dax
Yıl Sonu Farkı :=
IF (
    ISBLANK ( [Yıl Sonu Tahmini] ) || ISBLANK ( [Yıllık Bütçe] ),
    BLANK (),
    [Yıl Sonu Tahmini] - [Yıllık Bütçe]
)
```

**Gidişe Göre Yıl Sonu** · TL, ondalıksız · tablo: Gider

Yöntem 2 (aylık ortalama gidiş): Ocak–kapanış gerçekleşen / kapanış ayı × 12.

```dax
Gidişe Göre Yıl Sonu :=
DIVIDE ( [Yıl Başından Gerçekleşen] * 12, [Kapanış Ayı No] )
```

### Birim maliyet

**Gerçekleşen Adet** · adet · tablo: Adet

Seçili aylarda gerçekleşen işlem adedi.

```dax
Gerçekleşen Adet :=
SUM ( Adet[İşlem Adedi] )
```

**Bütçe Adet** · adet · tablo: Adet

Seçili aylarda bütçe işlem adedi.

```dax
Bütçe Adet :=
SUM ( Adet[Bütçe İşlem Adedi] )
```

**Birim Maliyet** · TL, 2 ondalık · tablo: Gider

Gerçekleşen gider / gerçekleşen işlem adedi (TL / işlem).

```dax
Birim Maliyet :=
DIVIDE ( [Gerçekleşen], [Gerçekleşen Adet] )
```

**Bütçe Birim Maliyet** · TL, 2 ondalık · tablo: Gider

Bütçe / bütçe işlem adedi.

```dax
Bütçe Birim Maliyet :=
DIVIDE ( [Bütçe], [Bütçe Adet] )
```

### Ciro

**Ciro Tutarı** · TL, ondalıksız · tablo: Ciro

Seçili aylarda şirket cirosu (gerçekleşen).

```dax
Ciro Tutarı :=
SUM ( Ciro[Ciro] )
```

**Gider / Ciro** · yüzde · tablo: Gider

Kapsamdaki gerçekleşen gider / şirket cirosu.

```dax
Gider / Ciro :=
DIVIDE ( [Gerçekleşen], [Ciro Tutarı] )
```

### Yardımcı

**Kapanış Ayı No** · sayı · tablo: Gider

Kapanış ayının numarası (1–12). Ay seçiminden bağımsızdır.

```dax
Kapanış Ayı No :=
CALCULATE ( MAX ( Takvim[Ay] ), ALL ( Takvim ), Takvim[Kapanış Ayı] = 1 )
```

**Önemlilik Tutarı** · TL, ondalıksız · tablo: Gider

Ayarlar › onemlilik_tutari (TL).

```dax
Önemlilik Tutarı :=
CALCULATE ( MAX ( Ayar[Değer] ), Ayar[Ad] = "onemlilik_tutari" )
```

**Önemlilik Oranı** · yüzde · tablo: Gider

Ayarlar › onemlilik_orani (0,10 = %10).

```dax
Önemlilik Oranı :=
CALCULATE ( MAX ( Ayar[Değer] ), Ayar[Ad] = "onemlilik_orani" )
```
