"""Power Pivot (Excel) ve Power BI veri modelinin TEK tanımı.

Excel'deki Power Pivot modeli (`powerpivot/Model_Kur.ps1`) ile Power BI projesi (`powerbi/`) aynı tablo, ilişki ve
ölçüleri kullanır. İkisi de bu dosyadan üretilir (`tools/model_uret.py`); biri değişip diğeri eski kalamaz.
CI üretilen dosyaların güncel olduğunu denetler.

- TABLOLAR: model tablosu adı → Power Query dosyası (powerquery/model/) ve sütunları.
- ILISKILER: (çok taraf tablo, sütun) → (tek taraf tablo, sütun). Hepsi tek yönlü, çoktan bire.
- OLCULER: sırayla eklenir; bir ölçü yalnız kendinden ÖNCE tanımlanan ölçülere başvurabilir
  (Excel'de ModelMeasures.Add bu sırayı ister).

Biçim türleri: tutar (#.##0), birim (#.##0,00), adet (#.##0), yuzde (%0,0), sayi (genel), metin.
DAX yalnız Excel 2016+ Power Pivot'ta da bulunan işlevlerle yazıldı (VAR, CALCULATE, FILTER, ALL, CONTAINS,
SUMMARIZE, DIVIDE); REMOVEFILTERS, TREATAS ve hazır zaman zekâsı (SAMEPERIODLASTYEAR) bilerek kullanılmadı.
"""

# (sütun adı, veri türü, ayarlar)  veri türü: metin, tamsayi, ondalik, tarih
TABLOLAR = {
    "Gider": {
        "dosya": "Model_Gider.pq",
        "aciklama": "Olgu tablosu: bölüm × gider kodu × ay. Gerçekleşen, güncel bütçe ve ilk (yıl başı) bütçe.",
        "sutunlar": [
            ("Bölüm", "metin", {"gizli": True}),
            ("Kod", "tamsayi", {"gizli": True}),
            ("AyNo", "tamsayi", {"gizli": True}),
            ("Gerçekleşen Tutar", "ondalik", {"gizli": True}),
            ("Bütçe Tutar", "ondalik", {"gizli": True}),
            ("İlk Bütçe Tutar", "ondalik", {"gizli": True}),
            ("Kapandı", "tamsayi", {"gizli": True}),
        ],
    },
    "Bölüm": {
        "dosya": "Model_Bolum.pq",
        "aciklama": "Direktörlük › Müdürlük › Bölüm hiyerarşisi. Kaynak Var = 0: bölümün kapanış dosyası yok.",
        "sutunlar": [
            ("Bölüm", "metin", {"sirala": "Bölüm Sırası", "anahtar": True}),
            ("Müdürlük", "metin", {"sirala": "Müdürlük Sırası"}),
            ("Direktörlük", "metin", {}),
            ("Lokasyon", "metin", {}),
            ("Bölüm Sırası", "tamsayi", {"gizli": True}),
            ("Müdürlük Sırası", "tamsayi", {"gizli": True}),
            ("Kaynak Var", "tamsayi", {"gizli": True}),
        ],
    },
    "Kalem": {
        "dosya": "Model_Kalem.pq",
        "aciklama": "Gider kalemi ve gider grubu (Ayarlar › Gider Eşleştirme, Gider Grupları).",
        "sutunlar": [
            ("Kod", "tamsayi", {"anahtar": True, "ozetleme_yok": True}),
            ("Gider Kalemi", "metin", {"sirala": "Kalem Sırası"}),
            ("Gider Grubu", "metin", {"sirala": "Grup Sırası"}),
            ("Kalem Sırası", "tamsayi", {"gizli": True}),
            ("Grup Sırası", "tamsayi", {"gizli": True}),
        ],
    },
    "Takvim": {
        "dosya": "Model_Takvim.pq",
        "aciklama": "Ay düzeyinde takvim. AyNo = Yıl × 12 + Ay − 1; önceki yılın aynı ayı AyNo − 12.",
        "sutunlar": [
            ("AyNo", "tamsayi", {"gizli": True, "anahtar": True}),
            ("Tarih", "tarih", {}),
            ("Yıl", "tamsayi", {"ozetleme_yok": True}),
            ("Ay", "tamsayi", {"gizli": True, "ozetleme_yok": True}),
            ("Ay Adı", "metin", {"sirala": "Ay"}),
            ("Ay Kısa", "metin", {"sirala": "Ay"}),
            ("Ay Sıralı", "metin", {}),
            ("Dönem Kodu", "metin", {}),
            ("Dönem", "metin", {}),
            ("Ay Durumu", "metin", {}),
            ("Kapanış Ayı", "tamsayi", {"gizli": True}),
        ],
    },
    "Adet": {
        "dosya": "Model_Adet.pq",
        "aciklama": "Bölüm × ay işlem adedi (gerçekleşen ve bütçe).",
        "sutunlar": [
            ("Bölüm", "metin", {"gizli": True}),
            ("AyNo", "tamsayi", {"gizli": True}),
            ("İşlem Adedi", "ondalik", {"gizli": True}),
            ("Bütçe İşlem Adedi", "ondalik", {"gizli": True}),
        ],
    },
    "Ciro": {
        "dosya": "Model_Ciro.pq",
        "aciklama": "Şirket cirosu, ay düzeyinde (gerçekleşen ve bütçe).",
        "sutunlar": [
            ("AyNo", "tamsayi", {"gizli": True}),
            ("Ciro", "ondalik", {"gizli": True}),
            ("Bütçe Ciro", "ondalik", {"gizli": True}),
        ],
    },
    "Ayar": {
        "dosya": "Model_Ayar.pq",
        "aciklama": "Ayarlar.xlsx'teki sayısal eşikler (önemlilik tutarı ve oranı…).",
        "gizli": True,
        "sutunlar": [
            ("Ad", "metin", {}),
            ("Değer", "ondalik", {}),
        ],
    },
}

ILISKILER = [
    (("Gider", "Bölüm"), ("Bölüm", "Bölüm")),
    (("Gider", "Kod"), ("Kalem", "Kod")),
    (("Gider", "AyNo"), ("Takvim", "AyNo")),
    (("Adet", "Bölüm"), ("Bölüm", "Bölüm")),
    (("Adet", "AyNo"), ("Takvim", "AyNo")),
    (("Ciro", "AyNo"), ("Takvim", "AyNo")),
]

# Yardımcı ifadeler: kapanış dosyası olmayan bölüm varsa toplam boş (Python total / makro kuralı).
_EKSIK_KAYNAK = "CALCULATE ( COUNTROWS ( 'Bölüm' ), 'Bölüm'[Kaynak Var] = 0 )"

# (ad, tablo, klasör, biçim, açıklama, DAX)
OLCULER = [
    (
        "Gerçekleşen", "Gider", "1 Sapma", "tutar",
        "Seçili aylarda gerçekleşen gider. Kapanışı geçmiş bir ayda tutar boşsa veya kapsamdaki bir bölümün kapanış "
        "dosyası yoksa sonuç boştur (sıfır sayılmaz).",
        f"""VAR EksikKaynak = {_EKSIK_KAYNAK}
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), Gider[Kapandı] = 1, ISBLANK ( Gider[Gerçekleşen Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[Gerçekleşen Tutar] ) )""",
    ),
    (
        "Bütçe", "Gider", "1 Sapma", "tutar",
        "Seçili aylarda güncel bütçe (kapanış dosyasındaki bütçe). Bütçe yalnız kapanış yılı için vardır.",
        f"""VAR EksikKaynak = {_EKSIK_KAYNAK}
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), ISBLANK ( Gider[Bütçe Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[Bütçe Tutar] ) )""",
    ),
    (
        "Sapma", "Gider", "1 Sapma", "tutar",
        "Gerçekleşen − bütçe. Pozitif = bütçe aşımı (Aleyhte), negatif = bütçe altı (Lehte).",
        """IF (
    ISBLANK ( [Gerçekleşen] ) || ISBLANK ( [Bütçe] ),
    BLANK (),
    [Gerçekleşen] - [Bütçe]
)""",
    ),
    (
        "Sapma %", "Gider", "1 Sapma", "yuzde",
        "Sapma / bütçe. Bütçe sıfır veya boşsa boş.",
        "DIVIDE ( [Sapma], [Bütçe] )",
    ),
    (
        "Yön", "Gider", "1 Sapma", "metin",
        "Aleyhte (sapma > 0), Lehte (sapma < 0) veya Bütçede.",
        """VAR S = [Sapma]
RETURN
    IF ( ISBLANK ( S ), BLANK (), IF ( S > 0, "Aleyhte", IF ( S < 0, "Lehte", "Bütçede" ) ) )""",
    ),
    (
        "İlk Bütçe", "Gider", "2 Bütçe sürümleri", "tutar",
        "Bölümün bu yıl okunan ilk kapanış dosyasındaki bütçe (yıl başı bütçesi).",
        f"""VAR EksikKaynak = {_EKSIK_KAYNAK}
VAR EksikAy = CALCULATE ( COUNTROWS ( Gider ), ISBLANK ( Gider[İlk Bütçe Tutar] ) )
RETURN
    IF ( EksikKaynak > 0 || EksikAy > 0, BLANK (), SUM ( Gider[İlk Bütçe Tutar] ) )""",
    ),
    (
        "Bütçe Değişimi", "Gider", "2 Bütçe sürümleri", "tutar",
        "Güncel bütçe − ilk bütçe: yıl içindeki bütçe revizyonlarının toplam etkisi.",
        """IF (
    ISBLANK ( [Bütçe] ) || ISBLANK ( [İlk Bütçe] ),
    BLANK (),
    [Bütçe] - [İlk Bütçe]
)""",
    ),
    (
        "Önceki Yıl Gerçekleşen", "Gider", "3 Önceki yıl", "tutar",
        "Seçili ayların bir yıl önceki aynı aylarındaki gerçekleşen (Ocak, Mart, Mayıs seçiliyse önceki yılın da yalnız "
        "bu üç ayı).",
        """VAR Aylar = VALUES ( Takvim[AyNo] )
RETURN
    CALCULATE (
        [Gerçekleşen],
        FILTER ( ALL ( Takvim ), CONTAINS ( Aylar, Takvim[AyNo], Takvim[AyNo] + 12 ) )
    )""",
    ),
    (
        "Yıllık Değişim", "Gider", "3 Önceki yıl", "tutar",
        "Gerçekleşen − önceki yıl gerçekleşen.",
        """IF (
    ISBLANK ( [Gerçekleşen] ) || ISBLANK ( [Önceki Yıl Gerçekleşen] ),
    BLANK (),
    [Gerçekleşen] - [Önceki Yıl Gerçekleşen]
)""",
    ),
    (
        "Yıllık Değişim %", "Gider", "3 Önceki yıl", "yuzde",
        "Yıllık değişim / önceki yıl gerçekleşen.",
        "DIVIDE ( [Yıllık Değişim], [Önceki Yıl Gerçekleşen] )",
    ),
    (
        "Kapanış Ayı No", "Gider", "9 Yardımcı", "sayi",
        "Kapanış ayının numarası (1–12). Ay seçiminden bağımsızdır.",
        "CALCULATE ( MAX ( Takvim[Ay] ), ALL ( Takvim ), Takvim[Kapanış Ayı] = 1 )",
    ),
    (
        "Yıllık Bütçe", "Gider", "4 Yıl sonu", "tutar",
        "Kapanış yılının 12 aylık bütçesi. Ay seçiminden bağımsızdır; bölüm ve kalem seçimine uyar.",
        """CALCULATE ( [Bütçe], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl" )""",
    ),
    (
        "Yıl Başından Gerçekleşen", "Gider", "4 Yıl sonu", "tutar",
        "Ocak–kapanış ayı gerçekleşen (kapanış yılı). Ay seçiminden bağımsızdır.",
        """CALCULATE ( [Gerçekleşen], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl", Takvim[Ay Durumu] = "Kapandı" )""",
    ),
    (
        "Yıl Sonu Tahmini", "Gider", "4 Yıl sonu", "tutar",
        "Yöntem 1: Ocak–kapanış gerçekleşen + kalan ayların bütçesi.",
        """VAR Gerceklesen = [Yıl Başından Gerçekleşen]
VAR Kalan = CALCULATE ( [Bütçe], ALL ( Takvim ), Takvim[Dönem] = "Bu yıl", Takvim[Ay Durumu] = "Açık" )
RETURN
    IF ( ISBLANK ( Gerceklesen ), BLANK (), Gerceklesen + Kalan )""",
    ),
    (
        "Yıl Sonu Farkı", "Gider", "4 Yıl sonu", "tutar",
        "Yıl sonu tahmini − yıllık bütçe. Pozitif = yıl sonunda bütçe aşımı bekleniyor.",
        """IF (
    ISBLANK ( [Yıl Sonu Tahmini] ) || ISBLANK ( [Yıllık Bütçe] ),
    BLANK (),
    [Yıl Sonu Tahmini] - [Yıllık Bütçe]
)""",
    ),
    (
        "Gidişe Göre Yıl Sonu", "Gider", "4 Yıl sonu", "tutar",
        "Yöntem 2 (aylık ortalama gidiş): Ocak–kapanış gerçekleşen / kapanış ayı × 12.",
        "DIVIDE ( [Yıl Başından Gerçekleşen] * 12, [Kapanış Ayı No] )",
    ),
    (
        "Gerçekleşen Adet", "Adet", "5 Birim maliyet", "adet",
        "Seçili aylarda gerçekleşen işlem adedi.",
        "SUM ( Adet[İşlem Adedi] )",
    ),
    (
        "Bütçe Adet", "Adet", "5 Birim maliyet", "adet",
        "Seçili aylarda bütçe işlem adedi.",
        "SUM ( Adet[Bütçe İşlem Adedi] )",
    ),
    (
        "Birim Maliyet", "Gider", "5 Birim maliyet", "birim",
        "Gerçekleşen gider / gerçekleşen işlem adedi (TL / işlem).",
        "DIVIDE ( [Gerçekleşen], [Gerçekleşen Adet] )",
    ),
    (
        "Bütçe Birim Maliyet", "Gider", "5 Birim maliyet", "birim",
        "Bütçe / bütçe işlem adedi.",
        "DIVIDE ( [Bütçe], [Bütçe Adet] )",
    ),
    (
        "Ciro Tutarı", "Ciro", "6 Ciro", "tutar",
        "Seçili aylarda şirket cirosu (gerçekleşen).",
        "SUM ( Ciro[Ciro] )",
    ),
    (
        "Gider / Ciro", "Gider", "6 Ciro", "yuzde",
        "Kapsamdaki gerçekleşen gider / şirket cirosu.",
        "DIVIDE ( [Gerçekleşen], [Ciro Tutarı] )",
    ),
    (
        "Önemlilik Tutarı", "Gider", "9 Yardımcı", "tutar",
        "Ayarlar › onemlilik_tutari (TL).",
        """CALCULATE ( MAX ( Ayar[Değer] ), Ayar[Ad] = "onemlilik_tutari" )""",
    ),
    (
        "Önemlilik Oranı", "Gider", "9 Yardımcı", "yuzde",
        "Ayarlar › onemlilik_orani (0,10 = %10).",
        """CALCULATE ( MAX ( Ayar[Değer] ), Ayar[Ad] = "onemlilik_orani" )""",
    ),
    (
        "Önemli Sapma Sayısı", "Gider", "1 Sapma", "adet",
        "Bölüm × gider kalemi düzeyinde |sapma| ≥ önemlilik tutarı VE |sapma / bütçe| ≥ önemlilik oranı olan kalem "
        "sayısı. Bütçe sıfırsa yalnız tutar eşiği uygulanır; bütçe yoksa kalem sayılmaz.",
        """VAR Tutar = [Önemlilik Tutarı]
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
    COUNTROWS ( Kalemler ) + 0""",
    ),
]


def olcu_adlari():
    return [o[0] for o in OLCULER]
