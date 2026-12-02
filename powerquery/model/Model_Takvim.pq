// Model_Takvim — ay düzeyinde takvim. Anahtar AyNo = Yıl × 12 + Ay − 1 (ardışık tamsayı; önceki yıl = AyNo − 12).
// Ay Sıralı ("01 Ocak") Excel'de alfabetik sıralamada da doğru sıralanır (Power Pivot'ta sıralama sütunu kodla atanamaz).
// Dönem: "Bu yıl" (kapanış yılı), "Geçen yıl", "Daha önce". Ay Durumu: "Kapandı" / "Açık" (kapanış ayından sonrası).
let
    Kaynak = Butce_Veri,
    Kapanis = Table.SelectRows(Kaynak, each [Tablo] = "Kapanis"){0},
    KapanisYili = Kapanis[#"Yıl"],
    KapanisAyi = Kapanis[#"Sayı"],
    Yillar = List.Select(Table.SelectRows(Kaynak, each List.Contains({"Gider", "Adet", "Ciro"}, [Tablo]))[#"Yıl"], each _ <> null),
    IlkYil = List.Min(Yillar & {KapanisYili}),
    AyAdlari = {"Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık"},
    Satirlar = List.Combine(List.Transform({IlkYil .. KapanisYili}, (y) => List.Transform({1 .. 12}, (m) =>
        [AyNo = y * 12 + m - 1,
         Tarih = #date(y, m, 1),
         #"Yıl" = y,
         Ay = m,
         #"Ay Adı" = AyAdlari{m - 1},
         #"Ay Kısa" = Text.Start(AyAdlari{m - 1}, 3),
         #"Ay Sıralı" = Text.PadStart(Text.From(m), 2, "0") & " " & AyAdlari{m - 1},
         #"Dönem Kodu" = Text.From(y) & "-" & Text.PadStart(Text.From(m), 2, "0"),
         #"Dönem" = if y = KapanisYili then "Bu yıl" else if y = KapanisYili - 1 then "Geçen yıl" else "Daha önce",
         #"Ay Durumu" = if y < KapanisYili or m <= KapanisAyi then "Kapandı" else "Açık",
         #"Kapanış Ayı" = if y = KapanisYili and m = KapanisAyi then 1 else 0]))),
    Sonuc = Table.FromRecords(Satirlar,
        type table [AyNo = Int64.Type, Tarih = date, #"Yıl" = Int64.Type, Ay = Int64.Type, #"Ay Adı" = text,
            #"Ay Kısa" = text, #"Ay Sıralı" = text, #"Dönem Kodu" = text, #"Dönem" = text, #"Ay Durumu" = text, #"Kapanış Ayı" = Int64.Type])
in
    Sonuc
