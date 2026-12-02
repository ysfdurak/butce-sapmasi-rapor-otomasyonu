// Model_Adet — bölüm × ay işlem adedi (gerçekleşen ve bütçe). Birim maliyet = gider / adet.
// Kapanış ayından sonraki gerçekleşen adet boş bırakılır (kaynakta 0 gelse bile).
let
    Kaynak = Butce_Veri,
    Kapanis = Table.SelectRows(Kaynak, each [Tablo] = "Kapanis"){0},
    KapanisYili = Kapanis[#"Yıl"],
    KapanisAyi = Kapanis[#"Sayı"],
    Adet = Table.SelectRows(Kaynak, each [Tablo] = "Adet"),
    Satirlar = List.Combine(List.Transform(Table.ToRecords(Adet), (r) => List.Transform({1 .. 12}, (m) =>
        let kapandi = r[#"Yıl"] < KapanisYili or (r[#"Yıl"] = KapanisYili and m <= KapanisAyi) in
        [#"Bölüm" = r[#"Bölüm"],
         AyNo = r[#"Yıl"] * 12 + m - 1,
         #"İşlem Adedi" = if kapandi then Record.Field(r, "G" & Text.From(m)) else null,
         #"Bütçe İşlem Adedi" = Record.Field(r, "B" & Text.From(m))]))),
    Tablo = Table.FromRecords(Satirlar,
        type table [#"Bölüm" = text, AyNo = Int64.Type, #"İşlem Adedi" = nullable number, #"Bütçe İşlem Adedi" = nullable number]),
    Sonuc = Table.SelectRows(Tablo, each [#"İşlem Adedi"] <> null or [#"Bütçe İşlem Adedi"] <> null)
in
    Sonuc
