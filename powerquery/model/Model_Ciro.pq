// Model_Ciro — şirket cirosu (gerçekleşen ve bütçe), ay düzeyinde. Gider / ciro oranı için.
let
    Kaynak = Butce_Veri,
    Kapanis = Table.SelectRows(Kaynak, each [Tablo] = "Kapanis"){0},
    KapanisYili = Kapanis[#"Yıl"],
    KapanisAyi = Kapanis[#"Sayı"],
    Ciro = Table.SelectRows(Kaynak, each [Tablo] = "Ciro"),
    Satirlar = List.Combine(List.Transform(Table.ToRecords(Ciro), (r) => List.Transform({1 .. 12}, (m) =>
        let kapandi = r[#"Yıl"] < KapanisYili or (r[#"Yıl"] = KapanisYili and m <= KapanisAyi) in
        [AyNo = r[#"Yıl"] * 12 + m - 1,
         Ciro = if kapandi then Record.Field(r, "G" & Text.From(m)) else null,
         #"Bütçe Ciro" = Record.Field(r, "B" & Text.From(m))]))),
    Tablo = Table.FromRecords(Satirlar, type table [AyNo = Int64.Type, Ciro = nullable number, #"Bütçe Ciro" = nullable number]),
    Sonuc = Table.SelectRows(Tablo, each [Ciro] <> null or [#"Bütçe Ciro"] <> null)
in
    Sonuc
