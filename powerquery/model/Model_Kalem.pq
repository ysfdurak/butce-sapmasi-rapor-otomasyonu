// Model_Kalem — gider kalemi boyutu: kod, kalem adı ve gider grubu (Ayarlar › Gider Eşleştirme / Gider Grupları).
let
    Kaynak = Butce_Veri,
    GrupAd = Table.SelectRows(Kaynak, each [Tablo] = "GrupAd"),
    GrupSira = Record.FromList(List.Transform(Table.ToRecords(GrupAd), each [#"Sayı"]),
        List.Transform(Table.ToRecords(GrupAd), each [Ad])),
    Kalem = Table.Sort(Table.SelectRows(Kaynak, each [Tablo] = "Kalem"), {{"Sayı", Order.Ascending}}),
    // Aynı kod her bölümde aynı kalemdir; ilk görünüş sırası korunur.
    Tekil = Table.Distinct(Table.SelectColumns(Kalem, {"Kod", "Ad", "Grup"}), {"Kod"}),
    Sonuc = Table.FromRecords(List.Transform(List.Positions(Table.ToRecords(Tekil)), (i) =>
        let r = Table.ToRecords(Tekil){i} in
        [Kod = r[Kod],
         #"Gider Kalemi" = r[Ad],
         #"Gider Grubu" = r[Grup],
         #"Kalem Sırası" = i + 1,
         #"Grup Sırası" = if r[Grup] = null then 999 else Record.FieldOrDefault(GrupSira, r[Grup], 999)]),
        type table [Kod = Int64.Type, #"Gider Kalemi" = text, #"Gider Grubu" = nullable text,
            #"Kalem Sırası" = Int64.Type, #"Grup Sırası" = Int64.Type])
in
    Sonuc
