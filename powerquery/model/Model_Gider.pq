// Model_Gider — Power Pivot / Power BI veri modelinin olgu (fact) tablosu.
// Butce_Veri sorgusunun Gider bloğunu "uzun" biçime çevirir: bölüm × gider kodu × ay başına tek satır.
// Kurulum: docs/POWER_PIVOT.md. Bu sorgu yalnız bağlantı olarak oluşturulur ve Veri Modeline eklenir.
// Kural (Python/makro ile aynı): kapanış ayından sonraki aylar henüz gerçekleşmediği için Gerçekleşen boş bırakılır;
// bütçe 12 ay kalır. Sütun adları ölçü adlarıyla çakışmasın diye "… Tutar" ile biter (yıl sonu tahmini kalan ayların bütçesini kullanır).
let
    Kaynak = Butce_Veri,
    Kapanis = Table.SelectRows(Kaynak, each [Tablo] = "Kapanis"){0},
    KapanisYili = Kapanis[#"Yıl"],
    KapanisAyi = Kapanis[#"Sayı"],
    Gider = Table.SelectRows(Kaynak, each [Tablo] = "Gider"),
    Aylar = Table.AddColumn(Gider, "Aylar", (r) => List.Transform({1 .. 12}, (m) =>
        [Ay = m,
         G = Record.Field(r, "G" & Text.From(m)),
         B = Record.Field(r, "B" & Text.From(m)),
         R = Record.Field(r, "R" & Text.From(m))])),
    Sec = Table.SelectColumns(Aylar, {"Bölüm", "Kod", "Yıl", "Aylar"}),
    Ac = Table.ExpandRecordColumn(Table.ExpandListColumn(Sec, "Aylar"), "Aylar", {"Ay", "G", "B", "R"}),
    Kapandi = Table.AddColumn(Ac, "Kapandı", each
        if [#"Yıl"] < KapanisYili or ([#"Yıl"] = KapanisYili and [Ay] <= KapanisAyi) then 1 else 0, Int64.Type),
    Satirlar = Table.FromRecords(Table.TransformRows(Kapandi, (r) =>
        [#"Bölüm" = r[#"Bölüm"],
         Kod = r[Kod],
         AyNo = r[#"Yıl"] * 12 + r[Ay] - 1,
         #"Gerçekleşen Tutar" = if r[#"Kapandı"] = 1 then r[G] else null,
         #"Bütçe Tutar" = r[B],
         #"İlk Bütçe Tutar" = r[R],
         #"Kapandı" = r[#"Kapandı"]]),
        type table [#"Bölüm" = text, Kod = Int64.Type, AyNo = Int64.Type, #"Gerçekleşen Tutar" = nullable number,
            #"Bütçe Tutar" = nullable number, #"İlk Bütçe Tutar" = nullable number, #"Kapandı" = Int64.Type]),
    // Hiç değeri olmayan satır modele girmez (geçmiş yıllarda bütçe yok, gelecek aylarda gerçekleşen yok).
    Sonuc = Table.SelectRows(Satirlar, each [#"Gerçekleşen Tutar"] <> null or [#"Bütçe Tutar"] <> null or [#"İlk Bütçe Tutar"] <> null
        or [#"Kapandı"] = 1)
in
    Sonuc
