// Model_Ayar — rapor eşikleri (Ayarlar.xlsx): onemlilik_tutari, onemlilik_orani, tolerans, ozet_kalem_sayisi…
// Ölçüler değeri bu tablodan okur; Ayarlar değişince yenileme yeter, DAX'a dokunulmaz.
let
    Kaynak = Butce_Veri,
    Ayar = Table.SelectRows(Kaynak, each [Tablo] = "Ayar" and [#"Sayı"] <> null),
    Sonuc = Table.TransformColumnTypes(
        Table.RenameColumns(Table.SelectColumns(Ayar, {"Ad", "Sayı"}), {{"Sayı", "Değer"}}),
        {{"Ad", type text}, {"Değer", type number}})
in
    Sonuc
