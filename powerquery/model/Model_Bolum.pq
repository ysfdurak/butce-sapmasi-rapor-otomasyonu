// Model_Bolum — bölüm boyutu: Direktörlük › Müdürlük › Bölüm hiyerarşisi ve lokasyon.
// "Kaynak Var" = 0 ise bölümün kapanış dosyası yoktur; ölçüler o kapsamda toplamı boş bırakır (Python/makro kuralı).
let
    Kaynak = Butce_Veri,
    Mudurluk = Table.SelectRows(Kaynak, each [Tablo] = "Mudurluk"),
    MudurlukSira = Record.FromList(List.Transform(Table.ToRecords(Mudurluk), each [#"Sayı"]),
        List.Transform(Table.ToRecords(Mudurluk), each [#"Müdürlük"])),
    Bolum = Table.SelectRows(Kaynak, each [Tablo] = "Bolum"),
    Sonuc = Table.FromRecords(Table.TransformRows(Bolum, (r) =>
        [#"Bölüm" = r[#"Bölüm"],
         #"Müdürlük" = r[#"Müdürlük"],
         #"Direktörlük" = r[#"Direktörlük"],
         Lokasyon = r[Metin],
         #"Bölüm Sırası" = r[#"Sayı"],
         #"Müdürlük Sırası" = if r[#"Müdürlük"] = null then 999 else Record.FieldOrDefault(MudurlukSira, r[#"Müdürlük"], 999),
         #"Kaynak Var" = if r[Kaynak] = null or Text.Trim(r[Kaynak]) = "" then 0 else 1]),
        type table [#"Bölüm" = text, #"Müdürlük" = text, #"Direktörlük" = text, Lokasyon = nullable text,
            #"Bölüm Sırası" = Int64.Type, #"Müdürlük Sırası" = Int64.Type, #"Kaynak Var" = Int64.Type])
in
    Sonuc
