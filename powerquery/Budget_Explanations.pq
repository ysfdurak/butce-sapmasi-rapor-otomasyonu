// Budget_Explanations: collects the explanations returned by the divisions; keeps the approval status and action history.
// Loaded as a table into cell A1 of the Explanation Approval sheet of the main report.
//
// Flow: division file (report prepared with DivisionFile) › the division writes on the Explanations sheet › sends the file back ›
// the file goes into ExplanationFolder › Data › Refresh All.
// Approval: fill in Status (Waiting / Approved / Rejected / Carry to this period) and Approval note by hand on the Explanation
// Approval sheet. The query reads its own previous table on refresh, so they are kept, and every change is added to the action
// history as time · person · action (Control Panel › Approver). If the text changes in the file the status returns to Waiting.
// Generated from Butce_Aciklama.pq by tools/pq_sozluk.py; do not edit by hand. Step names in the code stay in Turkish.
let
    // ===================== EDIT ONLY THESE TWO LINES ===========================
    SettingsFile = "C:\Budget\ornek_en\Settings.xlsx", // same path as in the Budget_Data query
    ExplanationFolder = "pq_aciklama",                // returned files: subfolder next to the settings file, or a full path
    // ============================================================================

    Kucuk = (v) => if v = null then "" else Text.Lower(Text.Trim(Text.From(v)), "tr-TR"),
    SayfaIng = {{"Department Mapping", "Bölüm Eşleştirme"}},
    BaslikIng = {{"Cost sheet / department", "Maliyet sayfası / bölüm"}, {"Division", "Müdürlük"}},
    DosyaIng = {{"Bölüm", "Department"}, {"Gider kodu", "Cost code"}, {"Gider kalemi", "Cost line"}, {"Açıklama", "Explanation"}, {"Yazan", "Written by"}, {"Tarih", "Date"}, {"Durum", "Status"}, {"Aylar", "Months"}, {"Kapanış", "Close"}, {"Gerçekleşen (seçili aylar)", "Actual (selected months)"}, {"Bütçe (seçili aylar)", "Budget (selected months)"}, {"Dosya müdürlüğü", "File division"}, {"Açıklamalar", "Explanations"}, {"Bu bölümde bu kod yok", "This code is not in this department"}},
    Sade = (v) => Text.Replace(Kucuk(v), "ı", "i"),
    Turkce = (liste as list, v) => let i = List.PositionOf(List.Transform(liste, each Sade(_{0})), Sade(v)) in if i < 0 then v else liste{i}{1},
    Bos = (v) => v = null or (Value.Is(v, type text) and Text.Trim(v) = ""),
    Metin = (v) => if Bos(v) then null else Text.Trim(Text.From(v)),
    Sayi = (v) => if v <> null and Value.Is(v, type number) then v else null,
    TarihMetni = (v) =>
        if v = null then null
        else if Value.Is(v, type datetime) or Value.Is(v, type date) then Date.ToText(Date.From(v), "yyyy-MM-dd")
        else if Value.Is(v, type number) then (try Date.ToText(Date.From(v), "yyyy-MM-dd") otherwise Text.From(v))
        else Metin(v),
    Durumlar = {"Waiting", "Approved", "Rejected", "Carry to this period"},
    Sutunlar = {"Key", "Division", "Department", "Cost code", "Cost line", "Explanation", "Written by", "Written on",
        "Close", "Months", "Actual (in the file)", "Budget (in the file)", "Source file", "File date", "Read note",
        "In source", "Status", "Approval note", "Last action", "Action by", "Action time", "Action history", "Saved status"},
    Simdi = DateTime.ToText(DateTime.LocalNow(), "yyyy-MM-dd HH:mm"),

    CalismaKitabi = Excel.CurrentWorkbook(),
    AdDegeri = (ad as text) =>
        let t = Table.SelectRows(CalismaKitabi, each [Name] = ad)
        in if Table.IsEmpty(t) then null else (try Record.FieldValues(Table.First(t{0}[Content])){0} otherwise null),
    Kullanici = let k = AdDegeri("Kullanici") in if Bos(k) then "(no name on the Control Panel)" else Text.Trim(Text.From(k)),
    RaporDonemi = Metin(AdDegeri("Rapor_Donemi")),
    RaporAylari = Metin(AdDegeri("Rapor_Aylari")),
    OncekiAday = Table.SelectRows(CalismaKitabi, each
        (try List.ContainsAll(Table.ColumnNames([Content]), {"Key", "Saved status", "Action history"}) otherwise false)),
    OncekiTablo = if Table.IsEmpty(OncekiAday) then #table({"Key"}, {}) else OncekiAday{0}[Content],
    Onceki = List.Buffer(List.Select(Table.ToRecords(Table.Distinct(OncekiTablo, {"Key"})),
        each not Bos([Key]) and not Text.StartsWith(Text.From([Key]), "File|"))),
    OncekiAnahtar = List.Buffer(List.Transform(Onceki, each Text.From([Key]))),
    OncekiKayit = (k) => let i = List.PositionOf(OncekiAnahtar, k) in if i < 0 then null else Onceki{i},
    Alan = (r, ad) => if r = null then null else Record.FieldOrDefault(r, ad, null),

    AyarKlasoru = Text.BeforeDelimiter(SettingsFile, "\", {0, RelativePosition.FromEnd}),
    Ayarlar = Excel.Workbook(File.Contents(SettingsFile), null, true),
    BolumSayfasi = Table.SelectRows(Ayarlar, each [Kind] = "Sheet" and Turkce(SayfaIng, [Item]) = "Bölüm Eşleştirme"){0}[Data],
    BolumTablosu = Table.TransformColumnNames(Table.PromoteHeaders(
        Table.Skip(BolumSayfasi, each Kucuk(Turkce(BaslikIng, [Column1])) <> "maliyet sayfası / bölüm"), [PromoteAllScalars = true]),
        each Text.From(Turkce(BaslikIng, _))),
    Bolumler = List.Buffer(List.Select(Table.ToRecords(BolumTablosu), each not Bos(Record.Field(_, "Maliyet sayfası / bölüm")))),
    BolumAnahtarlari = List.Buffer(List.Transform(Bolumler, each Kucuk(Record.Field(_, "Maliyet sayfası / bölüm")))),
    BolumMudurlugu = (b) => Metin(Record.FieldOrDefault(b, "Müdürlük", null)),
    BolumBul = (ad) => let i = List.PositionOf(BolumAnahtarlari, Kucuk(ad)) in if i < 0 then null else Bolumler{i},

    Klasor = if Text.Contains(ExplanationFolder, ":") or Text.StartsWith(ExplanationFolder, "\\") then ExplanationFolder
        else AyarKlasoru & "\" & ExplanationFolder,
    KlasorSonu = Kucuk(if Text.EndsWith(Klasor, "\") then Klasor else Klasor & "\"),
    Dosyalar = Table.Buffer(Table.Sort(Table.SelectRows(Folder.Files(Klasor), each Text.Lower([Extension]) = ".xlsx"
        and not Text.StartsWith([Name], "~$") and Kucuk([Folder Path]) = KlasorSonu), {"Name"})),
    OkuDosya = (f as record) as list =>
        let
            kitap = Excel.Workbook(f[Content], null, true),
            sayfa = Table.SelectRows(kitap, each [Kind] = "Sheet" and Turkce(DosyaIng, [Item]) = "Explanations"),
            tablo = if Table.IsEmpty(sayfa)
                then error Error.Record("Explanation", "No Explanations sheet; the file was not prepared from the report template")
                else Table.TransformColumnNames(Table.PromoteHeaders(sayfa{0}[Data], [PromoteAllScalars = true]), each Text.From(Turkce(DosyaIng, _))),
            eksik = List.Difference({"Department", "Cost code", "Explanation", "Months", "Close"}, Table.ColumnNames(tablo)),
            dogru = if List.IsEmpty(eksik) then tablo
                else error Error.Record("Explanation", "Columns missing on the Explanations sheet: " & Text.Combine(eksik, ", ")),
            satirlar = List.Select(Table.ToRecords(dogru), each not Bos([Department]) and not Bos([Explanation])),
            dosyaTarihi = DateTime.ToText(f[Date modified], "yyyy-MM-dd HH:mm"),
            kayitlar = List.Transform(satirlar, (r) =>
                let
                    kod = try Number.From(Alan(r, "Cost code")) otherwise null,
                    bolum = BolumBul(r[Department]),
                    bolumAdi = if bolum = null then Metin(r[Department]) else Metin(Record.Field(bolum, "Maliyet sayfası / bölüm")),
                    mudurluk = if bolum = null then null else BolumMudurlugu(bolum),
                    dosyaMud = Metin(Alan(r, "File division")),
                    kalem = Metin(Turkce(DosyaIng, Alan(r, "Cost line"))),
                    kapanis = Metin(Alan(r, "Close")),
                    aylar = Metin(Alan(r, "Months")),
                    notu =
                        if bolum = null then "The department is not in the settings"
                        else if kod = null then "The cost code is not a number"
                        else if kalem = "This code is not in this department" then "This code is not in this department"
                        else if dosyaMud <> null and Kucuk(dosyaMud) <> Kucuk(mudurluk) then "The department is not in the file's division (" & dosyaMud & ")"
                        else if kapanis = null or aylar = null then "No close/month information: the file was saved before calculating"
                        else null
                in
                    [Key = bolumAdi & "|" & (if kod = null then Text.From(Alan(r, "Cost code")) else Text.From(kod)) & "|"
                        & (if kapanis = null then "?" else kapanis) & "|" & (if aylar = null then "?" else aylar),
                     #"Division" = mudurluk, #"Department" = bolumAdi, #"Cost code" = kod,
                     #"Cost line" = if kalem = "This code is not in this department" then null else kalem,
                     #"Explanation" = Metin(r[Explanation]), #"Written by" = Metin(Alan(r, "Written by")), #"Written on" = TarihMetni(Alan(r, "Date")),
                     #"Close" = kapanis, Months = aylar,
                     #"Actual (in the file)" = Sayi(Alan(r, "Actual (selected months)")),
                     #"Budget (in the file)" = Sayi(Alan(r, "Budget (selected months)")),
                     #"Source file" = f[Name], #"File date" = dosyaTarihi, #"Read note" = notu,
                     _Zaman = f[Date modified]])
        in
            List.Buffer(kayitlar),
    DosyaSonuclari = List.Transform(Table.ToRecords(Dosyalar), (f) =>
        let r = try OkuDosya(f)
        in if r[HasError] then {[Key = "File|" & f[Name], #"Source file" = f[Name],
                #"File date" = DateTime.ToText(f[Date modified], "yyyy-MM-dd HH:mm"),
                #"Read note" = "The file could not be read: " & Text.From(r[Error][Message]), #"In source" = "Yes",
                _Zaman = f[Date modified]]}
           else r[Value]),
    Toplanan0 = List.Combine(DosyaSonuclari),
    YeniSirasi = (a, b) => let c = Value.Compare(a[_Zaman], b[_Zaman]) in if c <> 0 then c else Value.Compare(a[#"Source file"], b[#"Source file"]),
    YeniAnahtarlar = List.Distinct(List.Transform(Toplanan0, each [Key])),
    Toplanan = List.Buffer(List.Transform(YeniAnahtarlar, (k) =>
        let
            grup = List.Select(Toplanan0, each [Key] = k),
            secilen = Record.RemoveFields(List.Last(List.Sort(grup, YeniSirasi)), "_Zaman"),
            metinler = List.Distinct(List.Transform(grup, each Record.FieldOrDefault(_, "Explanation", null))),
            dosyalar = Text.Combine(List.Transform(grup, each [#"Source file"]), ", ")
        in
            if List.Count(metinler) > 1 and Bos(Record.FieldOrDefault(secilen, "Read note", null))
            then secilen & [#"Read note" = "Conflict: different explanations (" & dosyalar & "); the newest file was used, please correct"]
            else secilen)),

    Satir = (zaman, kisi, islem, notu) => zaman & " · " & kisi & " · " & islem & (if Bos(notu) then "" else " · " & Text.From(notu)),
    Ekle = (gecmis, satir) => if Bos(gecmis) then satir else Text.From(gecmis) & "#(lf)" & satir,
    Birlestir = (y, e) =>
        let
            dosyaHatasi = y <> null and Text.StartsWith(y[Key], "File|"),
            temel = if y <> null then y else e,
            kaynakta = if y <> null then "Yes" else if Alan(e, "In source") = "Carried over" then "Carried over" else "No",
            eDurum = Metin(Alan(e, "Status")),
            kayitli = Metin(Alan(e, "Saved status")),
            metinDegisti = e <> null and y <> null and Metin(Alan(e, "Explanation")) <> Metin(Alan(y, "Explanation")),
            aktar = e <> null and eDurum = "Carry to this period",
            kaldirildi = e <> null and y = null and Alan(e, "In source") = "Yes",
            gecerliDurum = if eDurum <> null and List.Contains(Durumlar, eDurum) then eDurum else "Waiting",
            durum =
                if e = null or metinDegisti then "Waiting"
                else if aktar then (if kayitli = null then "Waiting" else kayitli)
                else gecerliDurum,
            islem =
                if e = null then "New explanation"
                else if metinDegisti then "Explanation changed, needs approval again"
                else if aktar then "Carried to this period (" & (if RaporDonemi = null then "?" else RaporDonemi) & ")"
                else if kaldirildi then "Removed from the source file"
                else if gecerliDurum <> (if kayitli = null then "Waiting" else kayitli) then gecerliDurum
                else null,
            yapan =
                if e = null or metinDegisti then (if Bos(Alan(y, "Written by")) then "Division" else Alan(y, "Written by"))
                else if kaldirildi then "System"
                else Kullanici,
            onayNotu = Alan(e, "Approval note"),
            satir = if islem = null then null
                else Satir(Simdi, yapan, islem, if e <> null and not metinDegisti and not kaldirildi then onayNotu else null)
        in
            if dosyaHatasi then y
            else Record.SelectFields(temel, List.Intersect({Sutunlar, Record.FieldNames(temel)}))
                & [#"In source" = kaynakta, Status = durum, #"Approval note" = onayNotu,
                   #"Last action" = if islem = null then Alan(e, "Last action") else islem,
                   #"Action by" = if islem = null then Alan(e, "Action by") else yapan,
                   #"Action time" = if islem = null then Alan(e, "Action time") else Simdi,
                   #"Action history" = if satir = null then Alan(e, "Action history") else Ekle(Alan(e, "Action history"), satir),
                   #"Saved status" = durum],
    TumAnahtarlar = YeniAnahtarlar & List.Select(OncekiAnahtar, each not List.Contains(YeniAnahtarlar, _)),
    Birlesik = List.Transform(TumAnahtarlar, (k) =>
        let i = List.PositionOf(YeniAnahtarlar, k)
        in Birlestir(if i < 0 then null else Toplanan{i}, OncekiKayit(k))),
    Aktarilan = List.RemoveNulls(List.Transform(Onceki, (e) =>
        let
            yeniAnahtar = Text.From(e[Department]) & "|" & Text.From(e[#"Cost code"]) & "|" & RaporDonemi & "|" & RaporAylari,
            satir = Satir(Simdi, Kullanici, "Carried over from the previous period and approved (" & Text.From(e[#"Close"]) & ")", null)
        in
            if Metin(Alan(e, "Status")) <> "Carry to this period" or RaporDonemi = null or RaporAylari = null
                or List.Contains(TumAnahtarlar, yeniAnahtar) then null
            else Record.SelectFields(e, {"Division", "Department", "Cost code", "Cost line", "Explanation", "Written by", "Written on"},
                    MissingField.UseNull)
                & [Key = yeniAnahtar, #"Close" = RaporDonemi, Months = RaporAylari,
                   #"Source file" = "From the previous period: " & Text.From(e[#"Close"]), #"In source" = "Carried over",
                   Status = "Approved", #"Last action" = "Carried over from the previous period and approved", #"Action by" = Kullanici,
                   #"Action time" = Simdi, #"Action history" = satir, #"Saved status" = "Approved"])),
    Tablo = Table.FromRecords(Birlesik & Aktarilan, Sutunlar, MissingField.UseNull),
    Sirali = Table.Sort(Tablo, {{"Close", Order.Descending}, {"Division", Order.Ascending}, {"Department", Order.Ascending},
        {"Cost code", Order.Ascending}, {"Key", Order.Ascending}}),
    Sonuc = Table.TransformColumnTypes(Sirali,
        List.Transform(Sutunlar, each {_, if List.Contains({"Cost code", "Actual (in the file)", "Budget (in the file)"}, _)
            then type number else type text}))
in
    Sonuc
