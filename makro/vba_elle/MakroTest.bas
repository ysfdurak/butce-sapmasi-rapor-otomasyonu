Attribute VB_Name = "MakroTest"
Option Explicit

Private passed As Long
Private failures As String

Private Sub Expect(ByVal label As String, ByVal actual As Variant, ByVal expected As Variant, Optional ByVal tolerance As Double = 0.005)
    Dim ok As Boolean
    If IsNull(expected) Then
        ok = IsNull(actual)
    ElseIf IsNumeric(expected) And Not IsNull(actual) Then
        ok = Abs(CDbl(actual) - CDbl(expected)) <= tolerance
    ElseIf Not IsNull(actual) Then
        ok = (CStr(actual) = CStr(expected))
    End If
    If ok Then
        passed = passed + 1
    Else
        failures = failures & vbCrLf & label & " beklenen=" & ShowValue(expected) & " bulunan=" & ShowValue(actual)
    End If
End Sub

Private Function ShowValue(ByVal value As Variant) As String
    If IsNull(value) Then ShowValue = "BOÞ" Else ShowValue = CStr(value)
End Function

Private Sub KonumTest()
    ' Konum satýrlarý silinince dosyadan bulunan deðerler Ayarlar'dakilerle ayný olmalý (V5.5).
    Dim codes As Variant, code As Variant, saved As Object, id As String
    codes = Array("Maliyet|tarih_baslangici", "Maliyet|butce_etiketi", "Maliyet|gider_sutunu", "Maliyet|islem_adedi_satiri", _
        "Maliyet|ilk_gider_satiri", "Maliyet|gider_kalem_sayisi", "Kontrol|ciro_baslangici", "Kontrol|butce_ciro_baslangici", _
        "Kontrol|etiket_sutunu", "Endeks|endeks_araligi")
    Set saved = Dict()
    For Each code In codes
        saved(code) = Cfg(code)
    Next code
    For Each code In Array("Maliyet|tarih_baslangici", "Maliyet|butce_etiketi", "Maliyet|gider_sutunu", "Maliyet|islem_adedi_satiri", _
        "Maliyet|ilk_gider_satiri", "Maliyet|gider_kalem_sayisi", "Maliyet|yil_satiri", "Maliyet|ay_satiri", "Maliyet|dip_toplam_satiri", _
        "Maliyet|indeks_sutunu", "Maliyet|ilk_donem_sutunu", "Maliyet|gerceklesen_araligi", "Maliyet|butce_araligi", _
        "Kontrol|ciro_baslangici", "Kontrol|butce_ciro_baslangici", "Kontrol|etiket_sutunu", "Kontrol|ciro_satiri", _
        "Kontrol|ilk_blok_satiri", "Kontrol|ilk_ay_sutunu", "Kontrol|ciro_araligi", "Endeks|endeks_araligi", "Endeks|baslik_satiri", "Endeks|ilk_veri_satiri")
        If Cfg.Exists(code) Then saved("x" & code) = Cfg(code): Cfg.Remove code
    Next code
    On Error GoTo Hata
    KonumTamamla
    For Each code In codes
        Expect "Otomatik konum " & code, Opt(Split(code, Sep)(0), Split(code, Sep)(1), Null), saved(code)
    Next code
    Expect "Otomatik konum notu", AutoLayout.Count, 3
Geri:
    On Error GoTo 0
    For Each code In saved.Keys
        id = CStr(code)
        If Left$(id, 1) = "x" Then Cfg(Mid$(id, 2)) = saved(code)
    Next code
    Set AutoLayout = New Collection
    Exit Sub
Hata:
    ' Konum testi düþerse ayarlar geri yüklenir ve diðer testler sürer.
    failures = failures & vbCrLf & "Otomatik konum: " & Err.Description
    Resume Geri
End Sub

Public Sub SentetikTest()
    Dim security As Long, events As Boolean, scope As Object, n As Variant, row As Variant, a As Variant, totalRate As Variant
    Dim totalCost As Variant, i As Long, text As String, ws As Worksheet, source As Object, codes As Object
    Dim oldCount As Variant, oldCost As Variant, other As Object, testBook As Workbook, labels As Variant
    Dim material As Collection, adverseCount As Long, forecast As Variant, volume As Variant, layoutRows As Collection
    On Error GoTo Bad
    security = Application.AutomationSecurity: events = Application.EnableEvents
    Application.AutomationSecurity = 3: Application.EnableEvents = False
    passed = 0: failures = ""
    SettingsPath = ThisWorkbook.Path & "\ornek\Ayarlar.xlsx"
    CloseYear = 2026: CloseMonth = 10: ReportYear = 2026
    Set Picked = Dict(): Set Warnings = New Collection
    For i = 1 To 10
        Picked(CStr(i)) = True
    Next i
    Call LoadSettings: LoadSnapshots: LoadControl: LoadIndices
    Set scope = DeptScope(): CalculateChecks: HazirlaSurumler: CalculateUnits
    KonumTest
    Expect "Bölüm sayýsý", Depts.Count, 12
    Expect "Müdürlük sayýsý", Managers(scope).Count, 4
    Expect "Gerçekleþen gider TL", ExpenseTotal(scope, "A", 2026), CDec(3449383390.31)
    Expect "Önceki yýl ayný aylar TL", ExpenseTotal(scope, "A", 2025), CDec(2505942552.86)
    Expect "Bütçe gider TL", ExpenseTotal(scope, "B", 2026), CDec(3440938980.13)
    Expect "Bütçe - gerçekleþen TL", Minus(ExpenseTotal(scope, "B", 2026), ExpenseTotal(scope, "A", 2026)), CDec(-8444410.18)
    Expect "Birim maliyete uygun bölüm", Units.Count, 12
    totalCost = CDec(0): totalRate = CDec(0)
    For Each n In Units.Keys
        row = Units(n): totalCost = Plus(totalCost, row(0))
    Next n
    For Each n In Units.Keys
        row = Units(n): totalRate = Plus(totalRate, Times(Divide(row(0), totalCost), row(9)))
    Next n
    Expect "Aðýrlýklý reel iyileþme", totalRate, -0.0150363879349369, 0.0000001
    Expect "Ocak ciro TL", ValAt(Revenue, "2026-01"), CDec(1768000000)
    Expect "Ocak bütçe ciro TL", ValAt(RevenueBudget, "2026-01"), CDec(1872000000)
    Set codes = ItemNames(): Expect "Birleþmiþ gider kalemleri", codes.Count, 26
    Expect "Revizyon kayýtlarý", Revisions.Count, 26
    For Each row In Checks
        Expect "Dip toplam kontrolü " & row(0) & " / " & row(3), row(7), "Doðrulandý"
    Next row
    Set Picked = Dict(): Picked("1") = True: Picked("3") = True: Picked("5") = True
    Expect "Ocak Mart Mayýs gerçekleþen TL", ExpenseTotal(scope, "A", 2026), CDec(913186126.67)
    Expect "Ocak Mart Mayýs bütçe TL", ExpenseTotal(scope, "B", 2026), CDec(1094635989.61)
    Set source = CurrentSnap("Tartým"): oldCount = ValAt(source, "AC|2025-01")
    Set other = CurrentSnap("Ýade Kabul"): oldCost = ValAt(other, "AT|2025-01")
    source("AC|2025-01") = Null: other("AT|2025-01") = Null
    CalculateUnits
    Expect "Eksik geçmiþ veride bölüm dýþlama", Units.Count, 10
    row = Units(K("Giriþ"))
    Expect "Müdürlükte kalan tek bölümün aðýrlýðý", row(10), 1, 0.0000001
    source("AC|2025-01") = oldCount: other("AT|2025-01") = oldCost
    CalculateUnits
    Expect "Eksik + deðer", Plus(Null, 10), Null
    Expect "Sýfýra bölme", Divide(10, 0), Null
    Expect "Ýngilizce ay adý", FilenamePeriod("Costs 2026 February.xlsx"), "2026-02"
    Expect "Ýngilizce kaynak baþlýðý", Etiket("Opex Total"), "opex toplami"
    Expect "Ýngilizce ayar kodu", AyarTr("kod", "cost_folder"), "maliyet_klasoru"
    AyarIngilizce = True
    Expect "Ýngilizce yazýlmýþ tutar", TextNumber("(1,234.56)"), CDec(-1234.56)
    Expect "Ýngilizce sonda eksi", TextNumber("1,234.56-"), CDec(-1234.56)
    AyarIngilizce = False
    Expect "Parantezli eksi", TextNumber("(-1.234,56)"), CDec(-1234.56)
    Expect "Sonda eksi", TextNumber("1.234,56-"), CDec(-1234.56)
    Expect "Tipografik eksi", TextNumber(ChrW(8722) & "1.234,56 TL"), CDec(-1234.56)
    Expect "Tek tire boþtur", LoneDash(" - TL"), True
    Expect "Aralýk tutar deðil", TextNumber("10-20"), Null
    Expect "Dosya adý Þubat", FilenamePeriod("2026 Þubat - bölüm x.xlsx"), "2026-02"
    Expect "Dosya adý ters", FilenamePeriod("Ekim 2026 - Dosya 1.xlsx"), "2026-10"
    Expect "Tekrarlý dosya dönemi", FilenamePeriod("2026 Þubat 2025 Mart.xlsx"), ""
    Set testBook = Application.Workbooks.Add(xlWBATWorksheet)
    labels = Array("Kadrolu çalýþan", "Taþeron çalýþan", "Fiili çalýþan", "Planlý çalýþan", "Ýþlenen koli adedi")
    For i = 0 To 4
        testBook.Worksheets(1).Cells(60 + i, 57).Value2 = labels(i)
        Expect "Kaynak baþlýðý " & i + 1, SourceIndicatorTitle(testBook.Worksheets(1), i + 1), labels(i)
    Next i
    testBook.Worksheets(1).Cells(60, 57).ClearContents
    Expect "Eksik baþlýk açýk uyarý", SourceIndicatorTitle(testBook.Worksheets(1), 1), "Baþlýðý eksik gösterge (BE60)"
    ' V5: kaynak düzeni kayma önerisi (ayar: tarih_baslangici BF59, butce_etiketi EZ58; iki satýr aþaðý kaymýþ).
    testBook.Worksheets(1).Range("BF61").Value2 = CDbl(DateSerial(2026, 1, 1))
    testBook.Worksheets(1).Range("EZ60").Value2 = "Bütçe"
    text = LayoutHint(testBook.Worksheets(1))
    Expect "Düzen kaymasý önerisi", (InStr(text, "BF61") > 0 And InStr(text, "EZ60") > 0 And InStr(text, "+2") > 0), True
    testBook.Close False: Set testBook = Nothing
    ' V5: Python tests/test_analiz.py ile ayný beklenen deðerler (Ekim 2026 kapanýþý, Ocak-Ekim).
    Set Picked = Dict()
    For i = 1 To 10
        Picked(CStr(i)) = True
    Next i
    Expect "Metin tutar 1.234,56", TextNumber("1.234,56"), CDec(1234.56)
    Expect "Metin tutar 1.234", TextNumber("1.234"), CDec(1234)
    Expect "Metin tutar 0.500", TextNumber("0.500"), CDec(0.5)
    Expect "Metin tutar 12.5", TextNumber("12.5"), CDec(12.5)
    Expect "Metin tutar (1.500,25)", TextNumber("(1.500,25)"), CDec(-1500.25)
    Expect "Metin tutar -2.000.000", TextNumber("-2.000.000"), CDec(-2000000)
    Expect "Metin tutar 7 500 TL", TextNumber(" 7 500 TL "), CDec(7500)
    Expect "Metin olmayan tutar", TextNumber("1,2,3"), Null
    Expect "Yön aleyhte", Direction(CDec(1)), "Aleyhte"
    Expect "Yön lehte", Direction(CDec(-1)), "Lehte"
    Expect "Önemlilik eþiði metni", ThresholdText(), ChrW(8805) & " 1.000.000 TL ve " & ChrW(8805) & " %10"
    Expect "Önemli: tutar ve oran", IsMaterial(CDec(1000000), CDec(1000000)), True
    Expect "Önemsiz: oran altýnda", IsMaterial(CDec(1000000), CDec(50000000)), False
    Expect "Önemli: bütçe sýfýr", IsMaterial(CDec(1500000), CDec(0)), True
    Set material = MaterialRows(scope)
    For Each row In material
        If row(9) = "Aleyhte" Then adverseCount = adverseCount + 1
    Next row
    Expect "Önemli sapma sayýsý", material.Count, 150
    Expect "Aleyhte önemli sapma", adverseCount, 75
    row = material.Item(1)
    Expect "En büyük önemli sapma bölümü", row(1), "Toplama"
    Expect "En büyük önemli sapma TL", row(7), CDec(-20764946.98)
    Set layoutRows = ReportLayout(scope, True)
    Expect "Rapor düzeni satýrý", layoutRows.Count, 17
    forecast = ForecastRow("Toplam", "Direktörlük toplamý", scope)
    Expect "Yýl sonu: Ocak-Ekim gerçekleþen", forecast(2), CDec(3449383390.31)
    Expect "Yýl sonu: yýllýk bütçe", forecast(5), CDec(4108586425.59)
    Expect "Yýl sonu: tahmin", forecast(6), CDec(4117030835.77)
    Expect "Yýl sonu: aylýk ortalama gidiþ", forecast(9), CDec(4139260068.372)
    volume = VolumeRow("Toplam", "Direktörlük toplamý", scope)
    Expect "Hacim etkisi toplam", volume(9), CDec(55686819.3096), 0.01
    Expect "Birim maliyet etkisi toplam", volume(10), CDec(-47242409.1296), 0.01
    Expect "Etkiler farký verir", Plus(volume(9), volume(10)), CDec(8444410.18)
    volume = VolumeRow("Giriþ", "Bölüm", SingleScope(K("Giriþ")))
    Expect "Giriþ gerçekleþen adet", volume(5), CDec(5070772)
    Expect "Giriþ bütçe adet", volume(6), CDec(5660000)
    ' Kalem ayrýntýsý (Python kalem.detail ile ayný beklenen deðerler)
    a = CDec(0): forecast = CDec(0): totalCost = CDec(0)
    For Each n In scope.Keys
        row = LineVolumeRow(CStr(n), 1)
        a = Plus(a, row(8)): forecast = Plus(forecast, row(9)): totalCost = Plus(totalCost, row(4))
    Next n
    Expect "Kalem 1 hacim etkisi", a, CDec(13648730.2206), 0.01
    Expect "Kalem 1 birim maliyet etkisi", forecast, CDec(-11579021.8306), 0.01
    Expect "Kalem 1 etkiler sapmayý verir", Plus(a, forecast), totalCost, 0.01
    row = LineVolumeRow(K("Giriþ"), 3)
    Expect "Giriþ kalem 3 gerçekleþen", row(2), CDec(17033694.15)
    Expect "Giriþ kalem 3 bütçe", row(3), CDec(16915214.06)
    Expect "Giriþ kalem 3 hacim etkisi", row(8), CDec(-1760939.5318), 0.01
    Expect "Giriþ kalem 3 birim maliyet etkisi", row(9), CDec(1879419.6218), 0.01
    Set layoutRows = PanoRows(scope)
    Expect "Pano veri satýrý", layoutRows.Count, 3120
    forecast = CDec(0)
    For Each row In layoutRows
        forecast = Plus(forecast, row(7))
    Next row
    Expect "Pano gerçekleþen toplamý", forecast, CDec(3449383390.31)
    CloseYear = 2027: CloseMonth = 1
    Expect "Ocak kapanýþýnda önceki Aralýk kapsamda", InClosingScope("2026-12"), True
    Expect "Ocak kapanýþýnda önceki Kasým kapsam dýþý", InClosingScope("2026-11"), False
    CloseYear = 2026: CloseMonth = 10
    Expect "Ekim kapanýþýnda önceki yýlýn Aralýk dosyasý kapsam dýþý", InClosingScope("2025-12"), False
    If failures = "" Then
        text = T(CStr(passed) & " kontrol geçti. Rapor oluþtur ile dosya üretimini ve Excel görünümünü ayrýca kontrol edin.")
    Else
        text = T(CStr(passed) & " kontrol geçti; baþarýsýz kontroller:") & T(failures)
    End If
    Set ws = WorkspaceSheet("Test Sonuçlarý")
    ws.Range("A1").Value2 = T("Windows Excel sentetik hesap testi")
    ws.Range("A2").Value = Now: ws.Range("A2").NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Range("A4").Value2 = text: ws.Range("A4").WrapText = True
    ws.Columns("A").ColumnWidth = 115: ws.Rows(4).AutoFit: ws.Activate
    MsgBox text, vbInformation  ' metin yukarýda T() ile çevrildi
Done:
    Application.AutomationSecurity = security: Application.EnableEvents = events: Application.StatusBar = False
    Exit Sub
Bad:
    text = Err.Description
    On Error Resume Next
    If Not testBook Is Nothing Then testBook.Close False
    On Error GoTo 0
    MsgBox T("Sentetik test çalýþtýrýlamadý:") & " " & text, vbExclamation
    GoTo Done
End Sub
