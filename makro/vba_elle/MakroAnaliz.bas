Attribute VB_Name = "MakroAnaliz"
Option Explicit

Private PanoHazir As Collection  ' WriteExecutive'in okuduðu Pano satýrlarý; hemen ardýndan WritePano kullanýr

' Önemli sapmalar, yýl sonu tahmini, hacim/birim maliyet ayrýþtýrmasý ve yönetici özeti.
' Hesap kurallarý Python analiz.py ile birebir aynýdýr (docs/VERI_VE_HESAP.md):
'   Sapma = gerçekleþen - bütçe. Pozitif sapma Aleyhte (bütçe aþýmý), negatif sapma Lehte.
'   Önemli sapma: |sapma| >= önemlilik tutarý VE |sapma / bütçe| >= önemlilik oraný (bütçe 0 ise yalnýz tutar).
'   Yýl sonu tahmini: Ocak-kapanýþ gerçekleþen + kalan aylarýn bütçesi; ikinci yöntem aylýk ortalama gidiþ.
'   Hacim etkisi = (gerçekleþen adet - bütçe adet) x bütçe birim maliyeti;
'   birim maliyet etkisi = gerçekleþen gider - bütçe birim maliyeti x gerçekleþen adet.
' Not: VBA kaynak dosyalarý Windows-1254 kodlamasýyla da içe aktarýldýðýndan o kodlamada olmayan
' "büyük eþit" (U+2265) ve "eksi" (U+2212) iþaretleri ChrW ile üretilir.

Private Function GE() As String
    GE = ChrW(8805)
End Function

Private Function MinusSign() As String
    MinusSign = ChrW(8722)
End Function

Public Function VarianceTitle() As String
    VarianceTitle = "Gerçekleþen " & MinusSign() & " bütçe (TL)"
End Function

Public Function RuleAmount() As Variant
    RuleAmount = CDec(Opt("Rapor", "onemlilik_tutari", 1000000))
End Function

Public Function RuleRate() As Variant
    RuleRate = CDec(Opt("Rapor", "onemlilik_orani", 0.1))
End Function

Public Function RuleTop() As Long
    RuleTop = CLng(Opt("Rapor", "ozet_kalem_sayisi", 5))
End Function

Public Function Direction(ByVal variance As Variant) As Variant
    Direction = Null
    If IsNull(variance) Then Exit Function
    If variance > 0 Then
        Direction = "Aleyhte"
    ElseIf variance < 0 Then
        Direction = "Lehte"
    Else
        Direction = "Bütçede"
    End If
End Function

Public Function Thousands(ByVal amount As Variant) As String
    ' Yerel ayardan baðýmsýz "1.000.000" biçimi.
    Dim digits As String, result As String, i As Long, negative As Boolean
    negative = (amount < 0)
    digits = CStr(Fix(Abs(CDec(amount)) + CDec(0.5)))
    For i = Len(digits) To 1 Step -1
        result = Mid$(digits, i, 1) & result
        If (Len(digits) - i + 1) Mod 3 = 0 And i > 1 Then result = "." & result
    Next i
    If negative Then result = "-" & result
    Thousands = result
End Function

Public Function ThresholdText() As String
    ' ">= 1.000.000 TL ve >= %10" — Python: analiz.threshold_text
    Dim rate As String
    rate = Trim$(Str$(RuleRate() * 100))
    If InStr(rate, ".") > 0 Then
        Do While Right$(rate, 1) = "0"
            rate = Left$(rate, Len(rate) - 1)
        Loop
        If Right$(rate, 1) = "." Then rate = Left$(rate, Len(rate) - 1)
    End If
    ThresholdText = GE() & " " & Thousands(RuleAmount()) & " TL ve " & GE() & " %" & Replace(rate, ".", ",")
End Function

Public Function IsMaterial(ByVal variance As Variant, ByVal budget As Variant) As Boolean
    Dim rate As Variant
    If IsNull(variance) Or IsNull(budget) Then Exit Function
    If Abs(variance) < RuleAmount() Then Exit Function
    rate = Divide(variance, budget)
    If IsNull(rate) Then
        IsMaterial = True
    Else
        IsMaterial = (Abs(rate) >= RuleRate())
    End If
End Function

Public Function MonthCaption() As String
    Dim names As Variant, m As Variant, s As String
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    For Each m In Picked.Keys
        If s <> "" Then s = s & ", "
        s = s & names(CLng(m) - 1)
    Next m
    MonthCaption = s & " " & ReportYear
End Function

' Önemli sapma satýrlarý, |sapma| büyükten küçüðe. Her satýr:
' (0 müdürlük, 1 bölüm, 2 gider kodu, 3 gider kalemi, 4 gider grubu, 5 gerçekleþen, 6 bütçe, 7 sapma, 8 oran, 9 yön, 10 bölüm anahtarý)
Public Function MaterialRows(ByVal scope As Object) As Collection
    Dim result As Collection, items As Object, n As Variant, code As Variant, yerelKume As Object, meta As Variant
    Dim a As Variant, b As Variant, v As Variant, row As Variant, i As Long, placed As Boolean
    Set result = New Collection
    If ReportYear <> CloseYear Then Set MaterialRows = result: Exit Function
    Set items = ItemNames()
    For Each n In scope.Keys
        meta = Depts(n): Set yerelKume = SingleScope(CStr(n))
        For Each code In items.Keys
            a = ExpenseTotal(yerelKume, "A", ReportYear, CStr(code))
            b = ExpenseTotal(yerelKume, "B", ReportYear, CStr(code))
            v = Minus(a, b)
            If IsMaterial(v, b) Then
                row = Array(meta(1), meta(0), CLng(code), items(code), GroupOf(CLng(code)), a, b, v, Divide(v, b), Direction(v), CStr(n))
                placed = False
                For i = 1 To result.Count
                    If RankBefore(row, result(i)) Then result.Add row, Before:=i: placed = True: Exit For
                Next i
                If Not placed Then result.Add row
            End If
        Next code
    Next n
    Set MaterialRows = result
End Function

Private Function RankBefore(ByVal x As Variant, ByVal y As Variant) As Boolean
    ' Python sýralamasý: (-|sapma|, bölüm adý, gider kodu)
    If Abs(x(7)) <> Abs(y(7)) Then RankBefore = (Abs(x(7)) > Abs(y(7))): Exit Function
    If CStr(x(1)) <> CStr(y(1)) Then RankBefore = (StrComp(CStr(x(1)), CStr(y(1)), vbBinaryCompare) < 0): Exit Function
    RankBefore = (x(2) < y(2))
End Function

' Rapor düzeni: bölümler, müdürlük toplamlarý, (genel raporda) direktörlük toplamlarý ve gerekiyorsa genel toplam.
' Her eleman: Array(baþlýk, satýr türü, kapsam sözlüðü). Python: butce.hierarchy
Public Function ReportLayout(ByVal scope As Object, ByVal general As Boolean) As Collection
    Dim result As Collection, directors As Object, director As Variant, managers As Object, manager As Variant
    Dim n As Variant, meta As Variant, yerelKume As Object, directorScope As Object, names As Object
    Set result = New Collection: Set directors = Dict(): Set names = Dict()
    For Each n In scope.Keys
        meta = Depts(n)
        If Not directors.Exists(K(meta(2))) Then directors.Add K(meta(2)), Dict(): names(K(meta(2))) = meta(2)
        Set managers = directors(K(meta(2)))
        If Not managers.Exists(K(meta(1))) Then managers.Add K(meta(1)), Dict(): names(K(meta(2)) & Sep & K(meta(1))) = meta(1)
        Set yerelKume = managers(K(meta(1))): yerelKume(n) = True
    Next n
    For Each director In directors.Keys
        Set managers = directors(director): Set directorScope = Dict()
        For Each manager In managers.Keys
            Set yerelKume = managers(manager)
            For Each n In yerelKume.Keys
                result.Add Array(Depts(n)(0), "Bölüm", SingleScope(CStr(n)))
                directorScope(n) = True
            Next n
            result.Add Array(names(director & Sep & manager), "Müdürlük toplamý", yerelKume)
        Next manager
        If general Then result.Add Array(names(director), "Direktörlük toplamý", directorScope)
    Next director
    If general And directors.Count > 1 Then result.Add Array("Tüm direktörlükler", "Genel toplam", scope)
    Set ReportLayout = result
End Function

Private Function SnapSum(ByVal scope As Object, ByVal prefix As String, ByVal y As Long, ByVal fromMonth As Long, ByVal toMonth As Long) As Variant
    Dim n As Variant, d As Object, m As Long, result As Variant
    result = CDec(0)
    If scope.Count = 0 Then SnapSum = Null: Exit Function
    For Each n In scope.Keys
        Set d = CurrentSnap(CStr(n))
        If d Is Nothing Then SnapSum = Null: Exit Function
        For m = fromMonth To toMonth
            result = Plus(result, ValAt(d, prefix & P(y, m)))
        Next m
    Next n
    SnapSum = result
End Function

' Yýl sonu satýrý: (0 baþlýk, 1 tür, 2 YTD gerçekleþen, 3 YTD bütçe, 4 fark, 5 yýllýk bütçe, 6 tahmin, 7 tahmin-yýllýk, 8 yön, 9 ortalama gidiþ, 10 gidiþ-yýllýk)
Public Function ForecastRow(ByVal title As String, ByVal level As String, ByVal scope As Object) As Variant
    Dim ytd As Variant, ytdBudget As Variant, remaining As Variant, annual As Variant, plan As Variant, pace As Variant
    ytd = SnapSum(scope, "AT|", CloseYear, 1, CloseMonth)
    ytdBudget = SnapSum(scope, "BT|", CloseYear, 1, CloseMonth)
    If CloseMonth = 12 Then
        remaining = CDec(0)
    Else
        remaining = SnapSum(scope, "BT|", CloseYear, CloseMonth + 1, 12)
    End If
    annual = Plus(ytdBudget, remaining): plan = Plus(ytd, remaining)
    pace = Null
    If Not IsNull(ytd) Then pace = CDec(ytd) * 12 / CloseMonth
    ForecastRow = Array(title, level, ytd, ytdBudget, Minus(ytd, ytdBudget), annual, plan, Minus(plan, annual), Direction(Minus(plan, annual)), pace, Minus(pace, annual))
End Function

' Hacim satýrý: (0 baþlýk, 1 tür, 2 gerçekleþen, 3 bütçe, 4 fark, 5 adet, 6 bütçe adet, 7 BM, 8 bütçe BM, 9 hacim etkisi, 10 birim maliyet etkisi)
Public Function VolumeRow(ByVal title As String, ByVal level As String, ByVal scope As Object) As Variant
    Dim n As Variant, d As Object, a As Variant, b As Variant, q As Variant, qb As Variant, ucb As Variant
    Dim volume As Variant, price As Variant, sumA As Variant, sumB As Variant, sumV As Variant, sumP As Variant
    sumA = CDec(0): sumB = CDec(0): sumV = CDec(0): sumP = CDec(0)
    For Each n In scope.Keys
        Set d = CurrentSnap(CStr(n))
        If d Is Nothing Then
            sumA = Null: sumB = Null: sumV = Null: sumP = Null: a = Null: b = Null: q = Null: qb = Null: volume = Null: price = Null
        Else
            a = SumMonths(d, "AT|", ReportYear): b = SumMonths(d, "BT|", ReportYear)
            q = SumMonths(d, "AC|", ReportYear, "", True): qb = SumMonths(d, "BC|", ReportYear, "", True)
            ucb = Divide(b, qb): volume = Null: price = Null
            If Not IsNull(a) And Not IsNull(ucb) And Not IsNull(q) Then
                volume = Times(Minus(q, qb), ucb): price = Minus(a, Times(ucb, q))
            End If
            sumA = Plus(sumA, a): sumB = Plus(sumB, b): sumV = Plus(sumV, volume): sumP = Plus(sumP, price)
        End If
    Next n
    If level = "Bölüm" Then
        VolumeRow = Array(title, level, a, b, Minus(a, b), q, qb, Divide(a, q), Divide(b, qb), volume, price)
    Else
        VolumeRow = Array(title, level, sumA, sumB, Minus(sumA, sumB), Null, Null, Null, Null, sumV, sumP)
    End If
End Function

Private Function PlainSheet(ByVal wb As Workbook, ByVal name As String, ByVal headers As Variant) As Worksheet
    Dim ws As Worksheet
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = name
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    RowValues ws, 1, headers
    Header ws.Range(ws.Cells(1, 1), ws.Cells(1, UBound(headers) + 1))
    ws.Rows(1).RowHeight = 45
    Set PlainSheet = ws
End Function

Private Sub PaintDirection(ByVal cell As Range)
    If CStr(cell.Value2) = "Aleyhte" Then
        cell.Font.Color = RGB(190, 48, 58): cell.Font.Bold = True
    ElseIf CStr(cell.Value2) = "Lehte" Then
        cell.Font.Color = RGB(27, 117, 76): cell.Font.Bold = True
    End If
End Sub

Private Sub FinishPlain(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal lastCol As Long)
    ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol)).WrapText = True
    ws.Columns(1).ColumnWidth = 30
    ws.Range(ws.Cells(1, 2), ws.Cells(1, lastCol)).EntireColumn.ColumnWidth = 18
    If lastRow > 1 Then ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).AutoFilter
    ws.PageSetup.Orientation = xlLandscape
    ws.PageSetup.Zoom = False: ws.PageSetup.FitToPagesWide = 1: ws.PageSetup.FitToPagesTall = False
    ws.PageSetup.PrintTitleRows = "$1:$1"
    ws.Activate: ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ActiveWindow.SplitColumn = 0: ActiveWindow.SplitRow = 1: ActiveWindow.FreezePanes = True
End Sub

Private Sub StyleTotals(ByVal ws As Worksheet, ByVal r As Long, ByVal level As String, ByVal lastCol As Long)
    If level = "Bölüm" Then Exit Sub
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, lastCol))
        If level = "Müdürlük toplamý" Then .Interior.Color = RGB(239, 243, 245) Else .Interior.Color = RGB(216, 228, 232)
        .Font.Bold = True: .Font.Color = RGB(38, 55, 70)
    End With
End Sub

Public Sub WriteMaterial(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, rows As Collection, row As Variant, r As Long, exp As Worksheet, codeRows As Object, cols As Object, noteCols As Object
    Dim address As String
    Set ws = PlainSheet(wb, "Önemli Sapmalar", Array("Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Gider grubu", "Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma (%)", "Yön", "Açýklama durumu"))
    If ReportYear <> CloseYear Then
        ws.Range("A2").Value2 = "Seçili yýl bütçe yýlý deðil; önemlilik kontrolü uygulanmadý."
        FinishPlain ws, 2, 11: Exit Sub
    End If
    Set rows = MaterialRows(scope)
    If rows.Count = 0 Then
        ws.Range("A2").Value2 = "Önemlilik eþiðini aþan sapma yok."
        FinishPlain ws, 2, 11: Exit Sub
    End If
    If Not general Then Set exp = ExpensePositions(wb, codeRows, cols, noteCols)
    r = 2
    For Each row In rows
        RowValues ws, r, Array(row(0), row(1), row(2), row(3), row(4), row(5), row(6), row(7), row(8), row(9))
        PaintDirection ws.Cells(r, 10)
        address = ""
        If Not general Then
            If codeRows.Exists(CStr(row(2))) And noteCols.Exists(CStr(row(10))) Then
                address = exp.Cells(codeRows(CStr(row(2))), noteCols(CStr(row(10)))).Address(False, False)
            End If
        End If
        If address <> "" Then
            ws.Cells(r, 11).Formula = "=IF(LEN(TRIM(Giderler!" & address & "))>0,""Açýklandý"",""Açýklama gerekli"")"
            exp.Range(address).Interior.Color = RGB(248, 203, 173)
        Else
            ws.Cells(r, 11).Value2 = "Müdürlük dosyalarýnda açýklanýr"
        End If
        r = r + 1
    Next row
    ws.Range("F2:H" & r - 1).NumberFormat = MoneyFmt
    ws.Range("I2:I" & r - 1).NumberFormat = PctFmt
    ws.Cells(r + 1, 1).Value2 = "Önemlilik eþiði: " & ThresholdText() & " (tutar ve oran birlikte). Açýklama gerekli hücreler müdürlük dosyalarýnýn Giderler sayfasýnda turuncudur."
    ws.Cells(r + 1, 1).Font.Italic = True: ws.Cells(r + 1, 1).Font.Color = RGB(91, 107, 117)
    FinishPlain ws, r - 1, 11
    ws.Columns("D").ColumnWidth = 30: ws.Columns("K").ColumnWidth = 26
End Sub

Public Sub WriteForecast(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, item As Variant, row As Variant, r As Long, span As String, names As Variant
    If ReportYear <> CloseYear Then Exit Sub
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    span = "Ocak" & ChrW(8211) & names(CloseMonth - 1) & " " & CloseYear
    Set ws = PlainSheet(wb, "Yýl Sonu Tahmini", Array("Bölüm / müdürlük / direktörlük", "Satýr türü", "Gerçekleþen" & vbLf & span & " (TL)", "Bütçe" & vbLf & span & " (TL)", "Gerçekleþen " & MinusSign() & " bütçe" & vbLf & span & " (TL)", "Yýllýk bütçe" & vbLf & CloseYear & " (TL)", "Yýl sonu tahmini" & vbLf & "gerçekleþen + kalan bütçe (TL)", "Tahmin " & MinusSign() & " yýllýk bütçe (TL)", "Yön", "Yýl sonu tahmini" & vbLf & "aylýk ortalama gidiþ (TL)", "Ortalama gidiþ " & MinusSign() & " yýllýk bütçe (TL)"))
    r = 2
    For Each item In ReportLayout(scope, general)
        row = ForecastRow(CStr(item(0)), CStr(item(1)), item(2))
        RowValues ws, r, row
        PaintDirection ws.Cells(r, 9)
        StyleTotals ws, r, CStr(item(1)), 11
        r = r + 1
    Next item
    ws.Range("C2:H" & r - 1).NumberFormat = MoneyFmt
    ws.Range("J2:K" & r - 1).NumberFormat = MoneyFmt
    FinishPlain ws, r - 1, 11
End Sub

Public Sub WriteVolume(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, item As Variant, r As Long
    If ReportYear <> CloseYear Then Exit Sub
    Set ws = PlainSheet(wb, "Hacim ve Birim Maliyet", Array("Bölüm / müdürlük / direktörlük", "Satýr türü", "Gerçekleþen gider" & vbLf & MonthCaption() & " (TL)", "Bütçe gider" & vbLf & MonthCaption() & " (TL)", VarianceTitle(), "Gerçekleþen iþlem adedi", "Bütçe iþlem adedi", "Gerçekleþen birim maliyet (TL/iþlem)", "Bütçe birim maliyet (TL/iþlem)", "Hacim etkisi (TL)", "Birim maliyet etkisi (TL)"))
    r = 2
    For Each item In ReportLayout(scope, general)
        RowValues ws, r, VolumeRow(CStr(item(0)), CStr(item(1)), item(2))
        StyleTotals ws, r, CStr(item(1)), 11
        r = r + 1
    Next item
    ws.Range("C2:E" & r - 1).NumberFormat = MoneyFmt
    ws.Range("F2:G" & r - 1).NumberFormat = "#,##0"
    ws.Range("H2:K" & r - 1).NumberFormat = MoneyFmt
    ws.Cells(r + 1, 1).Value2 = "Hacim etkisi = (gerçekleþen adet " & MinusSign() & " bütçe adet) × bütçe birim maliyeti. Birim maliyet etkisi = gerçekleþen gider " & MinusSign() & " bütçe birim maliyeti × gerçekleþen adet. Toplamlarý gerçekleþen " & MinusSign() & " bütçe farkýný verir."
    ws.Cells(r + 1, 1).Font.Italic = True: ws.Cells(r + 1, 1).Font.Color = RGB(91, 107, 117)
    FinishPlain ws, r - 1, 11
End Sub

' Kalem satýrý (Python kalem.py ile ayný kural): (0 bölüm, 1 kod, 2 gerçekleþen, 3 bütçe, 4 fark, 5 adet, 6 bütçe adet,
' 7 kalem bütçe BM, 8 hacim etkisi, 9 birim maliyet etkisi, 10 kaynak dosya). Bütçe yýlý deðilse bütçe ve etkiler Null.
Public Function LineVolumeRow(ByVal dept As String, ByVal code As Long) As Variant
    Dim d As Object, a As Variant, b As Variant, q As Variant, qb As Variant, ucb As Variant
    Dim volume As Variant, price As Variant, file As String
    Set d = CurrentSnap(dept)
    If d Is Nothing Then LineVolumeRow = Null: Exit Function
    file = CStr(d("file"))
    a = SumMonths(d, "A" & Sep, ReportYear, Sep & code)
    b = Null: q = Null: qb = Null: ucb = Null: volume = Null: price = Null
    If ReportYear = CloseYear Then
        b = SumMonths(d, "B" & Sep, ReportYear, Sep & code)
        q = SumMonths(d, "AC|", ReportYear, "", True): qb = SumMonths(d, "BC|", ReportYear, "", True)
        ucb = Divide(b, qb)
        If Not IsNull(a) And Not IsNull(ucb) And Not IsNull(q) Then
            volume = Times(Minus(q, qb), ucb): price = Minus(a, Times(ucb, q))
        End If
    End If
    LineVolumeRow = Array(dept, code, a, b, Minus(a, b), q, qb, ucb, volume, price, file)
End Function

' Kalem Ayrýntýsý: kapsamdaki her bölüm × gider kalemi için bütçe, gerçekleþen, hacim ve birim maliyet etkisi.
' Rapor dosyasý makrosuz olduðundan seçim filtreyle yapýlýr; alttaki toplam satýrý yalnýz görünen satýrlarý toplar.
Public Sub WriteLineDetail(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, items As Object, n As Variant, code As Variant, meta As Variant, row As Variant, r As Long, c As Variant
    Set ws = PlainSheet(wb, "Kalem Ayrýntýsý", Array("Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Kaynak dosya", "Gerçekleþen" & vbLf & MonthCaption() & " (TL)", "Bütçe" & vbLf & MonthCaption() & " (TL)", VarianceTitle(), "Gerçekleþen iþlem adedi", "Bütçe iþlem adedi", "Kalem bütçe birim maliyeti (TL/iþlem)", "Hacim etkisi (TL)", "Birim maliyet etkisi (TL)"))
    Set items = ItemNames()
    r = 2
    For Each n In scope.Keys
        meta = Depts(n)
        For Each code In items.Keys
            row = LineVolumeRow(CStr(n), CLng(code))
            If Not IsNull(row) Then
                If Not (IsNull(row(2)) And IsNull(row(3))) Then
                    RowValues ws, r, Array(meta(1), meta(0), CLng(code), items(code), row(10), row(2), row(3), row(4), row(5), row(6), row(7), row(8), row(9))
                    r = r + 1
                End If
            End If
        Next code
    Next n
    If r = 2 Then
        ws.Range("A2").Value2 = "Kapsamda gider verisi yok."
        FinishPlain ws, 2, 13: Exit Sub
    End If
    ws.Range("F2:H" & r - 1).NumberFormat = MoneyFmt
    ws.Range("I2:J" & r - 1).NumberFormat = "#,##0"
    ws.Range("K2:M" & r - 1).NumberFormat = MoneyFmt
    ' Filtreyle bir kalem (ve isterseniz bir bölüm) seçilince toplam ve köprü bu satýrda okunur.
    ws.Cells(r + 1, 1).Value2 = "Görünen satýrlarýn toplamý"
    For Each c In Array(6, 7, 8, 12, 13)
        ws.Cells(r + 1, c).Formula = "=SUBTOTAL(109," & ws.Range(ws.Cells(2, c), ws.Cells(r - 1, c)).Address(False, False) & ")"
    Next c
    ws.Cells(r + 1, 14).Formula = "=ROUND(H" & r + 1 & "-L" & r + 1 & "-M" & r + 1 & ",2)"
    ws.Cells(1, 14).Value2 = "Köprü farký (TL)"
    ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 1, 14)).Font.Bold = True
    ws.Range(ws.Cells(r + 1, 6), ws.Cells(r + 1, 14)).NumberFormat = MoneyFmt
    ws.Cells(r + 3, 1).Value2 = "Bir gider kalemini Gider kodu filtresinden seçin. Hacim etkisi = (gerçekleþen adet " & MinusSign() & " bütçe adet) × kalem bütçe birim maliyeti; birim maliyet etkisi = gerçekleþen " & MinusSign() & " kalem bütçe birim maliyeti × gerçekleþen adet. Etkiler bir satýrda eksik adet varsa boþtur ve toplam satýrý o zaman eksik kalýr."
    If ReportYear <> CloseYear Then ws.Cells(r + 4, 1).Value2 = "Seçili yýl bütçe yýlý deðil: bütçe, sapma ve etkiler boþ."
    ws.Range(ws.Cells(r + 3, 1), ws.Cells(r + 4, 1)).Font.Italic = True
    ws.Range(ws.Cells(r + 3, 1), ws.Cells(r + 4, 1)).Font.Color = RGB(91, 107, 117)
    FinishPlain ws, r - 1, 14
    ws.Columns("D").ColumnWidth = 30: ws.Columns("E").ColumnWidth = 26
End Sub

' ---------------------------------------------------------------- Yönetici Özeti
' Görünüm python/ozet_gorunum.py ile ayný: kartlar, etiketli üç grafik, iki kalem tablosu, tam tutarlý göstergeler.
' Cümleler seçili dilde doðrudan yazýlýr (OzetMetin); bölüm adý geçtiði için sözlük þablonuyla çevrilemez.

Private Function OzetMetin(ByVal tr As String, ByVal en As String) As String
    If Dil() = "en" Then OzetMetin = en Else OzetMetin = tr
End Function

Private Function OzetTutar(ByVal value As Variant, Optional ByVal isaretli As Boolean = False) As String
    ' 3.449,4 mn TL ya da 812.500 TL. Farkta iþaretsiz (yönü cümle söyler); tutarýn kendisinde (isaretli) eksi yazýlýr
    If Abs(value) >= 1000000 Then
        OzetTutar = Format$(Abs(value) / 1000000, "#,##0.0") & OzetMetin(" mn TL", "m TL")
    Else
        OzetTutar = Format$(Abs(value), "#,##0") & " TL"
    End If
    If isaretli And value <= -0.5 Then OzetTutar = "-" & OzetTutar
End Function

Private Function OzetOran(ByVal value As Variant, ByVal pattern As String) As String
    If Dil() = "en" Then OzetOran = Format$(Abs(value) * 100, pattern) & "%" Else OzetOran = "%" & Format$(Abs(value) * 100, pattern)
End Function

Private Function OzetYon(ByVal value As Variant) As String
    If value > 0 Then OzetYon = OzetMetin("üstünde", "over") Else OzetYon = OzetMetin("altýnda", "under")
End Function

Private Function OzetRenk(ByVal value As Variant) As Long
    OzetRenk = RGB(102, 117, 127)
    If IsNull(value) Then Exit Function
    If value > 0 Then OzetRenk = RGB(190, 48, 58)
    If value < 0 Then OzetRenk = RGB(27, 117, 76)
End Function

Private Function OzetDonem() As String
    ' Ardýþýk aylar "Ocak–Ekim 2026", daðýnýk aylar "Ocak, Mart 2026"
    Dim names As Variant, m As Variant, firstMonth As Long, lastMonth As Long
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    For Each m In Picked.Keys
        If firstMonth = 0 Then firstMonth = CLng(m)
        lastMonth = CLng(m)
    Next m
    If Picked.Count > 2 And lastMonth - firstMonth + 1 = Picked.Count Then
        OzetDonem = T(CStr(names(firstMonth - 1))) & ChrW(8211) & T(CStr(names(lastMonth - 1))) & " " & ReportYear
    Else
        OzetDonem = MonthCaption()
    End If
End Function

Private Sub OzetKart(ByVal ws As Worksheet, ByVal index As Long, ByVal label As String, ByVal value As Variant, ByVal note As String, Optional ByVal noteColor As Long = -1)
    Dim area As Range, col As Long, i As Long
    col = 1 + index * 2
    Set area = ws.Range(ws.Cells(6, col), ws.Cells(8, col + 1))
    area.Interior.Color = RGB(244, 247, 249)
    For i = 6 To 8
        ws.Range(ws.Cells(i, col), ws.Cells(i, col + 1)).Merge
        ws.Cells(i, col).HorizontalAlignment = xlLeft: ws.Cells(i, col).VerticalAlignment = xlCenter: ws.Cells(i, col).IndentLevel = 1
    Next i
    With ws.Range(ws.Cells(6, col), ws.Cells(6, col + 1)).Borders(xlEdgeTop)
        .LineStyle = xlContinuous: .Weight = xlMedium: .Color = RGB(47, 93, 124)
    End With
    If index < 3 Then
        With area.Borders(xlEdgeRight)
            .LineStyle = xlContinuous: .Weight = xlThick: .Color = RGB(255, 255, 255)
        End With
    End If
    ws.Cells(6, col).Value2 = label: ws.Cells(6, col).Font.Size = 10: ws.Cells(6, col).Font.Color = RGB(102, 117, 127)
    ws.Cells(7, col).NumberFormat = "[>=1000000]#,##0.0,,""" & OzetMetin(" mn TL", "m TL") & """;[<=-1000000]-#,##0.0,,""" & OzetMetin(" mn TL", "m TL") & """;#,##0"" TL"""
    If Not IsNull(value) Then
        If VarType(value) = vbString Then ws.Cells(7, col).Value2 = value Else ws.Cells(7, col).Value2 = CDbl(value)
    End If
    ws.Cells(7, col).Font.Size = 20: ws.Cells(7, col).Font.Bold = True: ws.Cells(7, col).Font.Color = RGB(31, 45, 58)
    ws.Cells(8, col).Value2 = note: ws.Cells(8, col).Font.Size = 10
    If noteColor = -1 Then
        ws.Cells(8, col).Font.Color = RGB(102, 117, 127)
    Else
        ws.Cells(8, col).Font.Color = noteColor: ws.Cells(8, col).Font.Bold = (noteColor <> RGB(102, 117, 127))
    End If
End Sub

Private Sub OzetBaslik(ByVal ws As Worksheet, ByVal r As Long, ByVal title As String)
    ws.Cells(r, 1).Value2 = title: ws.Cells(r, 1).Font.Size = 12: ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Color = RGB(31, 45, 58): ws.Rows(r).RowHeight = 22
End Sub

Private Sub OzetAltCizgi(ByVal area As Range, ByVal lineColor As Long)
    With area.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = lineColor
    End With
End Sub

' Grafik etiketi biçimi yerel ayraçla yazýlýr (AxisFmt ile ayný neden). short: hücredeki tam tutar etikette milyona iner.
Public Function EtiketFmt(ByVal short As Boolean, Optional ByVal suffix As String = "") As String
    Dim th As String, de As String, body As String
    th = Application.International(xlThousandsSeparator): de = Application.International(xlDecimalSeparator)
    body = "#" & th & "##0" & de & "0"
    If short Then
        If suffix <> "" Then suffix = """" & suffix & """"
        EtiketFmt = "[>=1000000]" & body & th & th & suffix & ";[<=-1000000]-" & body & th & th & suffix & ";#" & th & "##0"
    Else
        EtiketFmt = body & ";-" & body & ";;"
    End If
End Function

' Ortak grafik görünümü: her çubukta etiket, deðer ekseni ve kýlavuz yok.
Public Sub GrafikGorunumu(ByVal cht As Object, ByVal title As String, ByVal fmt As String, ByVal colors As Variant, ByVal labelSize As Long, Optional ByVal fromZero As Boolean = False)
    Dim i As Long, s As Object
    cht.PlotVisibleOnly = False
    cht.HasTitle = True: cht.ChartTitle.Text = title
    cht.ChartTitle.Left = 4: cht.ChartTitle.Top = 2
    cht.ChartTitle.Font.Size = 12: cht.ChartTitle.Font.Bold = True: cht.ChartTitle.Font.Color = RGB(31, 45, 58)
    cht.ChartArea.Format.Line.Visible = 0
    For i = 1 To cht.SeriesCollection.Count
        Set s = cht.SeriesCollection(i)
        If s.ChartType <> xlLine Then
            s.InvertIfNegative = False
            s.Format.Fill.ForeColor.RGB = colors((i - 1) Mod (UBound(colors) + 1))
            s.HasDataLabels = True
            s.DataLabels.ShowValue = True
            s.DataLabels.NumberFormat = fmt
            s.DataLabels.Font.Size = labelSize
            s.DataLabels.Font.Color = IIf(i = 1, RGB(31, 45, 58), RGB(80, 94, 104))
        End If
    Next i
    cht.Axes(xlValue).HasMajorGridlines = False
    ' Excel yakýn deðerlerde ekseni sýfýrdan baþlatmaz; sütunun boyu tutarla orantýlý kalsýn
    If fromZero Then cht.Axes(xlValue).MinimumScale = 0
    cht.HasAxis(xlValue) = False
    With cht.Axes(xlCategory)
        .TickLabelPosition = xlLow: .MajorTickMark = xlNone
        .TickLabels.Font.Size = 9: .TickLabels.Font.Color = RGB(31, 45, 58)
        .Format.Line.ForeColor.RGB = RGB(197, 207, 214)
    End With
End Sub

Private Function OzetGrafik(ByVal ws As Worksheet, ByVal area As Range, ByVal kind As Long, ByVal nameCol As Long, ByVal count As Long, ByVal seriesCount As Long) As Object
    Dim cht As Object, s As Object, i As Long
    Set cht = ws.ChartObjects.Add(area.Left, area.Top, area.Width, area.Height).Chart
    cht.ChartType = kind
    Do While cht.SeriesCollection.Count > 0
        cht.SeriesCollection(1).Delete
    Loop
    For i = 1 To seriesCount
        Set s = cht.SeriesCollection.NewSeries
        s.Name = "='" & ws.Name & "'!" & ws.Cells(11, nameCol + i).Address
        s.Values = ws.Range(ws.Cells(12, nameCol + i), ws.Cells(11 + count, nameCol + i))
        s.XValues = ws.Range(ws.Cells(12, nameCol), ws.Cells(11 + count, nameCol))
    Next i
    cht.HasLegend = True
    Set OzetGrafik = cht
End Function

' Bütçe farký büyükten küçüðe: her eleman Array(ad, fark). Eksik tutarý olan ad çizilmez.
Private Function OzetFarklar(ByVal pano As Collection, ByVal index As Long) As Collection
    Dim totals As Object, broken As Object, row As Variant, n As Variant, result As Collection, i As Long, placed As Boolean
    Set totals = CreateObject("Scripting.Dictionary"): Set broken = CreateObject("Scripting.Dictionary"): Set result = New Collection
    For Each row In pano
        n = CStr(row(index))
        If IsNull(row(7)) Or IsNull(row(8)) Then
            broken(n) = True
        ElseIf totals.Exists(n) Then
            totals(n) = totals(n) + CDbl(row(7)) - CDbl(row(8))
        Else
            totals.Add n, CDbl(row(7)) - CDbl(row(8))
        End If
    Next row
    For Each n In totals.Keys
        If Not broken.Exists(n) Then
            placed = False
            For i = 1 To result.Count
                If Abs(totals(n)) > Abs(result(i)(1)) Then result.Add Array(n, totals(n)), Before:=i: placed = True: Exit For
            Next i
            If Not placed Then result.Add Array(n, totals(n))
        End If
    Next n
    Set OzetFarklar = result
End Function

Private Sub OzetFarkGrafigi(ByVal ws As Worksheet, ByVal area As Range, ByVal nameCol As Long, ByVal items As Collection, ByVal limit As Long, ByVal title As String)
    Dim i As Long, count As Long, scaleBy As Double, cht As Object, unitText As String
    If items.Count = 0 Then Exit Sub
    count = items.Count: If count > limit Then count = limit
    scaleBy = 1: unitText = " (TL)"
    If Abs(items(1)(1)) >= 1000000 Then scaleBy = 1000000: unitText = " (mn TL)"
    RowValues ws, 11, Array("Ad", "Bütçenin üstünde", "Bütçenin altýnda"), nameCol
    For i = 1 To count
        ws.Cells(11 + i, nameCol).Value2 = items(i)(0)
        ws.Cells(11 + i, nameCol + 1).Value2 = IIf(items(i)(1) > 0, items(i)(1) / scaleBy, 0)
        ws.Cells(11 + i, nameCol + 2).Value2 = IIf(items(i)(1) < 0, items(i)(1) / scaleBy, 0)
    Next i
    Set cht = OzetGrafik(ws, area, xlBarClustered, nameCol, count, 2)
    GrafikGorunumu cht, title & unitText, EtiketFmt(False), Array(RGB(190, 48, 58), RGB(27, 117, 76)), 9
    cht.ChartGroups(1).Overlap = 100: cht.ChartGroups(1).GapWidth = 40
    cht.Axes(xlCategory).ReversePlotOrder = True
    cht.Legend.Position = xlLegendPositionBottom
End Sub

Public Sub WriteExecutive(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, rows As Collection, row As Variant, r As Long, budgetYear As Boolean, actual As Variant, planned As Variant
    Dim layout As Collection, top As Variant, verified As Long, total As Long, check As Variant, members As Object, n As Variant, include As Boolean
    Dim warningCount As Long, w As Variant, adverse As Long, labels As Variant, values As Variant, formats As Variant, i As Long, j As Long
    Dim section As Variant, shown As Long, wanted As String, last As Variant, prior As Variant, gap As Variant, rate As Variant, growth As Variant
    Dim pano As Collection, departments As Collection, groups As Collection, sentence As String, text As String, m As Variant, names As Variant
    Dim monthly(1 To 12, 1 To 2) As Variant, scaleBy As Double, cht As Object, other As Long, note As String
    budgetYear = (ReportYear = CloseYear)
    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = "Yönetici Özeti"
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11: ws.Cells.Font.Color = RGB(31, 45, 58)
    values = Array(21, 21, 10, 32, 20, 20, 22, 14, 3)
    For i = 0 To 8
        ws.Columns(i + 1).ColumnWidth = values(i)
    Next i
    ws.Range("A1").Value2 = "Yönetici özeti"
    ws.Range("A1").Font.Size = 20: ws.Range("A1").Font.Bold = True: ws.Rows(1).RowHeight = 30
    ws.Range("A2").Value2 = OzetDonem() & " " & ChrW(183) & OzetMetin(" Kaynak kapanýþ ", " source close ") & P(CloseYear, CloseMonth)
    ws.Range("A2").Font.Color = RGB(102, 117, 127)
    actual = ExpenseTotal(scope, "A", ReportYear): planned = Null: prior = ExpenseTotal(scope, "A", ReportYear - 1)
    If budgetYear Then planned = ExpenseTotal(scope, "B", ReportYear)
    Set layout = ReportLayout(scope, general)
    top = Array(Null, Null, Null, Null, Null, Null, Null, Null, Null, Null, Null)
    If budgetYear And layout.Count > 0 Then
        last = layout.Item(layout.Count)
        top = ForecastRow(CStr(last(0)), CStr(last(1)), last(2))
    End If
    For Each check In Checks
        Set members = check(9): include = True
        For Each n In members.Keys
            If Not scope.Exists(n) Then include = False
        Next n
        If include Then
            total = total + 1
            If check(7) = "Doðrulandý" Then verified = verified + 1
        Else
            ' Python ile ayný: kapsamla kýsmen kesiþen birleþik kontrol, "direktörlük raporunda yer alýr" uyarýsý sayýlýr.
            For Each n In members.Keys
                If scope.Exists(n) Then warningCount = warningCount + 1: Exit For
            Next n
        End If
    Next check
    For Each w In Warnings
        If UyariMi(w) Then
            If w(1) = "" Or scope.Exists(K(w(1))) Or Not Depts.Exists(K(w(1))) Then warningCount = warningCount + 1
        End If
    Next w
    Set rows = MaterialRows(scope)
    For Each row In rows
        If row(9) = "Aleyhte" Then adverse = adverse + 1
    Next row
    If FirstMode() Then
        ws.Range("A3").Value2 = "Karþýlaþtýrma bütçesi: ilk bütçe (yýl baþý)"
        ws.Range("A3").Font.Bold = True: ws.Range("A3").Font.Color = RGB(156, 87, 0)
    End If
    gap = Minus(actual, planned): rate = Divide(gap, planned): growth = Divide(Minus(actual, prior), prior)

    ' --- grafik verisi: gizli K:U sütunlarý
    Set pano = PanoRows(scope): Set PanoHazir = pano
    other = IIf(budgetYear, 8, 9)
    For i = 1 To 12
        monthly(i, 1) = 0#: monthly(i, 2) = 0#
    Next i
    For Each row In pano
        For j = 1 To 2
            If j = 1 Then m = row(7) Else m = row(other)
            If IsNull(m) Or IsNull(monthly(row(5), j)) Then
                monthly(row(5), j) = Null
            Else
                monthly(row(5), j) = monthly(row(5), j) + CDbl(m)
            End If
        Next j
    Next row
    If budgetYear Then
        Set departments = OzetFarklar(pano, 1): Set groups = OzetFarklar(pano, 2)
    Else
        Set departments = New Collection: Set groups = New Collection
    End If

    ' --- cümleler: sonuç, en çok ayrýlan bölümler, yýl sonu
    If IsNull(actual) Then
        sentence = "Veri yok"
    ElseIf IsNull(gap) Then
        sentence = OzetMetin("Gider ", "Cost was ") & OzetTutar(actual, True) & "."
    ElseIf Round(CDbl(gap), 2) = 0 Then
        sentence = OzetMetin("Gider ", "Cost was ") & OzetTutar(actual, True) & OzetMetin(", bütçeyle ayný.", ", the same as the budget.")
    Else
        text = "": If Not IsNull(rate) Then text = " (" & OzetOran(rate, "0.00") & ")"
        sentence = OzetMetin("Gider ", "Cost was ") & OzetTutar(actual, True) & OzetMetin(", bütçenin ", ", ") & OzetTutar(gap) & text & " " & OzetYon(gap) & OzetMetin(".", " budget.")
    End If
    text = "": note = ""
    For i = 1 To departments.Count
        If departments(i)(1) > 0 And text = "" Then text = departments(i)(0) & "|" & OzetTutar(departments(i)(1))
        If departments(i)(1) < 0 And note = "" Then note = departments(i)(0) & "|" & OzetTutar(departments(i)(1))
    Next i
    If text <> "" Then text = Replace(text, "|", " (") & ")"
    If note <> "" Then note = Replace(note, "|", " (") & ")"
    If text <> "" And note <> "" Then
        sentence = sentence & vbLf & OzetMetin("Bütçeyi en çok aþan bölüm " & text & ", en çok altýnda kalan " & note & ".", "Furthest over budget is " & text & ", furthest under is " & note & ".")
    ElseIf text <> "" Then
        sentence = sentence & vbLf & OzetMetin("Bütçeyi en çok aþan bölüm " & text & ".", "Furthest over budget is " & text & ".")
    ElseIf note <> "" Then
        sentence = sentence & vbLf & OzetMetin("Bütçenin en çok altýnda kalan bölüm " & note & ".", "Furthest under budget is " & note & ".")
    End If
    If Not IsNull(top(7)) Then
        If Round(CDbl(top(7)), 2) <> 0 Then sentence = sentence & vbLf & OzetMetin("Kalan aylar bütçede kalýrsa yýl " & OzetTutar(top(6), True) & " ile kapanýr; yýllýk bütçenin ", "If the remaining months stay on budget the year closes at " & OzetTutar(top(6), True) & ", ") & OzetTutar(top(7)) & " " & OzetYon(top(7)) & OzetMetin(".", " the annual budget.")
    End If
    ws.Range("A4:H4").Merge: ws.Range("A4").Value2 = sentence
    ws.Range("A4").WrapText = True: ws.Range("A4").VerticalAlignment = xlCenter: ws.Range("A4").Font.Size = 12: ws.Rows(4).RowHeight = 54

    ' --- kartlar
    ws.Rows(6).RowHeight = 22: ws.Rows(7).RowHeight = 32: ws.Rows(8).RowHeight = 22
    text = ""
    If Not IsNull(growth) Then text = OzetOran(growth, "0.0") & IIf(Minus(actual, prior) >= 0, OzetMetin(" artýþ", " higher"), OzetMetin(" azalýþ", " lower"))
    If budgetYear Then
        note = ""
        If Not IsNull(prior) Then note = OzetMetin("Geçen yýl ayný aylar ", "Same months last year ") & OzetTutar(prior, True)
        If note <> "" And text <> "" Then note = note & " " & ChrW(183) & " " & text
        OzetKart ws, 0, "Gerçekleþen gider", actual, note
        note = "": If Not IsNull(top(5)) Then note = OzetMetin("Yýllýk bütçe ", "Annual budget ") & OzetTutar(top(5), True)
        OzetKart ws, 1, "Bütçe", planned, note
        note = ""
        If Not IsNull(rate) Then
            If gap <> 0 Then note = OzetMetin("Bütçenin ", "") & OzetOran(rate, "0.00") & " " & OzetYon(gap) & OzetMetin("", " budget")
        End If
        OzetKart ws, 2, "Bütçeye göre fark", gap, note, OzetRenk(gap)
        note = ""
        If Not IsNull(top(7)) Then
            If top(7) <> 0 Then note = OzetMetin("Yýllýk bütçenin ", "") & OzetTutar(top(7)) & " " & OzetYon(top(7)) & OzetMetin("", " the annual budget")
        End If
        OzetKart ws, 3, "Yýl sonu tahmini", top(6), note, OzetRenk(top(7))
    Else
        OzetKart ws, 0, "Gerçekleþen gider", actual, ""
        OzetKart ws, 1, "Geçen yýl ayný aylar", prior, ""
        OzetKart ws, 2, "Geçen yýla göre fark", Minus(actual, prior), text
        OzetKart ws, 3, "Bütçe", "Bütçe yýlý dýþýnda", ""
    End If

    ' --- grafikler
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    scaleBy = 1
    For Each m In Picked.Keys
        For j = 1 To 2
            If Not IsNull(monthly(CLng(m), j)) Then If Abs(monthly(CLng(m), j)) >= 1000000 Then scaleBy = 1000000
        Next j
    Next m
    RowValues ws, 11, Array("Ay", "Gerçekleþen", IIf(budgetYear, "Bütçe", "Geçen yýl")), 11
    r = 11
    For Each m In Picked.Keys
        r = r + 1: ws.Cells(r, 11).Value2 = names(CLng(m) - 1)
        For j = 1 To 2
            If Not IsNull(monthly(CLng(m), j)) Then ws.Cells(r, 11 + j).Value2 = monthly(CLng(m), j) / scaleBy
        Next j
    Next m
    If pano.Count > 0 Then
        Set cht = OzetGrafik(ws, ws.Range("A10:H24"), xlColumnClustered, 11, Picked.Count, 2)
        GrafikGorunumu cht, "Aylara göre gider" & IIf(scaleBy = 1, " (TL)", " (mn TL)"), EtiketFmt(False), Array(RGB(47, 93, 124), RGB(180, 194, 204)), 9, True
        cht.ChartGroups(1).GapWidth = IIf(Picked.Count = 1, 320, IIf(Picked.Count = 2, 160, 45)): cht.ChartGroups(1).Overlap = -4
        cht.Legend.Position = xlLegendPositionTop
    End If
    OzetFarkGrafigi ws, ws.Range("A26:D42"), 15, departments, 10, "Bütçe farký en büyük bölümler"
    OzetFarkGrafigi ws, ws.Range("E26:H42"), 19, groups, 10, "Gider gruplarýnýn bütçe farký"
    ws.Columns("J:U").Hidden = True

    ' --- tablolar
    r = IIf(departments.Count > 0, 44, 26)
    For Each section In Array("Aleyhte", "Lehte")
        OzetBaslik ws, r, IIf(section = "Aleyhte", "Bütçeyi en çok aþan kalemler", "Bütçenin en çok altýnda kalan kalemler"): r = r + 1
        RowValues ws, r, Array("Müdürlük", "Bölüm", "Kod", "Gider kalemi", "Gerçekleþen (TL)", "Bütçe (TL)", "Fark (TL)", "Sapma (%)")
        With ws.Range(ws.Cells(r, 1), ws.Cells(r, 8))
            .Font.Size = 10: .Font.Bold = True: .Font.Color = RGB(102, 117, 127)
        End With
        ws.Range(ws.Cells(r, 5), ws.Cells(r, 8)).HorizontalAlignment = xlRight
        OzetAltCizgi ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)), RGB(159, 176, 188)
        ws.Rows(r).RowHeight = 20: r = r + 1
        shown = 0: wanted = CStr(section)
        For Each row In rows
            If row(9) = wanted And shown < RuleTop() Then
                RowValues ws, r, Array(row(0), row(1), row(2), row(3), row(5), row(6), row(7), row(8))
                ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).NumberFormat = "#,##0;-#,##0;0": ws.Cells(r, 8).NumberFormat = "0.0%"
                ws.Cells(r, 3).HorizontalAlignment = xlLeft
                With ws.Range(ws.Cells(r, 7), ws.Cells(r, 8)).Font
                    .Bold = True: .Color = OzetRenk(row(7))
                End With
                OzetAltCizgi ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)), RGB(232, 237, 240)
                ws.Rows(r).RowHeight = 18
                r = r + 1: shown = shown + 1
            End If
        Next row
        If shown = 0 Then
            If budgetYear Then ws.Cells(r, 1).Value2 = "Önemlilik eþiðini aþan kalem yok" Else ws.Cells(r, 1).Value2 = "Bütçe yýlý dýþýnda"
            r = r + 1
        End If
        r = r + 1
    Next section

    ' --- göstergeler: etiket A, tam tutar D sütununda
    OzetBaslik ws, r, "Göstergeler (tam tutar)": r = r + 1
    If budgetYear Then
        labels = Array("Gerçekleþen (TL)", "Bütçe (TL)", "Gerçekleþen " & MinusSign() & " bütçe (TL)", "Sapma oraný (%)", "Yön", "Yýl sonu tahmini: gerçekleþen + kalan bütçe (TL)", "Yýllýk bütçe (TL)", "Tahmin " & MinusSign() & " yýllýk bütçe (TL)", "Veri kontrolü", "Uyarý sayýsý", "Önemli sapma", "Önemlilik eþiði", "Bütçe deðiþimi (önceki aya göre)", "Üst üste aleyhte giden kalem")
        values = Array(actual, planned, gap, rate, Direction(gap), top(6), top(5), top(7), verified & " / " & total & " kontrol doðrulandý", warningCount, rows.Count & " kalem (" & adverse & " aleyhte)", ThresholdText(), ChangeFact(scope), TrendFact(scope))
        formats = Array(MoneyFmt, MoneyFmt, MoneyFmt, PctFmt, "", MoneyFmt, MoneyFmt, MoneyFmt, "", "0", "", "", "", "")
    Else
        labels = Array("Gerçekleþen (TL)", "Önceki yýl gerçekleþen (TL)", "Gerçekleþen " & MinusSign() & " önceki yýl (TL)", "Önceki yýla göre deðiþim (%)", "Bütçe karþýlaþtýrmasý", "Veri kontrolü", "Uyarý sayýsý", "Önemli sapma", "Önemlilik eþiði", "Bütçe deðiþimi (önceki aya göre)", "Üst üste aleyhte giden kalem")
        values = Array(actual, prior, Minus(actual, prior), growth, "Bütçe yýlý dýþýnda", verified & " / " & total & " kontrol doðrulandý", warningCount, "Uygulanmadý", ThresholdText(), ChangeFact(scope), TrendFact(scope))
        formats = Array(MoneyFmt, MoneyFmt, MoneyFmt, PctFmt, "", "", "0", "", "", "", "")
    End If
    For i = 0 To UBound(labels)
        ws.Cells(r, 1).Value2 = labels(i)
        RowValues ws, r, Array(values(i)), 4
        ws.Cells(r, 4).HorizontalAlignment = xlLeft
        If formats(i) <> "" Then ws.Cells(r, 4).NumberFormat = formats(i)
        If labels(i) = "Yön" Then PaintDirection ws.Cells(r, 4)
        OzetAltCizgi ws.Range(ws.Cells(r, 1), ws.Cells(r, 4)), RGB(232, 237, 240)
        ws.Rows(r).RowHeight = 18
        r = r + 1
    Next i
    With ws.PageSetup
        .Orientation = xlPortrait
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(r - 1, 8)).Address
    End With
    ws.Activate: ActiveWindow.DisplayGridlines = False
End Sub

' ---------------------------------------------------------------- Pano (filtreli yönetim panosu)
' Python analiz.add_pano_sheet ile ayný düzen ve formüller. Pivot/dilimleyici yerine formül tabanlýdýr:
' makrosuz açýlýr, yenileme gerektirmez. Veri: bölüm x gider kalemi x seçili ay.

Public Function PanoRows(ByVal scope As Object) As Collection
    Dim result As Collection, items As Object, n As Variant, code As Variant, d As Object, meta As Variant, m As Variant
    Dim names As Variant, budgetValue As Variant, itemNamesOfDept As Object
    Set result = New Collection
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    Set items = ItemNames()
    For Each n In scope.Keys
        meta = Depts(n): Set d = CurrentSnap(CStr(n))
        If Not d Is Nothing Then
            Set itemNamesOfDept = d("names")
            For Each code In items.Keys
                If itemNamesOfDept.Exists(code) Then
                    For Each m In Picked.Keys
                        budgetValue = Null
                        If ReportYear = CloseYear Then budgetValue = ValAt(d, "B" & Sep & P(ReportYear, CLng(m)) & Sep & code)
                        result.Add Array(meta(1), meta(0), GroupOf(CLng(code)), CLng(code), itemNamesOfDept.Item(code), CLng(m), names(CLng(m) - 1) & " " & ReportYear, _
                            ValAt(d, "A" & Sep & P(ReportYear, CLng(m)) & Sep & code), budgetValue, ValAt(d, "A" & Sep & P(ReportYear - 1, CLng(m)) & Sep & code))
                    Next m
                End If
            Next code
        End If
    Next n
    Set PanoRows = result
End Function

Private Function UniqueColumn(ByVal rows As Collection, ByVal index As Long) As Collection
    Dim seen As Object, row As Variant, result As Collection
    Set seen = CreateObject("Scripting.Dictionary"): Set result = New Collection  ' büyük/küçük harf duyarlý (Python gibi)
    For Each row In rows
        If Not seen.Exists(CStr(row(index))) Then seen.Add CStr(row(index)), True: result.Add row(index)
    Next row
    Set UniqueColumn = result
End Function

Public Sub WritePano(ByVal wb As Workbook, ByVal scope As Object)
    Dim ws As Worksheet, data As Worksheet, lists As Worksheet, rows As Collection, row As Variant, buffer() As Variant
    Dim i As Long, j As Long, last As Long, r As Long, c As Long, col As Long, budgetYear As Boolean, value As Variant
    Dim managers As Collection, departments As Collection, groups As Collection, item As Variant, deptManager As Object
    Dim refA As String, refB As String, refC As String, refF As String, refH As String, refI As String, refJ As String
    Dim filters As String, monthRow As Long, monthEnd As Long, groupRow As Long, groupEnd As Long, deptRow As Long, deptEnd As Long
    Dim m As Variant, monthNames As Variant, cht As Object, s As Object, labels As Variant, formulas As Variant, formats As Variant
    budgetYear = (ReportYear = CloseYear)
    monthNames = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    ' Yönetici Özeti ayný kapsamýn satýrlarýný az önce okudu; ikinci kez okunmaz
    If PanoHazir Is Nothing Then Set rows = PanoRows(scope) Else Set rows = PanoHazir
    Set PanoHazir = Nothing
    Set managers = UniqueColumn(rows, 0): Set departments = UniqueColumn(rows, 1): Set groups = UniqueColumn(rows, 2)
    Set deptManager = CreateObject("Scripting.Dictionary")
    For Each row In rows
        deptManager(CStr(row(1))) = row(0)
    Next row

    Set data = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): data.Name = "_Pano Veri"
    RowValues data, 1, Array("Müdürlük", "Bölüm", "Gider grubu", "Gider kodu", "Gider kalemi", "Ay no", "Ay", "Gerçekleþen (TL)", "Bütçe (TL)", "Önceki yýl (TL)")
    If rows.Count > 0 Then
        ReDim buffer(1 To rows.Count, 1 To 10)
        i = 0
        For Each row In rows
            i = i + 1
            For j = 0 To 9
                value = row(j)
                If IsNull(value) Then
                    value = Empty
                ElseIf VarType(value) = vbDecimal Then
                    value = CDbl(value)
                End If
                buffer(i, j + 1) = value
            Next j
        Next row
        data.Range("A2").Resize(rows.Count, 10).Value2 = buffer
    End If
    data.Visible = xlSheetHidden
    Set lists = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count)): lists.Name = "_Pano Liste"
    For Each item In Array(1, 2, 3)
        lists.Cells(1, item).Value2 = "Tümü": r = 2
        If item = 1 Then
            For Each value In managers
                lists.Cells(r, 1).Value2 = value: r = r + 1
            Next value
        ElseIf item = 2 Then
            For Each value In departments
                lists.Cells(r, 2).Value2 = value: r = r + 1
            Next value
        Else
            For Each value In groups
                lists.Cells(r, 3).Value2 = value: r = r + 1
            Next value
        End If
    Next item
    lists.Visible = xlSheetHidden

    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(1)): ws.Name = "Pano"
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    last = rows.Count + 1: If last < 2 Then last = 2
    refA = "'_Pano Veri'!$A$2:$A$" & last: refB = "'_Pano Veri'!$B$2:$B$" & last: refC = "'_Pano Veri'!$C$2:$C$" & last
    refF = "'_Pano Veri'!$F$2:$F$" & last: refH = "'_Pano Veri'!$H$2:$H$" & last
    refI = "'_Pano Veri'!$I$2:$I$" & last: refJ = "'_Pano Veri'!$J$2:$J$" & last
    filters = Crit(refA, "$B$4") & "," & Crit(refB, "$B$5") & "," & Crit(refC, "$B$6")

    ws.Range("A1").Value2 = "Pano"
    ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Color = RGB(35, 60, 87)
    ws.Range("A2").Value2 = "Filtreleri B4:B6 hücrelerindeki açýlýr listelerden seçin; tablolar ve grafikler kendiliðinden güncellenir. Eksik aylýk tutarlar 0 sayýlýr; kesin toplamlar Genel Özet sayfasýndadýr."
    ws.Range("A2").Font.Italic = True: ws.Range("A2").Font.Color = RGB(91, 107, 117)
    labels = Array("Müdürlük", "Bölüm", "Gider grubu")
    For i = 0 To 2
        ws.Cells(4 + i, 1).Value2 = labels(i): ws.Cells(4 + i, 1).Font.Bold = True
        ws.Cells(4 + i, 2).Value2 = "Tümü": ws.Cells(4 + i, 2).Interior.Color = RGB(255, 244, 218)
        Select Case i
            Case 0: j = managers.Count
            Case 1: j = departments.Count
            Case Else: j = groups.Count
        End Select
        With ws.Cells(4 + i, 2).Validation
            .Delete
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="='_Pano Liste'!$" & Chr$(65 + i) & "$1:$" & Chr$(65 + i) & "$" & (j + 1)
            .ErrorMessage = "Listeden seçin."
        End With
    Next i

    labels = Array("Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma (%)", "Yön", "Önceki yýl ayný aylar (TL)")
    formulas = Array("=SUMIFS(" & refH & "," & filters & ")", BudgetFormula("=SUMIFS(" & refI & "," & filters & ")", budgetYear), _
        "=IF(E5="""","""",E4-E5)", "=IF(OR(E5="""",E5=0),"""",E6/E5)", "=IF(E6="""","""",IF(E6>0,""Aleyhte"",IF(E6<0,""Lehte"",""Bütçede"")))", _
        "=SUMIFS(" & refJ & "," & filters & ")")
    formats = Array(MoneyFmt, MoneyFmt, MoneyFmt, PctFmt, "", MoneyFmt)
    For i = 0 To 5
        ws.Cells(4 + i, 4).Value2 = labels(i): ws.Cells(4 + i, 4).Font.Bold = True
        ws.Cells(4 + i, 5).Formula = formulas(i)
        If formats(i) <> "" Then ws.Cells(4 + i, 5).NumberFormat = formats(i)
    Next i
    ws.Range("E8").Font.Bold = True

    monthRow = 12
    PanoHeader ws, monthRow - 1, 1, Array("Ay", "Gerçekleþen (TL)", "Bütçe (TL)", "Önceki yýl (TL)", VarianceTitle())
    r = monthRow
    For Each m In Picked.Keys
        ws.Cells(r, 1).Value2 = monthNames(CLng(m) - 1) & " " & ReportYear
        ws.Cells(r, 2).Formula = "=SUMIFS(" & refH & "," & filters & "," & refF & "," & CLng(m) & ")"
        ws.Cells(r, 3).Formula = BudgetFormula("=SUMIFS(" & refI & "," & filters & "," & refF & "," & CLng(m) & ")", budgetYear)
        ws.Cells(r, 4).Formula = "=SUMIFS(" & refJ & "," & filters & "," & refF & "," & CLng(m) & ")"
        ws.Cells(r, 5).Formula = "=IF(C" & r & "="""","""",B" & r & "-C" & r & ")"
        r = r + 1
    Next m
    monthEnd = r - 1

    groupRow = monthEnd + 3
    PanoHeader ws, groupRow - 1, 1, Array("Gider grubu", "Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma (%)")
    r = groupRow
    For Each item In groups
        ws.Cells(r, 1).Value2 = item
        ws.Cells(r, 2).Formula = "=SUMIFS(" & refH & "," & Crit(refA, "$B$4") & "," & Crit(refB, "$B$5") & "," & refC & ",A" & r & ")"
        ws.Cells(r, 3).Formula = BudgetFormula("=SUMIFS(" & refI & "," & Crit(refA, "$B$4") & "," & Crit(refB, "$B$5") & "," & refC & ",A" & r & ")", budgetYear)
        ws.Cells(r, 4).Formula = "=IF(C" & r & "="""","""",B" & r & "-C" & r & ")"
        ws.Cells(r, 5).Formula = "=IF(OR(C" & r & "="""",C" & r & "=0),"""",D" & r & "/C" & r & ")"
        r = r + 1
    Next item
    groupEnd = r - 1

    deptRow = groupEnd + 3
    PanoHeader ws, deptRow - 1, 1, Array("Bölüm", "Müdürlük", "Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma (%)")
    r = deptRow
    For Each item In departments
        ws.Cells(r, 1).Value2 = item: ws.Cells(r, 2).Value2 = deptManager(CStr(item))
        ws.Cells(r, 3).Formula = "=SUMIFS(" & refH & "," & Crit(refA, "$B$4") & "," & Crit(refC, "$B$6") & "," & refB & ",A" & r & ")"
        ws.Cells(r, 4).Formula = BudgetFormula("=SUMIFS(" & refI & "," & Crit(refA, "$B$4") & "," & Crit(refC, "$B$6") & "," & refB & ",A" & r & ")", budgetYear)
        ws.Cells(r, 5).Formula = "=IF(D" & r & "="""","""",C" & r & "-D" & r & ")"
        ws.Cells(r, 6).Formula = "=IF(OR(D" & r & "="""",D" & r & "=0),"""",E" & r & "/D" & r & ")"
        r = r + 1
    Next item
    deptEnd = r - 1

    ws.Range(ws.Cells(monthRow, 2), ws.Cells(monthEnd, 5)).NumberFormat = MoneyFmt
    If groupEnd >= groupRow Then ws.Range(ws.Cells(groupRow, 2), ws.Cells(groupEnd, 4)).NumberFormat = MoneyFmt: ws.Range(ws.Cells(groupRow, 5), ws.Cells(groupEnd, 5)).NumberFormat = PctFmt
    If deptEnd >= deptRow Then ws.Range(ws.Cells(deptRow, 3), ws.Cells(deptEnd, 5)).NumberFormat = MoneyFmt: ws.Range(ws.Cells(deptRow, 6), ws.Cells(deptEnd, 6)).NumberFormat = PctFmt
    ws.Columns("A").ColumnWidth = 24: ws.Columns("B:C").ColumnWidth = 20: ws.Columns("D").ColumnWidth = 26
    ws.Columns("E").ColumnWidth = 22: ws.Columns("F").ColumnWidth = 14

    ' Grafikler: aylýk gerçekleþen/bütçe sütun + önceki yýl çizgi; gider grubu sapmasý çubuk.
    Set cht = ws.ChartObjects.Add(ws.Range("H8").Left, ws.Range("H8").Top, 737, 232).Chart
    cht.ChartType = xlColumnClustered
    Do While cht.SeriesCollection.Count > 0
        cht.SeriesCollection(1).Delete
    Loop
    For c = 2 To IIf(budgetYear, 3, 2)
        Set s = cht.SeriesCollection.NewSeries
        s.Name = "='Pano'!" & ws.Cells(monthRow - 1, c).Address
        s.Values = ws.Range(ws.Cells(monthRow, c), ws.Cells(monthEnd, c))
        s.XValues = ws.Range(ws.Cells(monthRow, 1), ws.Cells(monthEnd, 1))
    Next c
    Set s = cht.SeriesCollection.NewSeries
    s.Name = "='Pano'!" & ws.Cells(monthRow - 1, 4).Address
    s.Values = ws.Range(ws.Cells(monthRow, 4), ws.Cells(monthEnd, 4))
    s.XValues = ws.Range(ws.Cells(monthRow, 1), ws.Cells(monthEnd, 1))
    s.ChartType = xlLine
    s.Format.Line.ForeColor.RGB = RGB(154, 123, 47): s.Format.Line.Weight = 1.75
    cht.HasLegend = True: cht.Legend.Position = xlLegendPositionTop
    GrafikGorunumu cht, "Aylýk gerçekleþen ve bütçe (mn TL)", EtiketFmt(True), Array(RGB(47, 93, 124), RGB(180, 194, 204)), 8, True
    cht.ChartGroups(1).GapWidth = 45: cht.ChartGroups(1).Overlap = -4
    If budgetYear And groupEnd >= groupRow Then
        Set cht = ws.ChartObjects.Add(ws.Range("H25").Left, ws.Range("H25").Top, 520, 230).Chart
        cht.ChartType = xlBarClustered
        Do While cht.SeriesCollection.Count > 0
            cht.SeriesCollection(1).Delete
        Loop
        Set s = cht.SeriesCollection.NewSeries
        s.Name = "='Pano'!" & ws.Cells(groupRow - 1, 4).Address
        s.Values = ws.Range(ws.Cells(groupRow, 4), ws.Cells(groupEnd, 4))
        s.XValues = ws.Range(ws.Cells(groupRow, 1), ws.Cells(groupEnd, 1))
        cht.HasLegend = False
        GrafikGorunumu cht, "Gider grubu: bütçe farký (TL)", EtiketFmt(True, OzetMetin(" mn", "m")), Array(RGB(47, 93, 124)), 8
        cht.ChartGroups(1).GapWidth = 45
        cht.Axes(xlCategory).ReversePlotOrder = True
    End If
    ws.Activate: ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False: ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ActiveWindow.SplitColumn = 0: ActiveWindow.SplitRow = 7: ActiveWindow.FreezePanes = True
End Sub

Private Function Crit(ByVal reference As String, ByVal cell As String) As String
    Crit = reference & ",IF(" & cell & "=""Tümü"",""*""," & cell & ")"
End Function

Private Function BudgetFormula(ByVal formula As String, ByVal budgetYear As Boolean) As String
    If budgetYear Then BudgetFormula = formula Else BudgetFormula = "="""""
End Function

Private Sub PanoHeader(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal titles As Variant)
    RowValues ws, r, titles, c
    With ws.Range(ws.Cells(r, c), ws.Cells(r, c + UBound(titles)))
        .Interior.Color = RGB(231, 238, 242): .Font.Bold = True: .Font.Color = RGB(38, 55, 70): .WrapText = True
    End With
End Sub
