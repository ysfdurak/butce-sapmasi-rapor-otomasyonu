Attribute VB_Name = "MakroAnaliz"
Option Explicit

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

Public Sub WriteExecutive(ByVal wb As Workbook, ByVal scope As Object, ByVal general As Boolean)
    Dim ws As Worksheet, rows As Collection, row As Variant, r As Long, budgetYear As Boolean, actual As Variant, planned As Variant
    Dim layout As Collection, top As Variant, verified As Long, total As Long, check As Variant, members As Object, n As Variant, include As Boolean
    Dim warningCount As Long, w As Variant, adverse As Long, labels As Variant, values As Variant, formats As Variant, i As Long
    Dim section As Variant, shown As Long, wanted As String, last As Variant
    budgetYear = (ReportYear = CloseYear)
    Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
    ws.Name = "Yönetici Özeti"
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 11
    ws.Range("A1").Value2 = "Yönetici özeti"
    ws.Range("A1").Font.Size = 16: ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Color = RGB(35, 60, 87)
    ws.Range("A2").Value2 = MonthCaption() & " " & ChrW(183) & " Kaynak kapanýþ " & P(CloseYear, CloseMonth)
    ws.Range("A2").Font.Color = RGB(91, 107, 117)
    actual = ExpenseTotal(scope, "A", ReportYear): planned = Null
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
        If w(1) = "" Or scope.Exists(K(w(1))) Or Not Depts.Exists(K(w(1))) Then warningCount = warningCount + 1
    Next w
    Set rows = MaterialRows(scope)
    For Each row In rows
        If row(9) = "Aleyhte" Then adverse = adverse + 1
    Next row
    RowValues ws, 4, Array("Gösterge", "Deðer")
    labels = Array("Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma oraný (%)", "Yön", "Yýl sonu tahmini: gerçekleþen + kalan bütçe (TL)", "Yýllýk bütçe (TL)", "Tahmin " & MinusSign() & " yýllýk bütçe (TL)", "Veri kontrolü", "Uyarý sayýsý", "Önemli sapma", "Önemlilik eþiði", "Bütçe deðiþimi (önceki aya göre)", "Üst üste aleyhte giden kalem")
    If budgetYear Then
        values = Array(actual, planned, Minus(actual, planned), Divide(Minus(actual, planned), planned), Direction(Minus(actual, planned)), top(6), top(5), top(7), verified & " / " & total & " kontrol doðrulandý", warningCount, rows.Count & " kalem (" & adverse & " aleyhte)", ThresholdText(), ChangeFact(scope), TrendFact(scope))
    Else
        values = Array(actual, Null, Null, Null, "Bütçe yýlý dýþýnda", Null, Null, Null, verified & " / " & total & " kontrol doðrulandý", warningCount, "Uygulanmadý", ThresholdText(), ChangeFact(scope), TrendFact(scope))
    End If
    formats = Array(MoneyFmt, MoneyFmt, MoneyFmt, PctFmt, "", MoneyFmt, MoneyFmt, MoneyFmt, "", "0", "", "", "", "")
    If FirstMode() Then
        ws.Range("A3").Value2 = "Karþýlaþtýrma bütçesi: ilk bütçe (yýl baþý)"
        ws.Range("A3").Font.Bold = True: ws.Range("A3").Font.Color = RGB(156, 87, 0)
    End If
    For i = 0 To UBound(labels)
        RowValues ws, 5 + i, Array(labels(i), values(i))
        If formats(i) <> "" Then ws.Cells(5 + i, 2).NumberFormat = formats(i)
    Next i
    PaintDirection ws.Range("B9")
    Header ws.Range("A4:B4")
    r = 5 + UBound(labels) + 2
    For Each section In Array("Aleyhte", "Lehte")
        If section = "Aleyhte" Then ws.Cells(r, 1).Value2 = "En büyük aleyhte önemli sapmalar" Else ws.Cells(r, 1).Value2 = "En büyük lehte önemli sapmalar"
        ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Color = RGB(35, 60, 87): r = r + 1
        RowValues ws, r, Array("Müdürlük", "Bölüm", "Gider kodu", "Gider kalemi", "Gerçekleþen (TL)", "Bütçe (TL)", VarianceTitle(), "Sapma (%)")
        Header ws.Range(ws.Cells(r, 1), ws.Cells(r, 8)): r = r + 1
        shown = 0: wanted = CStr(section)
        For Each row In rows
            If row(9) = wanted And shown < RuleTop() Then
                RowValues ws, r, Array(row(0), row(1), row(2), row(3), row(5), row(6), row(7), row(8))
                ws.Range(ws.Cells(r, 5), ws.Cells(r, 7)).NumberFormat = MoneyFmt: ws.Cells(r, 8).NumberFormat = PctFmt
                r = r + 1: shown = shown + 1
            End If
        Next row
        If shown = 0 Then
            If budgetYear Then ws.Cells(r, 1).Value2 = "Yok" Else ws.Cells(r, 1).Value2 = "Bütçe yýlý dýþýnda"
            r = r + 1
        End If
        r = r + 1
    Next section
    ws.Columns("A").ColumnWidth = 46: ws.Columns("B").ColumnWidth = 30: ws.Columns("C").ColumnWidth = 11
    ws.Columns("D").ColumnWidth = 32: ws.Columns("E:F").ColumnWidth = 20: ws.Columns("G").ColumnWidth = 22: ws.Columns("H").ColumnWidth = 12
    With ws.PageSetup
        .Orientation = xlLandscape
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
    Set rows = PanoRows(scope)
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
    Set cht = ws.ChartObjects.Add(ws.Range("H4").Left, ws.Range("H4").Top, 520, 230).Chart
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
    cht.HasTitle = True: cht.ChartTitle.Text = "Aylýk gerçekleþen ve bütçe (TL)"
    cht.Axes(xlValue).TickLabels.NumberFormat = AxisFmt()
    If budgetYear And groupEnd >= groupRow Then
        Set cht = ws.ChartObjects.Add(ws.Range("H21").Left, ws.Range("H21").Top, 520, 230).Chart
        cht.ChartType = xlBarClustered
        Do While cht.SeriesCollection.Count > 0
            cht.SeriesCollection(1).Delete
        Loop
        Set s = cht.SeriesCollection.NewSeries
        s.Name = "='Pano'!" & ws.Cells(groupRow - 1, 4).Address
        s.Values = ws.Range(ws.Cells(groupRow, 4), ws.Cells(groupEnd, 4))
        s.XValues = ws.Range(ws.Cells(groupRow, 1), ws.Cells(groupEnd, 1))
        cht.HasTitle = True: cht.ChartTitle.Text = "Gider grubu: gerçekleþen " & MinusSign() & " bütçe (TL)"
        cht.HasLegend = False
        cht.Axes(xlValue).TickLabels.NumberFormat = AxisFmt()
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
