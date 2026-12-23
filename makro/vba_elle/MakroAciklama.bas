Attribute VB_Name = "MakroAciklama"
Option Explicit

Private Function Identity(ByVal wb As Workbook) As String
    Dim ws As Worksheet
    Set ws = wb.Worksheets("_Rapor Kimliði")
    If ws.Range("A1").Value2 <> "ButceSapmasi-1" Then Fail "Rapor kimliði tanýnmadý: " & wb.Name
    Identity = CStr(ws.Range("C1").Value2) & Sep & CStr(ws.Range("D1").Value2) & Sep & CStr(ws.Range("E1").Value2)
End Function

Public Function ExpensePositions(ByVal wb As Workbook, ByRef rows As Object, ByRef columns As Object, ByRef notes As Object) As Worksheet
    Dim ws As Worksheet, r As Long, c As Long, endCol As Long, n As String, code As String, title As String
    Set rows = Dict(): Set columns = Dict(): Set notes = Dict()
    Set ws = wb.Worksheets("Giderler")
    For r = 6 To ws.Cells(ws.Rows.Count, 3).End(xlUp).Row
        If Len(CStr(ws.Cells(r, 2).Value2)) > 0 And IsNumeric(ws.Cells(r, 2).Value2) Then
            code = CStr(CLng(ws.Cells(r, 2).Value2))
            If rows.Exists(code) Then Fail "Mükerrer gider kodu " & code & ": " & wb.Name & " › Giderler, satýr " & r
            rows.Add code, r
        End If
    Next r
    endCol = ws.Cells(5, ws.Columns.Count).End(xlToLeft).Column
    For c = 4 To endCol
        title = K(ws.Cells(5, c).Value2)
        If InStr(title, "gerceklesen") > 0 And Left$(title, 5) <> "butce" Then
            n = CanonicalDept(CStr(ws.Cells(4, c).MergeArea.Cells(1, 1).Value2))
            If n = "" Then Fail "Bölüm baþlýðý boþ: " & wb.Name & " › Giderler, " & ws.Cells(4, c).Address(False, False) & " (""" & CStr(ws.Cells(5, c).Value2) & """ sütununun üstü)"
            If columns.Exists(n) Then Fail "Ayný bölüm iki kez okunuyor: """ & CStr(ws.Cells(4, c).MergeArea.Cells(1, 1).Value2) & """ (" & wb.Name & " › Giderler, " & ws.Cells(5, c).Address(False, False) & " """ & CStr(ws.Cells(5, c).Value2) & """). Rapor baþlýklarý deðiþmiþ olabilir; sürüm notlarýna bakýn."
            columns.Add n, c
        ElseIf title = "aciklama" Then
            n = CanonicalDept(CStr(ws.Cells(4, c).MergeArea.Cells(1, 1).Value2))
            If notes.Exists(n) Then Fail "Ayný bölümde iki açýklama sütunu var: """ & CStr(ws.Cells(4, c).MergeArea.Cells(1, 1).Value2) & """ (" & wb.Name & " › Giderler, " & ws.Cells(5, c).Address(False, False) & ")"
            notes.Add n, c
        End If
    Next c
    Set ExpensePositions = ws
End Function

Public Sub AciklamaBirlestir()
    Dim generalPath As Variant, fd As Object, file As Variant, general As Workbook, manager As Workbook
    Dim gs As Worksheet, ms As Worksheet, gr As Object, gc As Object, gn As Object, mr As Object, mc As Object, mn As Object
    Dim merged As Object, names As Object, code As Variant, dept As Variant, id As String, text As String, signature As String
    Dim r As Long, c As Long, i As Long, value As Variant, note As String, errText As String, target As Variant
    Dim output As Workbook, ws As Worksheet, display As Boolean, security As Long, didSave As Boolean, accepted As Object
    Dim frozen As Boolean, savePath As String, meta As Worksheet, exists As Boolean, fso As Object, generalLang As String
    If WorkRunning Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    display = Application.DisplayAlerts: security = Application.AutomationSecurity
    On Error GoTo Bad
    generalPath = Application.GetOpenFilename(T("Excel raporu (*.xlsx),*.xlsx"), , T("Açýklamalar eklenecek direktörlük raporunu seçin"))
    If VarType(generalPath) = vbBoolean Then Exit Sub
    Set fd = Application.FileDialog(3): fd.AllowMultiSelect = True
    fd.Title = T("Açýklama yazýlan müdürlük raporlarýný seçin")
    fd.Filters.Clear: fd.Filters.Add "Excel", "*.xlsx"
    If fd.Show <> -1 Then Exit Sub
    Application.AutomationSecurity = 3: Application.DisplayAlerts = False
    Set general = ReadBook(CStr(generalPath)): signature = Identity(general)
    ' Ýngilizce rapor bellekte Türkçe adlara döner; birleþik rapor genel raporun dilinde kaydedilir.
    generalLang = RaporDili(general): RaporuTurkceAc general
    If general.Worksheets("_Rapor Kimliði").Range("B1").Value2 <> "Direktörlük" Then Fail "Ýlk seçilen dosya direktörlük raporu olmalý."
    Set gs = ExpensePositions(general, gr, gc, gn)
    Set merged = Dict(): Set accepted = Dict(): Set names = Dict()
    Set meta = general.Worksheets("_Rapor Kimliði")
    For r = 2 To meta.Cells(meta.Rows.Count, 1).End(xlUp).Row
        names(CanonicalDept(CStr(meta.Cells(r, 1).Value2))) = CStr(meta.Cells(r, 1).Value2)
    Next r
    For Each file In fd.SelectedItems
        If LCase$(CStr(file)) = LCase$(CStr(generalPath)) Then Fail "Genel raporu müdürlük dosyasý olarak seçmeyin."
        Set manager = ReadBook(CStr(file)): RaporuTurkceAc manager
        If Identity(manager) <> signature Then Fail "Dönem, kapanýþ veya ay seçimi farklý: " & manager.Name
        If manager.Worksheets("_Rapor Kimliði").Range("B1").Value2 <> "Müdürlük" Then Fail "Müdürlük raporu bekleniyor: " & manager.Name
        Set ms = ExpensePositions(manager, mr, mc, mn)
        If mn.Count <> mc.Count Or mr.Count <> gr.Count Then Fail "Gider/açýklama yapýsý farklý: " & manager.Name
        For Each dept In mc.Keys
            If Not gc.Exists(dept) Or Not names.Exists(dept) Then Fail "Bölüm genel raporda yok: " & dept
            If accepted.Exists(dept) Then Fail "Bölüm birden fazla müdürlük dosyasýnda seçildi: " & dept
            accepted.Add dept, True
            For Each code In gr.Keys
                If Not mr.Exists(code) Then Fail "Alt gider kodu eksik: " & code
                If ms.Cells(mr(code), 3).Value2 <> gs.Cells(gr(code), 3).Value2 Then Fail "Alt gider adý farklý: " & code
                For i = 0 To 1
                    value = Num(ms.Cells(mr(code), mc(dept) + i).Value2)
                    If Changed(value, Num(gs.Cells(gr(code), gc(dept) + i).Value2)) Then Fail "Rapor tutarlarý farklý: " & dept & " / " & code
                Next i
                If ms.Cells(mr(code), mn(dept)).HasFormula Then Fail "Açýklama sabit metin olmalý: " & dept & " / " & code
                If IsError(ms.Cells(mr(code), mn(dept)).Value2) Then Fail "Açýklama hücresinde hata var."
                note = Trim$(CStr(ms.Cells(mr(code), mn(dept)).Value2))
                If note <> "" Then merged(CStr(code) & Sep & dept) = note
            Next code
        Next dept
        manager.Close False: Set manager = Nothing
    Next file
    If accepted.Count <> gc.Count Then Fail "Tüm bölümleri kapsayan müdürlük raporlarýný seçin. Eksik bölüm sayýsý: " & gc.Count - accepted.Count
    target = Application.GetSaveAsFilename(InitialFileName:=fso.BuildPath(fso.GetParentFolderName(CStr(generalPath)), fso.GetBaseName(CStr(generalPath)) & "_" & DosyaAdi("Aciklamali") & "_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"), FileFilter:="Excel (*.xlsx),*.xlsx", Title:=T("Birleþtirilmiþ yeni raporu kaydedin"))
    If VarType(target) = vbBoolean Then GoTo Done
    savePath = CStr(target)
    If LCase$(Right$(savePath, 5)) <> ".xlsx" Then savePath = savePath & ".xlsx"
    If fso.FileExists(savePath) Then Fail "Var olan dosyanýn üzerine yazýlmayacak; yeni dosya adý seçin."
    ' Validate before creating a copy. Source workbooks are never edited.
    general.SaveCopyAs savePath
    Set output = Application.Workbooks.Open(Filename:=savePath, UpdateLinks:=0)
    For Each ws In output.Worksheets
        If ws.Name = "Alt Gider Açýklamalarý" Then ws.Delete: Exit For
    Next ws
    On Error Resume Next
    output.Worksheets("Açýklama Durumu").Delete
    On Error GoTo Bad
    Set ws = output.Worksheets.Add(After:=output.Worksheets(output.Worksheets.Count))
    ws.Name = "Alt Gider Açýklamalarý"
    RowValues ws, 1, Array("Ana gider", "Alt gider kodu", "Alt gider", "Bölümlere ait açýklamalar")
    r = 2
    For Each code In gr.Keys
        text = ""
        For Each dept In gc.Keys
            id = CStr(code) & Sep & dept
            If merged.Exists(id) Then
                If text <> "" Then text = text & vbLf
                text = text & names(dept) & ": " & merged(id)
            End If
        Next dept
        If Len(text) > 32767 Then Fail "Açýklama Excel hücre sýnýrýný aþýyor: " & code
        RowValues ws, r, Array(gs.Cells(gr(code), 1).Value2, CLng(code), gs.Cells(gr(code), 3).Value2, text)
        If (InStr(text, "[Kontrol bekliyor") > 0 Or InStr(text, "[Awaiting review") > 0) Then ws.Cells(r, 4).Font.Color = RGB(190, 48, 58)
        r = r + 1
    Next code
    Header ws.Range("A1:D1"): ws.Columns("A:C").AutoFit: ws.Columns("D").ColumnWidth = 100
    ws.UsedRange.WrapText = True: ws.UsedRange.Rows.AutoFit
    If generalLang = "en" Then RaporuCevir output
    output.Save: output.Close False: Set output = Nothing: didSave = True
Done:
    On Error Resume Next
    If Not manager Is Nothing Then manager.Close False
    If Not general Is Nothing Then general.Close False
    If Not output Is Nothing Then output.Close False
    If Not didSave And savePath <> "" Then
        If fso.FileExists(savePath) Then fso.DeleteFile savePath, True
    End If
    Application.DisplayAlerts = display: Application.AutomationSecurity = security
    On Error GoTo 0
    If didSave Then
        MsgBox T("Açýklamalar bölüm adlarýyla birleþtirildi:" & vbCrLf & savePath), vbInformation
    ElseIf errText <> "" Then
        MsgBox T("Açýklamalar birleþtirilemedi: " & errText), vbExclamation
    End If
    Exit Sub
Bad:
    errText = Err.Description
    Resume Done
End Sub
