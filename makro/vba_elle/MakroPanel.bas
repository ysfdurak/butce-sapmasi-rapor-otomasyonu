Attribute VB_Name = "MakroPanel"
Option Explicit

' Excel dosyayý kullanýcý açtýðýnda (makrolar etkinse) kendiliðinden çalýþýr. Kurulum.vbs PanelHazirla'yý
' çalýþtýramadýysa (makrolar kapalýyken kurulum) panel "Kurulum bekleniyor"da kalýyordu; ilk açýlýþta tamamlanýr.
Public Sub Auto_Open()
    Dim lb As Object
    On Error Resume Next
    Set lb = WorkspaceSheet("Kontrol Paneli").ListBoxes("MRV_Aylar")
    On Error GoTo 0
    If Not lb Is Nothing Then Exit Sub
    On Error GoTo Bad
    PanelHazirla
    Exit Sub
Bad:
    PanelDurum "Panel hazýrlanamadý: " & Err.Description & " Ayar dosyasý yolunu kontrol edip Alt+F8 > PanelHazirla çalýþtýrýn."
End Sub

Public Sub PanelHazirla()
    Dim ws As Worksheet, lb As Object, button As Object, i As Long, names As Variant, item As Variant
    Dim labels As Variant, actions As Variant, j As Long, old As Object, keep(1 To 12) As Boolean, hadList As Boolean, limit As Long
    If WorkRunning Then Exit Sub
    Set ws = WorkspaceSheet("Kontrol Paneli")
    On Error Resume Next
    Set old = ws.ListBoxes("MRV_Aylar")
    On Error GoTo 0
    hadList = Not old Is Nothing
    If hadList Then
        For i = 1 To 12
            keep(i) = old.Selected(i)
        Next i
    End If
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 4) = "MRV_" Then ws.Shapes(i).Delete
    Next i
    names = Split("Ocak Þubat Mart Nisan Mayýs Haziran Temmuz Aðustos Eylül Ekim Kasým Aralýk", " ")
    Set lb = ws.ListBoxes.Add(ws.Range("H7").Left, ws.Range("H7").Top, 170, 200)  ' 215 altýndaki Kaynaklar notunun üstüne biniyordu
    lb.Name = "MRV_Aylar": lb.MultiSelect = xlSimple
    For i = 0 To 11
        lb.AddItem T(Format$(i + 1, "00") & " " & names(i))  ' seçim sýrayla okunur, metin çevrilebilir
        If hadList Then
            lb.Selected(i + 1) = keep(i + 1)
        Else
            limit = 12
            If IsNumeric(ws.Range("D9").Value2) Then limit = CLng(ws.Range("D9").Value2)
            lb.Selected(i + 1) = (i < limit)
        End If
    Next i
    labels = Array("Ayar dosyasý seç", "Kaynaklar ve eþleþtirmeler", "Çýktý klasörü seç", "Kaynaklarý önizle", "Rapor oluþtur", "Açýklamalarý birleþtir", "Sentetik hesap testi", "Son çýktý klasörünü aç")
    actions = Array("AyarSec", "AyarKaynakOku", "KlasorSec", "KaynakOnizle", "RaporOlustur", "AciklamaBirlestir", "SentetikTest", "SonKlasoruAc")
    For i = 0 To UBound(labels)
        j = 17 + i * 2
        Set button = ws.Buttons.Add(ws.Cells(j, 2).Left, ws.Cells(j, 2).Top, 280, 24)
        button.Name = "MRV_Dugme" & i: button.Caption = T(labels(i))
        button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & actions(i)
    Next i
    ' Dil düðmesi ay listesinin saðýnda (MakroDil.DilDegistir); altýna konunca Kaynaklar notunun üstüne biniyordu
    Set button = ws.Buttons.Add(ws.Range("H7").Left + 180, ws.Range("H7").Top, 130, 24)
    button.Name = "MRV_Dil": button.Caption = "English / Türkçe"
    button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!DilDegistir"
    ' Geri bildirim (ortak desen: ysfdurak.com/sablonlar/geri-bildirim); kurum geri-bildirim.json ile kapatabilir
    If Not GeriBildirimKapali() Then
        Set button = ws.Buttons.Add(ws.Range("H7").Left + 180, ws.Range("H7").Top + 30, 130, 24)
        button.Name = "MRV_GeriBildirim": button.Caption = T("Geri bildirim ver")
        button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!GeriBildirim"
    End If
    ' Yeni sürüm: yalnýz indirme sayfasýný açar, makro internete baðlanmaz; kurum guncelleme.json ile kaldýrabilir
    If KurumAyari("guncelleme.json", "kapali") <> "true" Then
        Set button = ws.Buttons.Add(ws.Range("H7").Left + 180, ws.Range("H7").Top + 60, 130, 24)
        button.Name = "MRV_YeniSurum": button.Caption = T("Yeni sürüm var mý?")
        button.OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!YeniSurum"
    End If
    KurulumNotlariniKaldir
    PanelDiliniUygula
    AyarKaynakOku
    MerkezHazirla
    WorkspaceSheet("Çalýþma Merkezi").Activate
    ActiveWindow.DisplayGridlines = False
    PanelDurum "Hazýr. Aylarý seçin, kaynaklarý kontrol edin ve Rapor oluþtur'a basýn."
End Sub

' Þablondaki "kurulumdan sonra…" notlarý kurulum bitince yanlýþ bilgi olur; ilk hazýrlamada kaldýrýlýr.
Private Sub KurulumNotlariniKaldir()
    With WorkspaceSheet("Kontrol Paneli")
        If Left$(CStr(.Range("B4").Value2), 11) = "Kurulum.vbs" Then .Range("B4").Value2 = "Kaynak yollarýný ve eþleþtirmeleri Kaynaklar sayfasýndan yönetin."
        .Range("H7").Value2 = "": .Range("B33").Value2 = ""
    End With
    With WorkspaceSheet("Test Sonuçlarý")
        If .Range("A2").Value2 = "" Then .Range("A1").Value2 = "Test Sonuçlarý"
        .Range("B1").Value2 = ""
    End With
End Sub

Public Sub AyarSec()
    Dim path As Variant
    If WorkRunning Then Exit Sub
    path = Application.GetOpenFilename(T("Excel ayar dosyasý (*.xlsx),*.xlsx"), , T("Ayarlar Excel'ini seçin"))
    If VarType(path) <> vbBoolean Then
        WorkspaceSheet("Kontrol Paneli").Range("D7").Value2 = CStr(path)
        AyarKaynakOku
        If Not SaveController() Then MsgBox T("Ayar yolu seçildi. Kontrol dosyasýný Ctrl+S ile kaydedin."), vbInformation
    End If
End Sub

Public Sub KlasorSec()
    If WorkRunning Then Exit Sub
    With Application.FileDialog(4)
        .Title = T("Raporlarýn kaydedileceði klasörü seçin")
        If .Show = -1 Then
            WorkspaceSheet("Kontrol Paneli").Range("D11").Value2 = .SelectedItems(1)
            If Not SaveController() Then MsgBox T("Çýktý yolu seçildi. Kontrol dosyasýný Ctrl+S ile kaydedin."), vbInformation
        End If
    End With
End Sub

Public Sub SonKlasoruAc()
    Dim path As String
    path = CStr(WorkspaceSheet("Kontrol Paneli").Range("D36").Value2)
    If path = "" Then MsgBox T("Henüz çýktý üretilmedi."), vbInformation: Exit Sub
    If Not CreateObject("Scripting.FileSystemObject").FolderExists(path) Then MsgBox T("Klasör bulunamadý: " & path), vbExclamation: Exit Sub
    CreateObject("Shell.Application").Open path
End Sub

Public Sub ReadPanel()
    Dim ws As Worksheet, lb As Object, i As Long, folder As String, normalized As String
    Set ws = WorkspaceSheet("Kontrol Paneli")
    RootPath = ThisWorkbook.Path
    SettingsPath = AbsPath(Trim$(CStr(ws.Range("D7").Value2)), ThisWorkbook.Path)
    CloseYear = ValidInteger(ws.Range("D8").Value2, 1900, 9998, "Kapanýþ yýlý")
    CloseMonth = ValidInteger(ws.Range("D9").Value2, 1, 12, "Kapanýþ ayý")
    ReportYear = ValidInteger(ws.Range("D10").Value2, 1901, CloseYear, "Rapor yýlý")
    OutputPath = AbsPath(Trim$(CStr(ws.Range("D11").Value2)), ThisWorkbook.Path)
    Set Picked = Dict(): Set Warnings = New Collection
    On Error Resume Next
    Set lb = ws.ListBoxes("MRV_Aylar")
    On Error GoTo 0
    If lb Is Nothing Then Fail "Ay seçimi listesi yok. Alt+F8 -> PanelHazirla çalýþtýrýn."
    For i = 1 To 12
        If lb.Selected(i) Then
            If ReportYear = CloseYear And i > CloseMonth Then Fail "Kapanýþtan sonraki ay seçilemez: " & i
            Picked(CStr(i)) = True
        End If
    Next i
    If Picked.Count = 0 Then Fail "En az bir ay seçin."
    LoadSettings
    folder = AbsPath(CStr(Opt("Dosyalar", "maliyet_klasoru")))
    normalized = LCase$(OutputPath & "\")
    If Left$(normalized, Len(folder & "\")) = LCase$(folder & "\") Then Fail "Çýktý klasörü maliyet kaynak klasörünün içinde olamaz."
    If ReportYear <> CloseYear Then Warn "", "", "Seçili yýl bütçe yýlý deðil; bütçe karþýlaþtýrmalarý boþ býrakýlacak."
End Sub

Private Function ValidInteger(ByVal value As Variant, ByVal low As Long, ByVal high As Long, ByVal label As String) As Long
    If IsError(value) Or IsEmpty(value) Or Not IsNumeric(value) Then Fail label & " tam sayý olmalý."
    If CDbl(value) <> Fix(CDbl(value)) Or CDbl(value) < low Or CDbl(value) > high Then Fail label & " sýnýr dýþýnda."
    ValidInteger = CLng(value)
End Function

Public Sub KaynakOnizle()
    Dim ws As Worksheet, folder As String, name As String, period As String, r As Long
    Dim security As Long, errText As String
    If WorkRunning Then Exit Sub
    On Error GoTo Bad
    security = Application.AutomationSecurity: Application.AutomationSecurity = 3
    ReadPanel
    LoadSnapshots
    PaintSources True
Done:
    Application.AutomationSecurity = security
    Exit Sub
Bad:
    errText = Err.Description: MsgBox T(errText), vbExclamation
    Resume Done
End Sub

Public Sub RaporOlustur()
    Dim calc As XlCalculation, events As Boolean, display As Boolean, security As Long, screen As Boolean
    Dim errText As String, names As Object, success As Boolean, ws As Worksheet, ilkSayfa As Object
    If WorkRunning Then Exit Sub
    WorkRunning = True: StopRequested = False
    Set ilkSayfa = ThisWorkbook.ActiveSheet
    calc = Application.Calculation: events = Application.EnableEvents: display = Application.DisplayAlerts
    screen = Application.ScreenUpdating: security = Application.AutomationSecurity
    On Error GoTo Bad
    Application.EnableEvents = False: Application.DisplayAlerts = False
    Application.ScreenUpdating = False: Application.AutomationSecurity = 3
    Application.Calculation = xlCalculationManual
    Set ws = WorkspaceSheet("Kontrol Paneli")
    PanelDurum "Kaynaklar okunuyor…"
    YorumKaydedilmemisKontrol
    ReadPanel
    WorkGate "Girdi kopyalarý hazýrlanýyor"
    ArchiveBegin
    LoadSnapshots
    WorkGate "Ciro kontrolü"
    LoadControl
    WorkGate "Endeks"
    LoadIndices
    Set names = ItemNames()
    If names.Count = 0 Then Fail "Seçilen kapanýþta raporlanabilir gider bulunamadý. Kaynaklarý ve eþleþtirmeleri kontrol edin."
    Call CalculateChecks: HazirlaSurumler: CalculateUnits
    ValidateArchive ArchivePath
    SaveReports
    ws.Range("D36").Value2 = RunPath
    PanelDurum "Tamamlandý. " & Managers(DeptScope()).Count + 1 & " dosya; " & UyariSayisi() & " uyarý."
    success = True
    ArchiveEnd True, ""
    If Not SaveController() Then PanelDurum CStr(ws.Range("B34").Value2) & " Kontrol dosyasýný Ctrl+S ile kaydedin."
Done:
    ' Geri yükleme adýmlarý hata verse bile Excel ayarlarý mutlaka eski hâline döner.
    On Error Resume Next
    If Not success Then ArchiveEnd False, errText
    WorkRunning = False
    Application.StatusBar = False: Application.Calculation = calc: Application.EnableEvents = events
    Application.DisplayAlerts = display: Application.ScreenUpdating = screen: Application.AutomationSecurity = security
    ThisWorkbook.Activate: ilkSayfa.Activate  ' yeni açýlan yardýmcý sayfada býrakmaz
    If success Then
        MsgBox T("Raporlar kaydedildi:" & vbCrLf & RunPath & vbCrLf & vbCrLf & "Uyarý sayýsý: " & UyariSayisi() & ". Kontrol ve Revizyon sayfasýný inceleyin."), vbInformation
    Else
        MsgBox T("Rapor oluþturulamadý:" & vbCrLf & errText), vbExclamation
    End If
    Exit Sub
Bad:
    errText = Err.Description
    ' Resume hata durumunu temizler; GoTo ile çýkýlsaydý Done içindeki ikinci bir hata
    ' yakalanmaz ve hesaplama/ekran ayarlarý kapalý kalabilirdi.
    Resume Failed
Failed:
    On Error Resume Next
    PanelDurum "Hata: " & errText
    GoTo Done
End Sub

' Durum metni birleþtirilmiþ B34:J35 alanýna yazýlýr; uzun mesajlar kesilmesin diye satýr yüksekliði büyütülür.
' Geri bildirim: kullanýcýnýn e-posta programýný açar; hiçbir dosya ya da tutar gönderilmez.
' Kurum ayarý: çalýþma kitabýnýn yanýna geri-bildirim.json: {"adres": "finans@kurum.example"} ya da {"kapali": true}.
Private Function GeriBildirimAyar(ByVal anahtar As String) As String
    GeriBildirimAyar = KurumAyari("geri-bildirim.json", anahtar)
End Function

Private Function KurumAyari(ByVal dosya As String, ByVal anahtar As String) As String
    Dim yol As String, f As Integer, metin As String, re As Object, ms As Object
    If Len(ThisWorkbook.Path) = 0 Then Exit Function
    yol = ThisWorkbook.Path & Application.PathSeparator & dosya
    If Len(Dir$(yol)) = 0 Then Exit Function
    On Error GoTo Son
    f = FreeFile
    Open yol For Input As #f
    metin = Input$(LOF(f), #f)
    Close #f
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = """" & anahtar & """\s*:\s*(""([^""]*)""|true)"
    Set ms = re.Execute(metin)
    If ms.Count > 0 Then
        If ms(0).SubMatches(0) = "true" Then KurumAyari = "true" Else KurumAyari = Trim$(ms(0).SubMatches(1))
    End If
Son:
End Function

Private Function GeriBildirimKapali() As Boolean
    GeriBildirimKapali = (GeriBildirimAyar("kapali") = "true")
End Function

' Makro numarasý paketinkinden ayrý ilerler; indirme sayfasýnda "Makro sürümü" satýrý bu yüzden yazýlýr (kurulum-kiti.yml).
Public Sub YeniSurum()
    Const SAYFA As String = "https://github.com/ysfdurak/butce-sapmasi-rapor-otomasyonu/releases/latest"
    If MsgBox(T("Sizdeki makro sürümü:") & " " & MAKRO_SURUM & vbLf & vbLf & _
              T("Ýndirme sayfasý tarayýcýda açýlacak. Oradaki makro sürümü daha büyükse yeni sürüm var."), _
              vbOKCancel + vbInformation, T("Yeni sürüm var mý?")) <> vbOK Then Exit Sub
    On Error GoTo Olmadi
    ThisWorkbook.FollowHyperlink SAYFA
    Exit Sub
Olmadi:
    MsgBox T("Tarayýcý açýlamadý. Adres:") & " " & SAYFA, vbInformation, T("Yeni sürüm var mý?")
End Sub

Public Sub GeriBildirim()
    Dim adres As String, konu As String, govde As String
    adres = GeriBildirimAyar("adres")
    If Len(adres) = 0 Then
        If Dil() = "en" Then adres = "contact@ysfdurak.com" Else adres = "iletisim@ysfdurak.com"
    End If
    konu = T("Bütçe Sapmasý geri bildirimi")
    govde = T("1. Bir hesapta, eþleþtirmede ya da raporda hata gördünüz mü? Hangi ayda, hangi kalemde?") & vbLf & vbLf & _
            T("2. Eksik bulduðunuz ya da kapanýþ sürecinizle uyuþmayan bir adým var mý?") & vbLf & vbLf & _
            T("3. Ýþinizde kullanýr mýydýnýz, kullanmazsanýz neden?") & vbLf & vbLf & "- Excel makro " & MAKRO_SURUM
    On Error GoTo Olmadi
    ThisWorkbook.FollowHyperlink "mailto:" & adres & "?subject=" & UrlKodla(konu) & "&body=" & UrlKodla(govde)
    Exit Sub
Olmadi:
    MsgBox T("E-posta programý açýlamadý. Adres:") & " " & adres, vbInformation, T("Geri bildirim ver")
End Sub

Private Function UrlKodla(ByVal s As String) As String
    Dim i As Long, b() As Byte, sonuc As String, c As Long
    b = Utf8(s)
    For i = LBound(b) To UBound(b)
        c = b(i)
        If (c >= 48 And c <= 57) Or (c >= 65 And c <= 90) Or (c >= 97 And c <= 122) Or c = 45 Or c = 46 Or c = 95 Then
            sonuc = sonuc & Chr$(c)
        Else
            sonuc = sonuc & "%" & Right$("0" & Hex$(c), 2)
        End If
    Next i
    UrlKodla = sonuc
End Function

Private Function Utf8(ByVal s As String) As Byte()
    Dim st As Object, b() As Byte
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText s
    st.Position = 0: st.Type = 1: st.Position = 3   ' UTF-8 BOM'u atla
    b = st.Read
    st.Close
    Utf8 = b
End Function

Public Sub PanelDurum(ByVal message As String)
    Dim ws As Worksheet, lines As Long
    Set ws = WorkspaceSheet("Kontrol Paneli")
    message = T(message)
    ws.Range("B34").Value2 = message
    ws.Range("B34:J35").WrapText = True
    lines = Len(message) \ 85 + 1
    If lines < 2 Then lines = 2
    If lines > 12 Then lines = 12
    ws.Rows(34).RowHeight = 15 * lines - 15: ws.Rows(35).RowHeight = 15
End Sub
