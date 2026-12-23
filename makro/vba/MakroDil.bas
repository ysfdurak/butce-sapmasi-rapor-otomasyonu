Attribute VB_Name = "MakroDil"
Option Explicit

' Dil: Türkçe (varsayılan) ya da İngilizce. Panelde "English / Türkçe" düğmesi seçer; seçim kontrol dosyasında
' gizli MRV_Dil adıyla saklanır.
'
' Türkçede hiçbir şey değişmez: T() metni olduğu gibi döndürür, raporlar çevrilmez.
' İngilizcede:
'   - iletiler, düğmeler, dosya pencereleri ve durum çubuğu T() ile çevrilir;
'   - raporlar önce her zaman Türkçe yazılır (makronun kendi kontrolleri Türkçe adlarla çalışır), kaydetmeden hemen
'     önce RaporuCevir sayfa adlarını ve sözlükteki etiketleri çevirir. Sayfa adını Excel değiştirdiği için formüller,
'     grafikler ve tanımlı adlar kendiliğinden yeni adı izler. Kaynak adları (bölüm, gider) ve açıklamalar çevrilmez.
'   - İngilizce rapor okunurken (açıklama birleştirme) RaporuTurkceAc bellekte Türkçe adlara döndürür.
' Python sürümüyle aynı işaret kullanılır (_Rapor Kimliği!J1 = "dil=en"); iki sürümün İngilizce raporları birbirine okunur.
' Panel sayfaları (Kontrol Paneli, Çalışma Merkezi, Yorum İnceleme...) da çevrilir: kod Türkçe yazar, EkraniCevir ekrana
' gelmeden çevirir; metniyle okunan hücreler Ayni() ile iki dilde de tanınır. Dil değişince var olan sayfalar da döner.
' Ayar dosyası ve kaynaklar iki dilde okunur: AyarTr, AyarSayfasi, Etiket (liste: python/ayar_dili.py).
' Yalnız gizli kayıt sayfaları (Yorum Kaydı, Yorum Günlüğü) ve _Rapor Kimliği Türkçe kalır; kullanıcı görmez.
' Sözlük: MakroDilSozluk (python tools/vba_araclari.py uret ile makro/dil/arayuz_en.tsv ve python/rapor_dili.py'den üretilir).

Private Ileri As Object, Geri As Object, SayfaAd As Object, SayfaGeri As Object, AyarSoz As Object, AyarGeri As Object, Hazir As Boolean
Private ReAy As Object, ReTirnak As Object, BellekIleri As Object, BellekGeri As Object
Private PanelModu As Boolean
Private Const Isaret As String = "dil=en"
Private Const KonumOnek As String = "Ayardaki konum bu sayfada tutmadı; konum otomatik bulundu ("
Private Const KonumSon As String = "Kaynak düzeni değiştiyse Ayarlar'ı güncelleyin veya konum satırlarını silin."
Private Const KimlikSayfasi As String = "_Rapor Kimliği"

Public Function Dil() As String
    Dim v As String
    On Error Resume Next
    v = ThisWorkbook.Names("MRV_Dil").RefersTo
    On Error GoTo 0
    If InStr(v, "en") > 0 Then Dil = "en" Else Dil = "tr"
End Function

Public Sub DilDegistir()
    Dim yeni As String, sayfa As Object
    If WorkRunning Then Exit Sub
    Set sayfa = ThisWorkbook.ActiveSheet  ' PanelHazirla Çalışma Merkezi'ne geçiyordu; dil değiştiren bulunduğu sayfada kalır
    If Dil() = "en" Then yeni = "tr" Else yeni = "en"
    On Error Resume Next
    ThisWorkbook.Names("MRV_Dil").Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:="MRV_Dil", RefersTo:="=""" & yeni & """", Visible:=False
    OrnekDiliniDegistir yeni
    PanelHazirla
    sayfa.Activate
    MsgBox T("Dil değiştirildi. İletiler, düğmeler, panel sayfaları ve raporlar bu dilde olur. Seçimi saklamak için kontrol dosyasını Ctrl+S ile kaydedin."), vbInformation
End Sub

' Panelde hâlâ paketle gelen örnek seçiliyse o dilin örneğine geçilir; kullanıcının kendi ayar dosyasına dokunulmaz.
Private Sub OrnekDiliniDegistir(ByVal yeni As String)
    Dim hucre As Range, yol As String, kok As String, hedef As String
    Set hucre = WorkspaceSheet("Kontrol Paneli").Range("D7")
    kok = ThisWorkbook.Path & "\"
    yol = LCase$(AbsPath(CStr(hucre.Value2), ThisWorkbook.Path))
    If yeni = "en" And yol = LCase$(kok & "ornek\Ayarlar.xlsx") Then hedef = "ornek_en\Settings.xlsx"
    If yeni = "tr" And yol = LCase$(kok & "ornek_en\Settings.xlsx") Then hedef = "ornek\Ayarlar.xlsx"
    If hedef = "" Then Exit Sub
    If Len(Dir$(kok & hedef)) > 0 Then hucre.Value2 = hedef
End Sub

' Var olan panel sayfalarının adını ve etiketlerini seçili dile getirir (PanelHazirla her çalıştığında).
Public Sub PanelDiliniUygula()
    Dim ws As Worksheet, ad As String
    Hazirla
    For Each ws In ThisWorkbook.Worksheets
        ad = SayfaAdi(ws.Name, Dil() = "en")
        If ws.Visible <> xlSheetVeryHidden Then
            If ws.Name <> ad Then ws.Name = ad
            If ad = SayfaAdi("Yorum İnceleme", Dil() = "en") Then EkraniCevir ws, "A:E,H:M" Else EkraniCevir ws
        End If
    Next ws
End Sub

' Panel sayfasının etiketlerini seçili dile çevirir (alanlar: çevrilecek sütunlar; boşsa hepsi). Yollar, sayılar ve
' bölüm/gider adları sözlükte olmadığı için olduğu gibi kalır.
Public Sub EkraniCevir(ByVal ws As Worksheet, Optional ByVal alanlar As String = "")
    Dim alan As Range, d As Object, parca As Variant, bolge As Range
    Hazirla
    If Dil() = "en" Then Set d = Ileri Else Set d = Geri
    If alanlar = "" Then alanlar = "A:XFD"
    For Each parca In Split(alanlar, ",")
        Set bolge = Application.Intersect(ws.UsedRange, ws.Columns(CStr(parca)))
        Set alan = Nothing
        If Not bolge Is Nothing Then
            If bolge.Cells.CountLarge = 1 Then
                If VarType(bolge.Value2) = vbString And Not bolge.HasFormula Then Set alan = bolge
            Else
                On Error Resume Next
                Set alan = bolge.SpecialCells(xlCellTypeConstants, xlTextValues)
                On Error GoTo 0
            End If
        End If
        If Not alan Is Nothing Then PanelModu = True: AlaniCevir alan, False, d: PanelModu = False
    Next parca
End Sub

Public Function SayfaAdi(ByVal ad As String, ByVal ingilizce As Boolean) As String
    Hazirla
    SayfaAdi = ad
    If ingilizce Then
        If SayfaAd.Exists(ad) Then SayfaAdi = SayfaAd(ad)
    ElseIf SayfaGeri.Exists(ad) Then
        SayfaAdi = SayfaGeri(ad)
    End If
End Function

' Hücredeki durum metni verilen Türkçe metin ya da onun İngilizcesi mi?
Public Function Ayni(ByVal deger As Variant, ByVal turkce As String) As Boolean
    If IsError(deger) Then Exit Function
    Hazirla
    Ayni = (CStr(deger) = turkce)
    If Not Ayni And Ileri.Exists(turkce) Then Ayni = (CStr(deger) = Ileri(turkce))
End Function

Public Function EvetMi(ByVal deger As Variant) As Boolean
    EvetMi = (K(deger) = "evet" Or K(deger) = "yes")
End Function

' "aylar:01,02" ya da "months:01,02" > "01,02"
Public Function AyListesi(ByVal deger As Variant) As String
    AyListesi = Replace(Replace(CStr(deger), "aylar:", ""), "months:", "")
End Function

' Oluşturulan dosya ve klasör adı (Türkçe harfsiz); İngilizcede python/rapor sürümüyle aynı adlar.
Public Function DosyaAdi(ByVal ad As String) As String
    DosyaAdi = ad
    If Dil() <> "en" Then Exit Function
    Select Case ad
        Case "Raporlar": DosyaAdi = "Reports"
        Case "_HAZIRLANIYOR": DosyaAdi = "_IN_PROGRESS"
        Case "Direktorluk_Genel": DosyaAdi = "Directorate_General"
        Case "Mudurluk": DosyaAdi = "Division"
        Case "Aylar": DosyaAdi = "Months"
        Case "Aciklamali": DosyaAdi = "Explained"
        Case "Calisma_Arsivi": DosyaAdi = "Run_Archive"
        Case "Ayar_Yedekleri": DosyaAdi = "Settings_Backups"
        Case "Duzen": DosyaAdi = "Layout"
    End Select
End Function

' Ayar dosyasındaki İngilizce ad > Türkçe karşılığı (tur: sayfa, alan, kod, secenek). Sözlükte yoksa olduğu gibi döner.
Public Function AyarTr(ByVal tur As String, ByVal deger As Variant) As String
    If IsError(deger) Then Exit Function
    Hazirla
    AyarTr = CStr(deger)
    If AyarSoz.Exists(tur & "|" & K(deger)) Then AyarTr = AyarSoz(tur & "|" & K(deger))
End Function

' İletide gösterilecek alan/kod adı: "Maliyet|gider_sutunu" > İngilizcede "Cost|cost_name_column".
Public Function AyarYaz(ByVal ad As String) As String
    Dim parcalar As Variant, i As Long
    AyarYaz = ad
    If Dil() <> "en" Then Exit Function
    Hazirla
    parcalar = Split(ad, "|")
    For i = 0 To UBound(parcalar)
        If AyarGeri.Exists(CStr(parcalar(i))) Then parcalar(i) = AyarGeri(CStr(parcalar(i)))
    Next i
    AyarYaz = Join(parcalar, "|")
End Function

Public Function AyarSayfasi(ByVal wb As Workbook, ByVal ad As String, Optional ByVal zorunlu As Boolean = True) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If ws.Name = ad Or AyarTr("sayfa", ws.Name) = ad Then Set AyarSayfasi = ws: Exit Function
    Next ws
    If zorunlu Then Fail "Ayar dosyasında sayfa yok: " & ad
End Function

Public Function AyarKitabiIngilizce(ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If AyarTr("sayfa", ws.Name) = "Bölüm Eşleştirme" And ws.Name <> "Bölüm Eşleştirme" Then AyarKitabiIngilizce = True: Exit Function
    Next ws
End Function

' Kaynak dosyadaki başlık yazısının karşılaştırma anahtarı: "Budget" ve "Bütçe" > "butce".
Public Function Etiket(ByVal deger As Variant) As String
    Etiket = K(deger)
    If Len(Etiket) = 0 Then Exit Function
    Hazirla
    If AyarSoz.Exists("etiket|" & Etiket) Then Etiket = AyarSoz("etiket|" & Etiket)
End Function

Private Sub Hazirla()
    Dim k As Variant
    If Hazir Then Exit Sub
    Set Ileri = CreateObject("Scripting.Dictionary"): Ileri.CompareMode = vbBinaryCompare
    Set SayfaAd = CreateObject("Scripting.Dictionary"): SayfaAd.CompareMode = vbBinaryCompare
    Set Geri = CreateObject("Scripting.Dictionary"): Geri.CompareMode = vbBinaryCompare
    Set SayfaGeri = CreateObject("Scripting.Dictionary"): SayfaGeri.CompareMode = vbBinaryCompare
    Set AyarSoz = CreateObject("Scripting.Dictionary"): AyarSoz.CompareMode = vbBinaryCompare
    Set AyarGeri = CreateObject("Scripting.Dictionary"): AyarGeri.CompareMode = vbBinaryCompare
    SozlukDoldur Ileri, SayfaAd
    AyarSozlugu AyarSoz, AyarGeri
    Geri("Index") = "Endeks"  ' İndeks de Index'e çevrilir; dönüşte panelin kullandığı ad gelsin
    For Each k In Ileri.Keys
        If Not Geri.Exists(Ileri(k)) Then Geri.Add Ileri(k), k
    Next k
    For Each k In SayfaAd.Keys
        SayfaGeri(SayfaAd(k)) = k
    Next k
    Hazir = True
End Sub

' Ekranda gösterilecek metni seçili dile çevirir. Türkçede ya da karşılığı yoksa olduğu gibi döner.
Public Function T(ByVal s As String) As String
    If Dil() <> "en" Then T = s: Exit Function
    Hazirla
    T = Cevir(s, Ileri, 0)
End Function

Private Function AyDeseni() As String
    Const Aylar As String = "Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık|Oca|Şub|Mar|Nis|May|Haz|Tem|Ağu|Eyl|Eki|Kas|Ara"
    Const IngAylar As String = "January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec"
    AyDeseni = "((?:" & Aylar & "|" & IngAylar & ")(?:, (?:" & Aylar & "|" & IngAylar & "))*)|(\d{4}-\d{2}(?:-\d{2})?|[-+]?\d(?:[\d.,]*\d)?)"
End Function

' Sayı ({n}) ve ay ya da ay listesi ({m}) yer tutuculu şablon. Eşleşme yoksa boş döner.
Private Function Sablon(ByVal s As String, ByVal d As Object) As String
    Dim re As Object, ms As Object, m As Object, anahtar As String, son As Long, aylar As Collection, sayilar As Collection
    Dim sonuc As String, i As Long, parca As Variant, ay As String
    If ReAy Is Nothing Then Set ReAy = CreateObject("VBScript.RegExp"): ReAy.Global = True: ReAy.Pattern = AyDeseni()
    Set re = ReAy
    Set ms = re.Execute(s)
    If ms.Count = 0 Then Exit Function
    Set aylar = New Collection: Set sayilar = New Collection
    son = 1
    For Each m In ms
        anahtar = anahtar & Mid$(s, son, m.FirstIndex + 1 - son)
        If Len(m.SubMatches(0)) > 0 Then
            ay = ""
            For Each parca In Split(m.SubMatches(0), ", ")
                If ay <> "" Then ay = ay & ", "
                If d.Exists(CStr(parca)) Then ay = ay & d(CStr(parca)) Else ay = ay & CStr(parca)
            Next parca
            aylar.Add ay: anahtar = anahtar & "{m}"
        Else
            sayilar.Add m.Value: anahtar = anahtar & "{n}"
        End If
        son = m.FirstIndex + m.Length + 1
    Next m
    anahtar = anahtar & Mid$(s, son)
    If Not d.Exists(anahtar) Then Exit Function
    sonuc = d(anahtar)
    For i = 1 To aylar.Count
        sonuc = Replace(sonuc, "{m}", aylar(i), 1, 1)
    Next i
    For i = 1 To sayilar.Count
        sonuc = Replace(sonuc, "{n}", sayilar(i), 1, 1)
    Next i
    Sablon = sonuc
End Function

' Sıra: birebir > satırlar > şablon > sondaki nokta/iki nokta > " · " " | " " / " parçaları > cümleler > "a: b".
' Dosya adı, yol ve hata ayrıntısı sözlükte olmadığı için olduğu gibi kalır ("Yedek: C:\…" > "Backup: C:\…").
Private Function Cevir(ByVal s As String, ByVal d As Object, ByVal derinlik As Long) As String
    Dim parcalar As Variant, i As Long, sonuc As String, bulunan As String, ayrac As Variant, p As Long, ic As String
    Cevir = s
    If Len(Trim$(s)) = 0 Or derinlik > 4 Then Exit Function
    If d.Exists(s) Then Cevir = d(s): Exit Function
    If d Is Ileri And Left$(s, 6) = "aylar:" Then Cevir = "months:" & Mid$(s, 7): Exit Function
    If d Is Geri And Left$(s, 7) = "months:" Then Cevir = "aylar:" & Mid$(s, 8): Exit Function
    If InStr(s, vbLf) > 0 Then
        parcalar = Split(Replace(s, vbCr, ""), vbLf)
        For i = 0 To UBound(parcalar)
            parcalar(i) = Cevir(CStr(parcalar(i)), d, derinlik + 1)
        Next i
        sonuc = Join(parcalar, vbLf)
        If InStr(s, vbCrLf) > 0 Then sonuc = Replace(sonuc, vbLf, vbCrLf)
        Cevir = sonuc: Exit Function
    End If
    bulunan = Sablon(s, d)
    If bulunan <> "" Then Cevir = bulunan: Exit Function
    ' "Mal Kabul toplamı" gibi ad + toplam satırları: ad veri olduğu için yalnız ek çevrilir (iki yönde)
    ' Panelde bu kural kapalı: orada "Goods Receipt total" bir kontrol bölümünün adıdır (veri).
    If Not PanelModu And d Is Ileri And Len(s) > 8 And Right$(s, 8) = " toplamı" Then Cevir = Cevir(Left$(s, Len(s) - 8), d, derinlik + 1) & " total": Exit Function
    If Not PanelModu And d Is Geri And Len(s) > 6 And Right$(s, 6) = " total" Then Cevir = Cevir(Left$(s, Len(s) - 6), d, derinlik + 1) & " toplamı": Exit Function
    ' Birim Maliyet başlığı: gösterge adı kaynaktan gelir, yalnız ön ek ve bilinen ad çevrilir
    If d Is Ileri And Len(s) > 13 And Left$(s, 13) = "Seçili dönem " Then Cevir = "Selected period " & Cevir(Mid$(s, 14), d, derinlik + 1): Exit Function
    ' Sayfa adı ve konum listesi taşıyan uyarı: yalnız başı ve sonu çevrilir
    If d Is Ileri And Left$(s, Len(KonumOnek)) = KonumOnek Then
        Cevir = d(KonumOnek) & Replace(Mid$(s, Len(KonumOnek) + 1), KonumSon, d(KonumSon)): Exit Function
    End If
    ' "Önek: ileti" biçiminde önek sözlükteyse önce buradan bölünür. Aksi hâlde ". " bölmesi önek ile iletiyi
    ' karıştırıyor, sondaki nokta kesilince iç cümle sözlükle eşleşmiyordu (7 Aralık 2026: 78 hata iletisi Türkçe kaldı).
    p = InStr(s, ": ")
    If p > 1 Then
        If d.Exists(Left$(s, p - 1)) Then Cevir = d(Left$(s, p - 1)) & ": " & Cevir(Mid$(s, p + 2), d, derinlik + 1): Exit Function
    End If
    If Right$(s, 1) = "." Or Right$(s, 1) = ":" Then
        ic = Cevir(Left$(s, Len(s) - 1), d, derinlik + 1)
        If ic <> Left$(s, Len(s) - 1) Then Cevir = ic & Right$(s, 1): Exit Function
    End If
    For Each ayrac In Array(" " & ChrW(183) & " ", " | ", " / ")
        If InStr(s, ayrac) > 0 Then
            parcalar = Split(s, ayrac)
            For i = 0 To UBound(parcalar)
                parcalar(i) = Cevir(CStr(parcalar(i)), d, derinlik + 1)
            Next i
            Cevir = Join(parcalar, ayrac): Exit Function
        End If
    Next ayrac
    If InStr(s, ". ") > 0 Then
        parcalar = Split(s, ". ")
        For i = 0 To UBound(parcalar)
            If i < UBound(parcalar) Then
                parcalar(i) = Cevir(CStr(parcalar(i)) & ".", d, derinlik + 1)
            Else
                parcalar(i) = Cevir(CStr(parcalar(i)), d, derinlik + 1)
            End If
        Next i
        sonuc = parcalar(0)
        For i = 1 To UBound(parcalar)
            If Right$(sonuc, 1) = "." Then sonuc = sonuc & " " & parcalar(i) Else sonuc = sonuc & ". " & parcalar(i)
        Next i
        Cevir = sonuc: Exit Function
    End If
    p = InStr(s, ": ")
    If p > 1 Then Cevir = Cevir(Left$(s, p - 1), d, derinlik + 1) & ": " & Cevir(Mid$(s, p + 2), d, derinlik + 1)
End Function

' Aynı metin raporda binlerce kez geçer (bölüm ve gider adları); sonuç bir kez hesaplanıp saklanır.
' 23 Aralık 2026 Windows denemesi: İngilizce beş rapor 192 sn sürüyordu (Türkçesi yarım dakika kadar).
Private Function CevirBir(ByVal s As String, ByVal d As Object) As String
    Dim bellek As Object
    If PanelModu Then CevirBir = Cevir(s, d, 0): Exit Function
    If BellekIleri Is Nothing Then Set BellekIleri = CreateObject("Scripting.Dictionary"): Set BellekGeri = CreateObject("Scripting.Dictionary")
    If d Is Ileri Then Set bellek = BellekIleri Else Set bellek = BellekGeri
    If Not bellek.Exists(s) Then bellek.Add s, Cevir(s, d, 0)
    CevirBir = bellek(s)
End Function

' Formüldeki "…" sabit metinlerini çevirir (ör. IF(E6>0,"Aleyhte","Lehte")).
Private Function FormulMetni(ByVal f As String, ByVal d As Object) As String
    Dim re As Object, ms As Object, m As Object, son As Long, sonuc As String, ic As String
    If ReTirnak Is Nothing Then Set ReTirnak = CreateObject("VBScript.RegExp"): ReTirnak.Global = True: ReTirnak.Pattern = """(?:[^""]|"""")*"""
    Set re = ReTirnak
    Set ms = re.Execute(f)
    son = 1
    For Each m In ms
        sonuc = sonuc & Mid$(f, son, m.FirstIndex + 1 - son)
        ic = Replace(Mid$(m.Value, 2, m.Length - 2), """""", """")
        If d.Exists(ic) Then ic = d(ic)
        sonuc = sonuc & """" & Replace(ic, """", """""") & """"
        son = m.FirstIndex + m.Length + 1
    Next m
    FormulMetni = sonuc & Mid$(f, son)
End Function

Public Function RaporDili(ByVal wb As Workbook) As String
    RaporDili = "tr"
    On Error Resume Next
    If CStr(wb.Worksheets(KimlikSayfasi).Range("J1").Value2) = Isaret Then RaporDili = "en"
End Function

' "January 2026" yazılınca Excel tarihe çeviriyor, Pano'da aylar "Oca.26" görünüyordu (23 Aralık 2026 Windows denemesi).
Private Function MetinOlarak(ByVal s As String) As String
    MetinOlarak = s
    ' IsDate Windows diline bakar (Türkçe Windows "January 2026"yı tanımaz, hücre yine tarihe döner); biçime bakılır
    If s Like "[A-Z]* ####" Or IsDate(s) Then MetinOlarak = "'" & s
End Function

' Hücre alanlarını dizi olarak okur; yalnız değişen hücreyi yazar (yüz binlerce formülde hücre hücre okumak yavaştı).
Private Sub AlaniCevir(ByVal alan As Range, ByVal formul As Boolean, ByVal d As Object)
    Dim bolge As Range, v As Variant, r As Long, c As Long, eski As String, yeni As String
    For Each bolge In alan.Areas
        If formul Then v = bolge.Formula Else v = bolge.Value2
        If bolge.Cells.CountLarge = 1 Then
            eski = CStr(v)
            If formul Then
                If InStr(eski, """") > 0 Then yeni = FormulMetni(eski, d) Else yeni = eski
                If yeni <> eski Then bolge.Formula = yeni
            Else
                yeni = CevirBir(eski, d)
                If yeni <> eski Then bolge.Value2 = MetinOlarak(yeni)
            End If
        Else
            For r = 1 To UBound(v, 1)
                For c = 1 To UBound(v, 2)
                    eski = CStr(v(r, c))
                    If formul Then
                        If InStr(eski, """") > 0 Then
                            yeni = FormulMetni(eski, d)
                            If yeni <> eski Then bolge.Cells(r, c).Formula = yeni
                        End If
                    ElseIf Len(eski) > 0 Then
                        yeni = CevirBir(eski, d)
                        If yeni <> eski Then bolge.Cells(r, c).Value2 = MetinOlarak(yeni)
                    End If
                Next c
            Next r
        End If
    Next bolge
End Sub

' Türkçe yazılmış raporu İngilizceye çevirir (kaydetmeden önce). Türkçe seçiliyse bir şey yapmaz.
Public Sub RaporuCevir(ByVal wb As Workbook)
    Dim ws As Worksheet, alan As Range, co As ChartObject, c As Range
    If RaporDili(wb) = "en" Then Exit Sub
    Hazirla
    For Each ws In wb.Worksheets
        If SayfaAd.Exists(ws.Name) Then ws.Name = SayfaAd(ws.Name)
    Next ws
    For Each ws In wb.Worksheets
        If ws.Name <> KimlikSayfasi Then
            Set alan = Nothing
            On Error Resume Next
            Set alan = ws.UsedRange.SpecialCells(xlCellTypeConstants, xlTextValues)
            On Error GoTo 0
            If Not alan Is Nothing Then AlaniCevir alan, False, Ileri
            Set alan = Nothing
            On Error Resume Next
            Set alan = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
            On Error GoTo 0
            If Not alan Is Nothing Then AlaniCevir alan, True, Ileri
            For Each co In ws.ChartObjects
                If co.Chart.HasTitle Then co.Chart.ChartTitle.Text = Cevir(co.Chart.ChartTitle.Text, Ileri, 0)
            Next co
            Set alan = Nothing
            On Error Resume Next
            Set alan = ws.UsedRange.SpecialCells(xlCellTypeAllValidation)
            On Error GoTo 0
            If Not alan Is Nothing Then
                On Error Resume Next
                For Each c In alan.Cells
                    c.Validation.InputMessage = Cevir(c.Validation.InputMessage, Ileri, 0)
                    c.Validation.ErrorMessage = Cevir(c.Validation.ErrorMessage, Ileri, 0)
                    c.Validation.ErrorTitle = Cevir(c.Validation.ErrorTitle, Ileri, 0)
                Next c
                On Error GoTo 0
            End If
        End If
    Next ws
    wb.Worksheets(KimlikSayfasi).Range("J1").Value2 = Isaret
End Sub

' İngilizce raporu okumak için bellekte Türkçe adlara döndürür (dosya kaydedilmez). Türkçe raporda bir şey yapmaz.
' Okuyan kodun aradığı yerler: sayfa adları ve Giderler sayfasının 4.-5. satır başlıkları.
Public Sub RaporuTurkceAc(ByVal wb As Workbook)
    Dim ws As Worksheet, alan As Range
    If RaporDili(wb) <> "en" Then Exit Sub
    Hazirla
    For Each ws In wb.Worksheets
        If SayfaGeri.Exists(ws.Name) Then ws.Name = SayfaGeri(ws.Name)
    Next ws
    Set alan = Nothing
    On Error Resume Next
    Set alan = wb.Worksheets("Giderler").Range("A4:XFD5").SpecialCells(xlCellTypeConstants, xlTextValues)
    On Error GoTo 0
    If Not alan Is Nothing Then AlaniCevir alan, False, Geri
    wb.Worksheets(KimlikSayfasi).Range("J1").Value2 = Empty
End Sub
