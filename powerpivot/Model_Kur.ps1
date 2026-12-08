# Bütçe Sapma — Power Pivot veri modeli ve pano kurulumu (Windows, masaüstü Excel 2016+)
#
# Ne yapar: Excel'i arka planda açar ve YENİ bir çalışma kitabına
#   1. 7 model sorgusunu ekler (her biri Butce_Veri'yi içine gömer, Model_Sorgu.ps1) ve Veri Modeline yükler,
#   2. 6 ilişkiyi ve 25 DAX ölçüsünü kurar (tanım: powerpivot/model.json ← tools/model_tanim.py),
#   3. "Pano" sayfasına KPI kartları (KÜPDEĞERİ / CUBEVALUE), iki PivotTable, PivotChart ve dilimleyiciler koyar,
#   4. dosyayı kaydeder. Çıkan dosyada MAKRO YOKTUR; sonraki aylarda yalnız Veri › Tümünü Yenile.
#
# Kullanım (PowerShell, depo klasöründe):
#   powershell -ExecutionPolicy Bypass -File powerpivot\Model_Kur.ps1 -Ayar "C:\Butce\ornek\Ayarlar.xlsx"
# Seçenekler: -Cikti "C:\Butce\Butce_PowerPivot.xlsx"  -Kapanis "2026-09"  -Goster (Excel'i görünür açar)
# Ayrıntı ve elle kurulum: docs/POWER_PIVOT.md
param(
    [Parameter(Mandatory = $true)][string]$Ayar,
    [string]$Cikti = "",
    [string]$Kapanis = "",
    [switch]$Goster
)
$ErrorActionPreference = "Stop"
$kok = Split-Path -Parent $PSScriptRoot
if (-not (Test-Path $Ayar)) { throw "Ayarlar dosyası bulunamadı: $Ayar" }
$Ayar = (Resolve-Path $Ayar).Path
if (-not $Cikti) { $Cikti = Join-Path (Split-Path -Parent $Ayar) "Butce_PowerPivot.xlsx" }
$Cikti = [IO.Path]::GetFullPath($Cikti)
if (Test-Path $Cikti) { throw "Çıktı dosyası zaten var (üzerine yazılmaz): $Cikti" }

$model = Get-Content -Raw -Encoding UTF8 (Join-Path $PSScriptRoot "model.json") | ConvertFrom-Json
. (Join-Path $PSScriptRoot "Model_Sorgu.ps1")

function Oku([string]$goreli) { (Get-Content -Raw -Encoding UTF8 (Join-Path $kok $goreli)) -replace "`r?`n", "`r`n" }
function Degistir([string]$metin, [string]$ad, [string]$deger) {
    $metin -replace ('(?m)^(\s*)' + [regex]::Escape($ad) + ' = "[^"]*"'), ('${1}' + $ad + ' = "' + $deger.Replace('$', '$$') + '"')
}
function Adim([string]$m) { Write-Host ("[{0:HH:mm:ss}] {1}" -f (Get-Date), $m) }

# Excel açılırken, hesaplarken ya da bir eklenti yüklenirken COM çağrısını geri çevirir (0x800AC472 VBA_E_IGNORE,
# 0x80010001 RPC_E_CALL_REJECTED, 0x8001010A RPC_E_SERVERCALL_RETRYLATER). Windows denemesinde (8 Aralık 2026)
# görünür modda ilk satırda ($pano.Name) bu hatayla durdu. Meşgulse bekleyip yeniden dener; başka hatayı hemen atar.
$MESGUL = @(-2146777998, -2147418111, -2147417846)
function Mesgul($hata) {
    $x = $hata
    while ($x) { if ($MESGUL -contains $x.HResult) { return $true }; $x = $x.InnerException }
    return $false
}
function Com([scriptblock]$is, [int]$saniye = 180) {
    $son = (Get-Date).AddSeconds($saniye)
    while ($true) {
        try { return & $is }
        catch {
            if (-not (Mesgul $_.Exception) -or (Get-Date) -gt $son) { throw }
            Start-Sleep -Milliseconds 500
        }
    }
}

$veri = Oku "powerquery/Butce_Veri.pq"
$veri = Degistir $veri "AyarDosyasi" $Ayar
$veri = Degistir $veri "KapanisDonemi" $Kapanis

Adim "Excel açılıyor"
$excel = New-Object -ComObject Excel.Application
Com { $excel.Visible = [bool]$Goster }
Com { $excel.DisplayAlerts = $false }
Com { $excel.ScreenUpdating = [bool]$Goster }
$basarili = $false
try {
    $wb = Com { $excel.Workbooks.Add() }
    while ((Com { $wb.Worksheets.Count }) -gt 1) { Com { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() } }
    $pano = Com { $wb.Worksheets.Item(1) }
    Com { $pano.Name = "Pano" }
    # Kurulum işareti: ağır tablolar (Gider, Adet) bu aralık varken boş yüklenir (Model_Sorgu.ps1). Sonda silinir.
    $isaret = Com { $wb.Worksheets.Add() }
    Com { $isaret.Name = "_Kurulum" }
    Com { $isaret.Range("A1").Value2 = 1 }
    [void](Com { $wb.Names.Add("_Kurulum", "='_Kurulum'!`$A`$1") })

    # ------------------------------------------------------------------ 1. Sorgular ve Veri Modeli
    foreach ($t in $model.tablolar) {
        Adim "Model tablosu: $($t.ad)"
        $ham = Oku $t.sorgu
        $sorgu = Model-Sarili (Model-Ic $veri $ham) $(if (Model-Agir $veri $ham) { $t.sutunlar } else { $null })
        [void](Com { $wb.Queries.Add($t.ad, $sorgu, $t.aciklama) })
        $baglanti = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=`"$($t.ad)`";Extended Properties=`"`""
        [void](Com { $wb.Connections.Add2("Sorgu - $($t.ad)", $t.aciklama, $baglanti, "SELECT * FROM [$($t.ad)]", 2, $true, $false) } 900)
    }
    $vm = $wb.Model
    function ModelTablosu([string]$ad) {
        foreach ($mt in $vm.ModelTables) {
            if ($mt.Name -eq $ad -or $mt.SourceWorkbookConnection.Name -eq "Sorgu - $ad") { return $mt }
        }
        throw "Veri Modelinde tablo yok: $ad"
    }

    # ------------------------------------------------------------------ 2. İlişkiler ve ölçüler
    foreach ($i in $model.iliskiler) {
        Adim "İlişki: $($i.cok.tablo)[$($i.cok.sutun)] → $($i.tek.tablo)[$($i.tek.sutun)]"
        $cok = (ModelTablosu $i.cok.tablo).ModelTableColumns.Item($i.cok.sutun)
        $tek = (ModelTablosu $i.tek.tablo).ModelTableColumns.Item($i.tek.sutun)
        [void](Com { $vm.ModelRelationships.Add($cok, $tek) })
    }
    foreach ($o in $model.olculer) {
        $bicim = switch ($o.bicim) {
            "tutar" { $vm.ModelFormatDecimalNumber($true, 0) }
            "birim" { $vm.ModelFormatDecimalNumber($true, 2) }
            "adet" { $vm.ModelFormatWholeNumber($true) }
            "yuzde" { $vm.ModelFormatPercentageNumber($true, 1) }
            "sayi" { $vm.ModelFormatWholeNumber($false) }
            default { $vm.ModelFormatGeneral }
        }
        Adim "Ölçü: $($o.ad)"
        $tablo = ModelTablosu $o.tablo
        $dax = $o.dax -replace "`r?`n", "`r`n"
        [void](Com { $vm.ModelMeasures.Add($o.ad, $tablo, $dax, $bicim, $o.aciklama) })
    }

    # ------------------------------------------------------------------ 3. Pano
    Adim "Pano: PivotTable'lar"
    $kaynak = $wb.Connections.Item("ThisWorkbookDataModel")
    $pano.Range("A1").Value2 = "Bütçe Sapması — Power Pivot panosu"
    $pano.Range("A1").Font.Size = 16
    $pano.Range("A1").Font.Bold = $true
    $pano.Range("A2").Value2 = "Kapsam: kapanış yılının kapanmış ayları. Dilimleyicilerle ay, müdürlük, bölüm ve gider grubu seçin. Yeni kapanışta: Veri › Tümünü Yenile."

    function Pivot([string]$hucre, [string]$ad, [string[]]$satirlar, [string[]]$olculer) {
        $pc = $wb.PivotCaches().Create(2, $kaynak, 6)
        $pt = $pc.CreatePivotTable($pano.Range($hucre), $ad)
        foreach ($f in @("[Takvim].[Dönem]", "[Takvim].[Ay Durumu]")) {
            $pt.CubeFields.Item($f).Orientation = 3
        }
        $pt.PivotFields("[Takvim].[Dönem].[Dönem]").CurrentPageName = "[Takvim].[Dönem].&[Bu yıl]"
        $pt.PivotFields("[Takvim].[Ay Durumu].[Ay Durumu]").CurrentPageName = "[Takvim].[Ay Durumu].&[Kapandı]"
        foreach ($s in $satirlar) { $pt.CubeFields.Item($s).Orientation = 1 }
        foreach ($o in $olculer) { $pt.CubeFields.Item("[Measures].[$o]").Orientation = 4 }
        return $pt
    }
    $ptBolum = Pivot "A14" "PanoBolum" @("[Bölüm].[Müdürlük]", "[Bölüm].[Bölüm]") @(
        "Gerçekleşen", "Bütçe", "Sapma", "Sapma %", "Yön", "Önemli Sapma Sayısı", "Önceki Yıl Gerçekleşen", "Yıllık Değişim %")
    $ptAy = Pivot "L14" "PanoAy" @("[Takvim].[Ay Sıralı]") @("Gerçekleşen", "Bütçe")

    Adim "Pano: grafik"
    $sekil = $pano.Shapes.AddChart2(-1, 51, $pano.Range("O14").Left, $pano.Range("O14").Top, 480, 260)  # 51 = kümelenmiş sütun
    $sekil.Chart.SetSourceData($ptAy.TableRange1)
    $sekil.Chart.HasTitle = $true
    $sekil.Chart.ChartTitle.Text = "Aylık gerçekleşen ve bütçe"

    Adim "Pano: dilimleyiciler"
    $dilimler = @(
        @("[Takvim].[Ay Sıralı]", "Dilim_Ay", "Ay", "[Takvim].[Ay Sıralı].[Ay Sıralı]"),
        @("[Bölüm].[Müdürlük]", "Dilim_Mudurluk", "Müdürlük", "[Bölüm].[Müdürlük].[Müdürlük]"),
        @("[Bölüm].[Bölüm]", "Dilim_Bolum", "Bölüm", "[Bölüm].[Bölüm].[Bölüm]"),
        @("[Kalem].[Gider Grubu]", "Dilim_Grup", "Gider grubu", "[Kalem].[Gider Grubu].[Gider Grubu]")
    )
    $sol = $pano.Range("A3").Left
    foreach ($d in $dilimler) {
        $sc = $wb.SlicerCaches.Add2($ptBolum, $d[0], $d[1])
        $sc.PivotTables.AddPivotTable($ptAy)
        [void]$sc.Slicers.Add($pano, $d[3], $d[1], $d[2], $pano.Range("A3").Top, $sol, 170, 120)
        $sol += 180
    }

    Adim "Pano: KPI kartları (KÜPDEĞERİ)"
    $kartlar = @(
        @("Gerçekleşen", "#,##0"), @("Bütçe", "#,##0"), @("Sapma", "#,##0;[Red]-#,##0"), @("Sapma %", "0.0%"),
        @("Yıl Sonu Tahmini", "#,##0"), @("Önemli Sapma Sayısı", "0"))
    $kapsam = '"[Takvim].[Dönem].&[Bu yıl]","[Takvim].[Ay Durumu].&[Kapandı]",Dilim_Ay,Dilim_Mudurluk,Dilim_Bolum,Dilim_Grup'
    for ($k = 0; $k -lt $kartlar.Count; $k++) {
        $baslik = $pano.Cells.Item(11, 1 + 2 * $k)
        $deger = $pano.Cells.Item(12, 1 + 2 * $k)
        $baslik.Value2 = $kartlar[$k][0]
        $baslik.Font.Bold = $true
        $deger.Formula = "=CUBEVALUE(""ThisWorkbookDataModel"",""[Measures].[$($kartlar[$k][0])]"",$kapsam)"
        $deger.NumberFormat = $kartlar[$k][1]
        $deger.Font.Size = 14
    }
    $pano.Columns.Item("A:Z").ColumnWidth = 13

    Adim "Kurulum işareti kaldırılıyor"
    Com { $wb.Names.Item("_Kurulum").Delete() }
    Com { $excel.DisplayAlerts = $false }
    Com { $isaret.Delete() }
    Com { $pano.Activate() }

    Adim "Kaydediliyor: $Cikti"
    Com { $wb.SaveAs($Cikti, 51) }
    $wb.Close($false)
    Adim "Tamam. Dosya açılıyor: Veri › Tümünü Yenile'ye basın (1–2 dakika); sonra Pano'da kartlar, tablo ve grafik dolar. Beklenen değerler: docs/MODEL_BEKLENEN.md"
    $basarili = $true
}
catch {
    Write-Host "HATA: $($_.Exception.Message)" -ForegroundColor Red
    Write-Host "Adım: $($_.InvocationInfo.Line.Trim())" -ForegroundColor Red
    Write-Host "Elle kurulum için docs/POWER_PIVOT.md › Elle kurulum bölümüne bakın." -ForegroundColor Yellow
    if ($wb) { try { $wb.Close($false) } catch {} }
    exit 1
}
finally {
    try { Com { $excel.Quit() } 30 } catch { Write-Host "Excel kapatılamadı; görev çubuğundan kapatın." -ForegroundColor Yellow }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect()
}
# Veri, Excel'in kendi "Tümünü Yenile"siyle yüklenir (betik üzerinden yükleme Excel'de dakikalarca sürüyor; Model_Sorgu.ps1).
if ($basarili) { Start-Process $Cikti }
