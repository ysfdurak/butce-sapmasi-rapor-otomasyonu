# Veri modeli sorgularını (powerquery/model/*.pq) gerçek M motoruyla çalıştırır.
# Excel'e kurulan metnin aynısı çalıştırılır (powerpivot/Model_Sorgu.ps1: Butce_Veri gömülü, yalnız gerekli bloklar, Expression.Evaluate).
# Kullanım (Windows, CI): pwsh tools/pqtest/model_calistir.ps1 -Ayar <Ayarlar.xlsx> -Klasor <çıktı klasörü> [-Kapanis 2026-09] [-Mudurluk Depolama]
# Çıktı: <Klasor>/<Tablo>.json (tools/pqtest/model_karsilastir.py okur)
param(
    [Parameter(Mandatory = $true)][string]$Ayar,
    [Parameter(Mandatory = $true)][string]$Klasor,
    [string]$Kapanis = "",
    [string]$Mudurluk = ""
)
. (Join-Path $PSScriptRoot "ortak.ps1")
PQTest-Hazirla
$kok = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$ayarKlasoru = Split-Path -Parent $Ayar
PQTest-Kimlik (@("File.Contents(""$Ayar"")", "Folder.Files(""$ayarKlasoru\maliyet"")", "Folder.Contents(""$ayarKlasoru"")") +
    @(Get-ChildItem $ayarKlasoru -Filter "*.xlsx" | Where-Object { $_.Name -ne (Split-Path -Leaf $Ayar) } |
        ForEach-Object { "File.Contents(""$($_.FullName)"")" }))
New-Item -ItemType Directory -Force $Klasor | Out-Null

$veri = Get-Content -Raw -Encoding UTF8 (Join-Path $kok "powerquery/Butce_Veri.pq")
$veri = PQTest-Degistir $veri "AyarDosyasi" $Ayar
$veri = PQTest-Degistir $veri "KapanisDonemi" $Kapanis
$veri = PQTest-Degistir $veri "MudurlukDosyasi" $Mudurluk

$model = Get-Content -Raw -Encoding UTF8 (Join-Path $kok "powerpivot/model.json") | ConvertFrom-Json
. (Join-Path $kok "powerpivot/Model_Sorgu.ps1")
foreach ($t in $model.tablolar) {
    $sorgu = Get-Content -Raw -Encoding UTF8 (Join-Path $kok $t.sorgu)
    # Excel'e kurulan metnin aynısı (Model_Kur.ps1): yalnız gerekli bloklar, Expression.Evaluate sarmalı.
    $birlesik = Model-Sarili (Model-Ic $veri $sorgu) $(if (Model-Agir $veri $sorgu) { $t.sutunlar } else { $null })
    $ad = "Model_" + ($t.ad -replace '[^A-Za-z]', '_') + "_" + $(if ($Kapanis) { $Kapanis } else { "son" }) + "_" + $Mudurluk
    Write-Host "== $($t.ad)"
    PQTest-Calistir $birlesik $ad (Join-Path $Klasor ($t.ad + ".json"))
}
