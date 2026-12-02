# Veri modeli sorgularını (powerquery/model/*.pq) gerçek M motoruyla çalıştırır.
# Her model sorgusu Excel'de olduğu gibi Butce_Veri sorgusuna başvurur; burada Butce_Veri aynı let ifadesine gömülür.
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
foreach ($t in $model.tablolar) {
    $sorgu = Get-Content -Raw -Encoding UTF8 (Join-Path $kok $t.sorgu)
    $birlesik = "let`r`n    Butce_Veri = " + $veri + ",`r`n    ModelTablosu = " + $sorgu + "`r`nin`r`n    ModelTablosu"
    $ad = "Model_" + ($t.ad -replace '[^A-Za-z]', '_') + "_" + $(if ($Kapanis) { $Kapanis } else { "son" }) + "_" + $Mudurluk
    Write-Host "== $($t.ad)"
    PQTest-Calistir $birlesik $ad (Join-Path $Klasor ($t.ad + ".json"))
}
