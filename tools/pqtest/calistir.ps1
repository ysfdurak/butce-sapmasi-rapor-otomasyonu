# powerquery/Butce_Veri.pq sorgusunu gerçek M motoruyla çalıştırır; sonucu JSON olarak yazar.
# tools/pqtest/karsilastir.py bu çıktıyı Python benzetimiyle (tools/pq_veri.py) karşılaştırır.
# Kullanım (Windows, CI): pwsh tools/pqtest/calistir.ps1 -Ayar <Ayarlar.xlsx tam yolu> -Cikti <sonuc.json> [-Kapanis 2026-09] [-Mudurluk Depolama] [-Hizli]
param(
    [Parameter(Mandatory = $true)][string]$Ayar,
    [Parameter(Mandatory = $true)][string]$Cikti,
    [string]$Kapanis = "",
    [string]$Mudurluk = "",
    [switch]$Hizli,
    [switch]$Ingilizce
)
. (Join-Path $PSScriptRoot "ortak.ps1")
PQTest-Hazirla
$kok = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$klasor = Split-Path -Parent $Ayar
PQTest-Kimlik (@("File.Contents(""$Ayar"")", "Folder.Files(""$klasor\maliyet"")", "Folder.Files(""$klasor\costs"")", "Folder.Contents(""$klasor"")") +
    @(Get-ChildItem $klasor -Filter "*.xlsx" | Where-Object { $_.Name -ne (Split-Path -Leaf $Ayar) } |
        ForEach-Object { "File.Contents(""$($_.FullName)"")" }))

$q = Get-Content -Raw -Encoding UTF8 (Join-Path $kok $(if ($Ingilizce) { "powerquery/Budget_Data.pq" } else { "powerquery/Butce_Veri.pq" }))
$q = PQTest-Degistir $q $(if ($Ingilizce) { "SettingsFile" } else { "AyarDosyasi" }) $Ayar
$q = PQTest-Degistir $q $(if ($Ingilizce) { "ClosingPeriod" } else { "KapanisDonemi" }) $Kapanis
$q = PQTest-Degistir $q $(if ($Ingilizce) { "DivisionFile" } else { "MudurlukDosyasi" }) $Mudurluk
$q = PQTest-DegistirDeger $q $(if ($Ingilizce) { "FastMode" } else { "HizliMod" }) $(if ($Hizli) { "true" } else { "false" })
PQTest-Calistir $q ("Butce_" + $(if ($Kapanis) { $Kapanis } else { "son" }) + "_" + $Mudurluk + $(if ($Hizli) { "_hizli" } else { "" }) + $(if ($Ingilizce) { "_en" } else { "" }) + "_" + (Split-Path -Leaf (Split-Path -Parent $Ayar))) $Cikti
