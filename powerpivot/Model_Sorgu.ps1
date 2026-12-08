# Veri modeli sorgularının Excel'e kurulan metnini üretir. Model_Kur.ps1 ve CI (tools/pqtest/model_calistir.ps1)
# aynı işlevleri kullanır; böylece CI tam olarak kurulan sorguyu gerçek M motorunda dener.
#
# Neden böyle (Windows denemesi, 8 Aralık 2026): Model tabloları ayrı bir Butce_Veri sorgusuna başvurunca
#   1) her tablo Butce_Veri'nin 22 bloğunun hepsini yeniden hesaplıyordu (7 tablo = en az 7 tam okuma), ve
#   2) Excel'in gizlilik denetimi (Formula.Firewall) sorguyu kaynaklara göre bölümlere ayırıp ara belleği
#      kullanamıyordu: yalnız Gider tablosu 13 dakikada bitmedi.
# Düzeltme: her tablo Butce_Veri'yi kendi içine gömer ve yalnız ihtiyaç duyduğu blokları hesaplar (M tembel
# değerlendirilir; kullanılmayan blok hesaplanmaz); metin Expression.Evaluate ile çalıştırılır (Excel menüsünden
# yüklenince Gider tablosu 45 sn'de 26.208 satır geldi). Sorgu metni çalışma kitabının içindedir; depodaki .pq
# dosyalarına sonradan ihtiyaç yoktur.
#
# Kurulumda tablolar boş kurulur: betik (COM) üzerinden başlatılan her Power Query yüklemesi Excel'de dakikalarca
# bekledi ("OLE eylemi bekleniyor"; ağır Gider de hafif Bölüm de), aynı sorgular menüden ve Veri › Tümünü Yenile
# ile hızlı çalıştı (Gider 45 sn). Model_Kur.ps1 tabloları önce Model-BosTablo ile kurar, ilişki/ölçü/Pano bitince
# sorgu metinlerini gerçeğiyle değiştirir (metin değişikliği yükleme başlatmaz); veri ilk "Tümünü Yenile" ile gelir.
# (Sorgu içinde Excel.CurrentWorkbook ile "kurulum mu?" denetimi Excel'in gizlilik denetimine takıldı.)

function Model-Bloklari([string]$Veri, [string]$Sorgu) {
    # Model sorgusunun süzdüğü Tablo değerlerini Butce_Veri'deki blok adlarına çevirir.
    $hepsi = [regex]::Match($Veri, '(?ms)^\s*Hepsi = (.*?),\r?\n\s*TekTablo = ').Groups[1].Value
    if (-not $hepsi) { throw "Butce_Veri.pq içinde 'Hepsi = …' satırı bulunamadı" }
    $bloklar = @()
    foreach ($m in [regex]::Matches($Sorgu, '\[Tablo\] = "(\w+)"')) {
        $t = $m.Groups[1].Value
        if ($hepsi -match "\b$($t)Blok\b") { $b = "$($t)Blok" }
        elseif ($t -eq "Ciro") { $b = "KontrolSonuc[Satirlar]" }
        else { throw "Model sorgusunun istediği '$t' bloğu Butce_Veri'de bulunamadı" }
        if ($bloklar -notcontains $b) { $bloklar += $b }
    }
    if (-not $bloklar) { throw "Model sorgusu hiçbir bloğu süzmüyor ([Tablo] = ""…"")" }
    return $bloklar
}

function Model-Ic([string]$Veri, [string]$Sorgu) {
    # Butce_Veri gömülü, yalnız gerekli blokları hesaplayan tek let ifadesi.
    $bloklar = Model-Bloklari $Veri $Sorgu
    $kisa = [regex]::Replace($Veri, '(?ms)^(\s*)Hepsi = .*?,(\r?\n\s*TekTablo = )',
        { param($m) $m.Groups[1].Value + "Hepsi = " + ($bloklar -join " & ") + "," + $m.Groups[2].Value })
    $govde = $Sorgu.Substring($Sorgu.IndexOf("let"))
    return "let`r`n    Butce_Veri = " + $kisa.Substring($kisa.IndexOf("let")) + ",`r`n    ModelTablosu = " + $govde + "`r`nin`r`n    ModelTablosu"
}

function Model-Agir([string]$Veri, [string]$Sorgu) {
    # Maliyet dosyalarını okuyan tablo mu? (kurulumda boş gelir)
    $b = Model-Bloklari $Veri $Sorgu
    return [bool]($b -contains "GiderBlok" -or $b -contains "AdetBlok")
}

function Model-BosTablo($Sutunlar, [hashtable]$Ornek = $null) {
    # #table(type table [#"Bölüm" = text, ...], {...}) — model.json'daki sütun adları ve M türleri.
    # $Ornek verilirse tek bir yer tutucu satır eklenir (Takvim: Pano süzgeçleri "Bu yıl" ve "Kapandı" üyelerini ister).
    $alanlar = ($Sutunlar | ForEach-Object { '#"' + $_.ad.Replace('"', '""') + '" = ' + $_.tur }) -join ", "
    $satirlar = ""
    if ($Ornek) {
        $degerler = $Sutunlar | ForEach-Object {
            if ($Ornek.ContainsKey($_.ad)) { '"' + $Ornek[$_.ad] + '"' }
            elseif ($_.tur -eq "text") { '""' }
            elseif ($_.tur -eq "date") { '#date(2000, 1, 1)' }
            else { '0' }
        }
        $satirlar = "{" + ($degerler -join ", ") + "}"
    }
    return "#table(type table [" + $alanlar + "], {" + $satirlar + "})"
}

function Model-Sarili([string]$Ic) {
    # M metin değişmezi: " → "", #( → #(#)(, satır sonu → #(cr,lf).
    $m = $Ic.Replace('"', '""').Replace('#(', '#(#)(').Replace("`r`n", "`n").Replace("`n", '#(cr,lf)')
    return "// Bütçe Sapması veri modeli tablosu. Kaynak: powerquery/Butce_Veri.pq + powerquery/model (Model_Kur.ps1 üretti).`r`n" +
        "// Expression.Evaluate: Excel'in gizlilik denetimi sorguyu bölmesin diye (docs/POWER_PIVOT.md › Nasıl çalışır).`r`n" +
        "Expression.Evaluate(""" + $m + """, #shared)"
}
