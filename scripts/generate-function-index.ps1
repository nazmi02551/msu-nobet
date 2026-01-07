# MSU Nobet - Fonksiyon Indeksi Olusturucu
# Basit ve guvenli versiyon

param(
    [string]$InputFile = "msu-nobet.bas",
    [string]$OutputFile = ".github\FUNCTION-INDEX.md"
)

Write-Host "`n Fonksiyon indeksi olusturuluyor..." -ForegroundColor Cyan

if (-not (Test-Path $InputFile)) {
    Write-Host " $InputFile bulunamadi!" -ForegroundColor Red
    exit 1
}

$lines = Get-Content $InputFile
$totalLines = $lines.Count

# Fonksiyonlari bul
$functions = @()
$lineNumber = 0

foreach ($line in $lines) {
    $lineNumber++
    if ($line -match '^\s*(Public|Private)\s+(Sub|Function)\s+(\w+)\s*\(') {
        $functions += [PSCustomObject]@{
            Line = $lineNumber
            Visibility = $Matches[1]
            Type = $Matches[2]
            Name = $Matches[3]
        }
    }
}

# Kategorilere gore ayir
$kurulum = $functions | Where-Object { $_.Name -match '(Nobet_Sistemi_Kur|Tablolari_Olustur|Test_Data_Olustur)' }
$formlar = $functions | Where-Object { $_.Name -match 'Form_.*_Yap' }
$raporlar = $functions | Where-Object { $_.Name -match 'Rapor_.*_Yap' }
$sorgular = $functions | Where-Object { $_.Name -match 'Sorgu_.*_Yap' }
$isMantigi = $functions | Where-Object { $_.Name -match '(Otomatik_Nobet_Planla|MD5Hash|Nobette_Mi|Izinli_Mi|Tatil_Gunu_Mu|Son_Nobet_Cok_Yakin_Mi)' }

$kategorizedEdilmis = @()
$kategorizedEdilmis += $kurulum
$kategorizedEdilmis += $formlar
$kategorizedEdilmis += $raporlar
$kategorizedEdilmis += $sorgular
$kategorizedEdilmis += $isMantigi

$diger = $functions | Where-Object { $kategorizedEdilmis.Name -notcontains $_.Name }

# Markdown olustur
$output = @()
$output += "# MSU Nobet - Fonksiyon Indeksi"
$output += ""
$output += "**Olusturulma:** $(Get-Date -Format 'dd MMMM yyyy HH:mm')"
$output += "**Kaynak:** $InputFile"
$output += "**Toplam Satir:** $totalLines"
$output += "**Toplam Fonksiyon:** $($functions.Count)"
$output += ""

# Kurulum
$output += "## Kurulum"
$output += ""
$output += "| Fonksiyon | Satir |"
$output += "|-----------|-------|"
foreach ($func in $kurulum | Sort-Object Line) {
    $output += "| $($func.Name)() | $($func.Line) |"
}
$output += ""

# Formlar
$output += "## Formlar ($($formlar.Count) adet)"
$output += ""
$output += "| Fonksiyon | Satir |"
$output += "|-----------|-------|"
foreach ($func in $formlar | Sort-Object Line) {
    $output += "| $($func.Name)() | $($func.Line) |"
}
$output += ""

# Raporlar  
$output += "## Raporlar ($($raporlar.Count) adet)"
$output += ""
$output += "| Fonksiyon | Satir |"
$output += "|-----------|-------|"
foreach ($func in $raporlar | Sort-Object Line) {
    $output += "| $($func.Name)() | $($func.Line) |"
}
$output += ""

# Is Mantigi
$output += "## Is Mantigi"
$output += ""
$output += "| Fonksiyon | Satir |"
$output += "|-----------|-------|"
foreach ($func in $isMantigi | Sort-Object Line) {
    $output += "| $($func.Name)() | $($func.Line) |"
}
$output += ""

# Dosyaya yaz
New-Item -Path (Split-Path $OutputFile) -ItemType Directory -Force -ErrorAction SilentlyContinue | Out-Null
$output | Out-File -FilePath $OutputFile -Encoding UTF8

Write-Host " Indeks olusturuldu: $OutputFile" -ForegroundColor Green
Write-Host " Toplam fonksiyon: $($functions.Count)" -ForegroundColor Cyan
Write-Host " Dosya boyutu: $([math]::Round((Get-Item $OutputFile).Length / 1KB, 2)) KB" -ForegroundColor Yellow
