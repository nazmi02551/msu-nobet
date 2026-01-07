# ========================================
# MSU Nobet - Modul Birlestirme Script
# modules/*.bas -> msu-nobet.bas
# ========================================

param(
    [string]$ModulesDir = "modules",
    [string]$OutputFile = "msu-nobet.bas"
)

Write-Host "`nMSU Nobet Modul Birlestirme..." -ForegroundColor Cyan

if (-not (Test-Path $ModulesDir)) {
    Write-Host "HATA: $ModulesDir klasoru bulunamadi!" -ForegroundColor Red
    exit 1
}

# Birlestirme sirasi (bagimliliklara gore)
$moduleOrder = @(
    "mod_Global.bas",    # 1. Global degiskenler
    "mod_Helpers.bas",   # 2. Yardimci (bagimliligi yok)
    "mod_Tables.bas",    # 3. Tablolar
    "mod_Queries.bas",   # 4. Sorgular
    "mod_Forms.bas",     # 5. Formlar
    "mod_Reports.bas",   # 6. Raporlar
    "mod_Business.bas",  # 7. Is mantigi
    "mod_Main.bas"       # 8. Ana kurulum (en son)
)

$output = @()
$output += "' ========================================"
$output += "' MSU NOBET SISTEMI - ANA MODUL"
$output += "' Otomatik olusturuldu: $(Get-Date -Format 'yyyy-MM-dd HH:mm')"
$output += "' DIKKAT: Bu dosyayi manuel duzenlemeyin!"
$output += "' Kaynak: modules/*.bas"
$output += "' ========================================"
$output += ""
$output += "Option Compare Database"
$output += "Option Explicit"
$output += ""

$totalFuncs = 0
$totalLines = 0

foreach ($modFile in $moduleOrder) {
    $modPath = Join-Path $ModulesDir $modFile
    
    if (-not (Test-Path $modPath)) {
        Write-Host "  UYARI: $modFile bulunamadi, atlaniyor" -ForegroundColor Yellow
        continue
    }
    
    $content = Get-Content $modPath -Encoding UTF8
    $funcCount = ($content | Where-Object { $_ -match "^(Public|Private)\s+(Sub|Function)" }).Count
    
    # Attribute ve Option satirlarini atla
    $cleanContent = $content | Where-Object { 
        $_ -notmatch "^Attribute VB_" -and 
        $_ -notmatch "^Option Compare" -and 
        $_ -notmatch "^Option Explicit"
    }
    
    $output += "' ========================================"
    $output += "' MODUL: $modFile"
    $output += "' ========================================"
    $output += ""
    $output += $cleanContent
    $output += ""
    
    $totalFuncs += $funcCount
    $totalLines += $cleanContent.Count
    Write-Host "  + $modFile ($funcCount fonksiyon)" -ForegroundColor Green
}

# Dosyaya yaz
$output | Out-File -FilePath $OutputFile -Encoding UTF8

$finalLines = (Get-Content $OutputFile).Count
Write-Host "`nBirlestirme tamamlandi!" -ForegroundColor Cyan
Write-Host "  Toplam: $totalFuncs fonksiyon, $finalLines satir" -ForegroundColor Gray
Write-Host "  Cikti: $OutputFile" -ForegroundColor Gray
