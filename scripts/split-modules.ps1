# ========================================
# MSU Nobet - Modul Ayirma Script
# msu-nobet.bas -> modules/*.bas
# ========================================

param(
    [string]$SourceFile = "msu-nobet.bas",
    [string]$OutputDir = "modules"
)

if (-not (Test-Path $SourceFile)) {
    Write-Host "HATA: $SourceFile bulunamadi!" -ForegroundColor Red
    exit 1
}

# Klasor olustur
if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir | Out-Null
}

Write-Host "`nMSU Nobet Modul Ayirma..." -ForegroundColor Cyan

$lines = Get-Content $SourceFile -Encoding UTF8

# Fonksiyon sinirlarini bul
$functions = @()
$currentFunc = $null
$funcStart = 0
$inFunction = $false

for ($i = 0; $i -lt $lines.Count; $i++) {
    $line = $lines[$i]
    
    if ($line -match "^(Public|Private)\s+(Sub|Function)\s+(\w+)") {
        if ($currentFunc -and $inFunction) {
            $functions += [PSCustomObject]@{
                Name = $currentFunc
                Start = $funcStart
                End = $i - 1
            }
        }
        $currentFunc = $Matches[3]
        $funcStart = $i
        $inFunction = $true
    }
    elseif ($line -match "^End\s+(Sub|Function)" -and $inFunction) {
        $functions += [PSCustomObject]@{
            Name = $currentFunc
            Start = $funcStart
            End = $i
        }
        $inFunction = $false
        $currentFunc = $null
    }
}

Write-Host "  $($functions.Count) fonksiyon bulundu" -ForegroundColor Gray

# Kategorilere ayir
$categories = @{
    "mod_Global" = @()
    "mod_Main" = @()
    "mod_Tables" = @()
    "mod_Queries" = @()
    "mod_Forms" = @()
    "mod_Reports" = @()
    "mod_Business" = @()
    "mod_Helpers" = @()
}

foreach ($func in $functions) {
    $name = $func.Name
    
    if ($name -match "^(Nobet_Sistemi_Kur|Test_Data_Olustur|Test_Verileri)") {
        $categories["mod_Main"] += $func
    }
    elseif ($name -match "(Tablo|_Tablo_|Tablolari_)") {
        $categories["mod_Tables"] += $func
    }
    elseif ($name -match "(Sorgu|Query_|Sorgulari_)") {
        $categories["mod_Queries"] += $func
    }
    elseif ($name -match "(^Form_|_Yap$|_Yap_Tam$|^Ensure_frm)") {
        $categories["mod_Forms"] += $func
    }
    elseif ($name -match "(^Report_|^Rapor_|^Ensure_rpt|Raporlari_)") {
        $categories["mod_Reports"] += $func
    }
    elseif ($name -match "(Planla|Nobet|Izin|Tatil|Puan|Hash|Sifrele|Onayla)") {
        $categories["mod_Business"] += $func
    }
    else {
        $categories["mod_Helpers"] += $func
    }
}

# Global degiskenleri ayikla
$firstFuncLine = if ($functions.Count -gt 0) { $functions[0].Start } else { $lines.Count }
$globalLines = @()
for ($i = 0; $i -lt $firstFuncLine; $i++) {
    $line = $lines[$i]
    if ($line -notmatch "^Option " -and $line -notmatch "^Attribute " -and $line.Trim() -ne "") {
        $globalLines += $line
    }
}

# mod_Global.bas
$globalContent = "Attribute VB_Name = `"mod_Global`"`r`n"
$globalContent += "Option Compare Database`r`n"
$globalContent += "Option Explicit`r`n`r`n"
$globalContent += "' === GLOBAL DEGISKENLER ===`r`n"
$globalContent += ($globalLines -join "`r`n") + "`r`n"
$globalContent | Out-File -FilePath (Join-Path $OutputDir "mod_Global.bas") -Encoding UTF8
Write-Host "  + mod_Global.bas" -ForegroundColor Green

# Diger moduller
foreach ($cat in $categories.Keys) {
    $funcs = $categories[$cat]
    if ($funcs.Count -eq 0 -or $cat -eq "mod_Global") { continue }
    
    $moduleContent = "Attribute VB_Name = `"$cat`"`r`n"
    $moduleContent += "Option Compare Database`r`n"
    $moduleContent += "Option Explicit`r`n`r`n"
    $moduleContent += "' === $($cat.ToUpper()) - $($funcs.Count) FONKSIYON ===`r`n`r`n"
    
    foreach ($func in $funcs) {
        $funcLines = $lines[$func.Start..$func.End]
        $moduleContent += ($funcLines -join "`r`n") + "`r`n`r`n"
    }
    
    $outPath = Join-Path $OutputDir "$cat.bas"
    $moduleContent | Out-File -FilePath $outPath -Encoding UTF8
    Write-Host "  + $cat.bas ($($funcs.Count) fonksiyon)" -ForegroundColor Green
}

Write-Host "`nModul ayirma tamamlandi! Konum: $OutputDir/" -ForegroundColor Cyan
