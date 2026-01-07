# ========================================
# VBA Tutarlilik Kontrol Scripti
# ========================================
param(
    [string]$VbaFile = "msu-nobet.bas"
)

$ErrorActionPreference = "Continue"
$OutputFile = ".github\CONSISTENCY-CHECK.md"

if (-not (Test-Path $VbaFile)) {
    Write-Host "Dosya bulunamadi: $VbaFile" -ForegroundColor Red
    exit 1
}

$content = Get-Content $VbaFile -Raw -Encoding UTF8
$lines = Get-Content $VbaFile -Encoding UTF8

Write-Host "VBA Tutarlilik Kontrolu Basliyor..." -ForegroundColor Cyan

$findings = @()
$criticalCount = 0
$warnCount = 0

# ========================================
# 1. RAPOR REFERANSLARI
# ========================================
Write-Host "`nRapor referanslari kontrol ediliyor..." -ForegroundColor Yellow

$createdReports = @()
$matches = [regex]::Matches($content, 'rName\s*=\s*"(rpt[^"]+)"')
foreach ($m in $matches) {
    $rptName = $m.Groups[1].Value
    if ($createdReports -notcontains $rptName) { $createdReports += $rptName }
}
$matches = [regex]::Matches($content, 'Sil_Nesne\s*"(rpt[^"]+)"')
foreach ($m in $matches) {
    $rptName = $m.Groups[1].Value
    if ($createdReports -notcontains $rptName) { $createdReports += $rptName }
}

Write-Host "   Tanimli raporlar: $($createdReports.Count)" -ForegroundColor Gray
$createdReports | ForEach-Object { Write-Host "     - $_" -ForegroundColor DarkGray }

$referencedReports = @()
$matches = [regex]::Matches($content, 'DoCmd\.OpenReport\s*"(rpt[^"]+)"')
foreach ($m in $matches) {
    $rptName = $m.Groups[1].Value
    if ($referencedReports -notcontains $rptName) { $referencedReports += $rptName }
}
$matches = [regex]::Matches($content, 'OpenReport\s*""(rpt[^""]+)""')
foreach ($m in $matches) {
    $rptName = $m.Groups[1].Value
    if ($referencedReports -notcontains $rptName) { $referencedReports += $rptName }
}

Write-Host "   Referans edilen raporlar: $($referencedReports.Count)" -ForegroundColor Gray

foreach ($ref in $referencedReports) {
    if ($createdReports -notcontains $ref) {
        $criticalCount++
        $lineNum = 0
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match [regex]::Escape($ref)) { $lineNum = $i + 1; break }
        }
        $findings += [PSCustomObject]@{
            Severity = "CRITICAL"; Category = "MISSING_REPORT"; Line = $lineNum
            Message = "Rapor referans edilmis ama tanimi yok: $ref"
        }
        Write-Host "   EKSIK RAPOR: $ref" -ForegroundColor Red
    }
}

# ========================================
# 2. FORM REFERANSLARI
# ========================================
Write-Host "`nForm referanslari kontrol ediliyor..." -ForegroundColor Yellow

$createdForms = @()
$matches = [regex]::Matches($content, 'fName\s*=\s*"(frm[^"]+)"')
foreach ($m in $matches) {
    $frmName = $m.Groups[1].Value
    if ($createdForms -notcontains $frmName) { $createdForms += $frmName }
}
$matches = [regex]::Matches($content, 'Sil_Nesne\s*"(frm[^"]+)"')
foreach ($m in $matches) {
    $frmName = $m.Groups[1].Value
    if ($createdForms -notcontains $frmName) { $createdForms += $frmName }
}

Write-Host "   Tanimli formlar: $($createdForms.Count)" -ForegroundColor Gray

$referencedForms = @()
$matches = [regex]::Matches($content, 'DoCmd\.OpenForm\s*"(frm[^"]+)"')
foreach ($m in $matches) {
    $frmName = $m.Groups[1].Value
    if ($referencedForms -notcontains $frmName) { $referencedForms += $frmName }
}
$matches = [regex]::Matches($content, 'OpenForm\s*""(frm[^""]+)""')
foreach ($m in $matches) {
    $frmName = $m.Groups[1].Value
    if ($referencedForms -notcontains $frmName) { $referencedForms += $frmName }
}

Write-Host "   Referans edilen formlar: $($referencedForms.Count)" -ForegroundColor Gray

foreach ($ref in $referencedForms) {
    if ($createdForms -notcontains $ref) {
        $warnCount++
        $lineNum = 0
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match [regex]::Escape($ref)) { $lineNum = $i + 1; break }
        }
        $findings += [PSCustomObject]@{
            Severity = "WARN"; Category = "MISSING_FORM"; Line = $lineNum
            Message = "Form referans edilmis ama tanimi yok: $ref"
        }
        Write-Host "   EKSIK FORM: $ref" -ForegroundColor Yellow
    }
}

# ========================================
# 3. ENSURE FONKSIYONLARI
# ========================================
Write-Host "`nEnsure fonksiyonlari kontrol ediliyor..." -ForegroundColor Yellow

$calledEnsures = @()
$matches = [regex]::Matches($content, 'Call\s+Ensure_(\w+)')
foreach ($m in $matches) {
    $ensureName = "Ensure_" + $m.Groups[1].Value
    if ($calledEnsures -notcontains $ensureName) { $calledEnsures += $ensureName }
}

$definedEnsures = @()
$matches = [regex]::Matches($content, '(Public|Private)\s+Sub\s+(Ensure_\w+)\s*\(')
foreach ($m in $matches) {
    $ensureName = $m.Groups[2].Value
    if ($definedEnsures -notcontains $ensureName) { $definedEnsures += $ensureName }
}

Write-Host "   Tanimli Ensure: $($definedEnsures.Count), Cagrilan: $($calledEnsures.Count)" -ForegroundColor Gray

foreach ($called in $calledEnsures) {
    if ($definedEnsures -notcontains $called) {
        $criticalCount++
        $lineNum = 0
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i] -match "Call\s+$called") { $lineNum = $i + 1; break }
        }
        $findings += [PSCustomObject]@{
            Severity = "CRITICAL"; Category = "MISSING_ENSURE"; Line = $lineNum
            Message = "Ensure fonksiyonu tanimli degil: $called"
        }
        Write-Host "   EKSIK ENSURE: $called" -ForegroundColor Red
    }
}

# ========================================
# 4. SORGU REFERANSLARI
# ========================================
Write-Host "`nSorgu referanslari kontrol ediliyor..." -ForegroundColor Yellow

$referencedQueries = @()
$qryPattern1 = 'RecordSource\s*=\s*"(qry[^"]+)"'
$qryPattern2 = 'RowSource\s*=\s*"(qry[^"]+)"'

$matches = [regex]::Matches($content, $qryPattern1)
foreach ($m in $matches) {
    $qryName = $m.Groups[1].Value
    if ($referencedQueries -notcontains $qryName) { $referencedQueries += $qryName }
}
$matches = [regex]::Matches($content, $qryPattern2)
foreach ($m in $matches) {
    $qryName = $m.Groups[1].Value
    if ($referencedQueries -notcontains $qryName) { $referencedQueries += $qryName }
}

$createdQueries = @()
# Pattern: db.CreateQueryDef "qryName" (tirnak isareti olmadan, space ile de olabilir)
$qryDefPattern = 'CreateQueryDef\s*"(qry[^"]+)"'
$matches = [regex]::Matches($content, $qryDefPattern)
foreach ($m in $matches) {
    $qryName = $m.Groups[1].Value
    if ($createdQueries -notcontains $qryName) { $createdQueries += $qryName }
}

Write-Host "   Referans: $($referencedQueries.Count), Tanimli: $($createdQueries.Count)" -ForegroundColor Gray
$createdQueries | ForEach-Object { Write-Host "     - $_" -ForegroundColor DarkGray }

foreach ($ref in $referencedQueries) {
    if ($createdQueries -notcontains $ref) {
        $warnCount++
        $findings += [PSCustomObject]@{
            Severity = "WARN"; Category = "MISSING_QUERY"; Line = 0
            Message = "Sorgu referans edilmis ama tanimi yok: $ref"
        }
        Write-Host "   EKSIK SORGU: $ref" -ForegroundColor Yellow
    }
}

# ========================================
# RAPOR OLUSTUR
# ========================================
$report = @"
# VBA Tutarlilik Kontrol Raporu

**Tarih:** $(Get-Date -Format "yyyy-MM-dd HH:mm:ss")
**Dosya:** $VbaFile

## Ozet

| Seviye | Sayi |
|--------|------|
| CRITICAL | $criticalCount |
| WARN | $warnCount |

## Tanimli Formlar ($($createdForms.Count))

$($createdForms | Sort-Object | ForEach-Object { "- $_" } | Out-String)

## Tanimli Raporlar ($($createdReports.Count))

$($createdReports | Sort-Object | ForEach-Object { "- $_" } | Out-String)

## Bulgular

"@

if ($findings.Count -eq 0) {
    $report += "`nHicbir tutarsizlik bulunamadi!`n"
} else {
    foreach ($item in $findings | Sort-Object Severity) {
        $report += "`n### $($item.Severity) - $($item.Category) (Satir $($item.Line))`n"
        $report += "$($item.Message)`n"
    }
}

$report | Out-File -FilePath $OutputFile -Encoding UTF8

# SONUC
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "TUTARLILIK KONTROLU TAMAMLANDI" -ForegroundColor Cyan
Write-Host "   Critical: $criticalCount" -ForegroundColor $(if($criticalCount -gt 0){"Red"}else{"Green"})
Write-Host "   Warn: $warnCount" -ForegroundColor $(if($warnCount -gt 0){"Yellow"}else{"Green"})
Write-Host "Rapor: $OutputFile" -ForegroundColor Cyan

if ($criticalCount -gt 0) { exit 1 } else { exit 0 }
