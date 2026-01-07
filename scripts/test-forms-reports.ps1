# MSU Nobet - Form/Report/Query Test Script
# Tests all forms, reports, and queries can be created without errors

param(
    [string]$InputFile = "msu-nobet.bas",
    [string]$OutputFile = ".github\TEST-REPORT.md"
)

$ErrorActionPreference = "Stop"

Write-Host "`n🧪 MSU NOBET - KAPSAMLI TEST SCRIPTI" -ForegroundColor Cyan
Write-Host "═══════════════════════════════════════`n" -ForegroundColor Cyan

$issues = @()

function Add-Issue {
    param($Type, $Name, $Line, $Problem, $Suggestion)
    $script:issues += [PSCustomObject]@{
        Type = $Type
        Name = $Name
        Line = $Line
        Problem = $Problem
        Suggestion = $Suggestion
    }
}

# Read file
if (-not (Test-Path $InputFile)) {
    Write-Host "❌ $InputFile bulunamadı" -ForegroundColor Red
    exit 1
}

$content = Get-Content -Path $InputFile -Raw
$lines = Get-Content -Path $InputFile

Write-Host "📊 1. SQL Syntax Kontrolleri..." -ForegroundColor Yellow

# Test 1: LEFT JOIN parentheses
$lineNum = 0
foreach ($line in $lines) {
    $lineNum++
    
    # Check for problematic LEFT JOIN patterns
    if ($line -match 'RecordSource.*=.*"SELECT.*FROM.*LEFT JOIN.*LEFT JOIN' -or 
        $line -match 'RowSource.*=.*"SELECT.*FROM.*LEFT JOIN.*LEFT JOIN') {
        
        # Check if it has proper nested parentheses
        if ($line -notmatch '\(\(.*LEFT JOIN.*\).*LEFT JOIN.*\)') {
            Add-Issue -Type "CRITICAL" -Name "LEFT JOIN Syntax" -Line $lineNum `
                -Problem "Nested LEFT JOIN parantez eksik" `
                -Suggestion "Nested LEFT JOIN icin parantez kullan"
        }
    }
    
    # Test 2: DLookup with ORDER BY
    if ($line -match 'DLookUp.*ORDER BY' -or $line -match 'DLookup.*ORDER BY') {
        Add-Issue -Type "CRITICAL" -Name "DLookup ORDER BY" -Line $lineNum `
            -Problem "DLookup ORDER BY desteklemez" `
            -Suggestion "DMax veya DMin kullan"
    }
    
    # Test 3: Global variable without brackets in ControlSource (simplified)
    if ($line -match 'ControlSource.*gPersonelID' -and $line -notmatch '\[gPersonelID\]') {
        Add-Issue -Type "WARN" -Name "Global Variable Bracket" -Line $lineNum `
            -Problem "gPersonelID bracket olmadan kullanilmis" `
            -Suggestion "[gPersonelID] kullan"
    }
    if ($line -match 'ControlSource.*gKullaniciID' -and $line -notmatch '\[gKullaniciID\]') {
        Add-Issue -Type "WARN" -Name "Global Variable Bracket" -Line $lineNum `
            -Problem "gKullaniciID bracket olmadan kullanilmis" `
            -Suggestion "[gKullaniciID] kullan"
    }
    
    # Test 4: Boolean True/False in SQL
    if (($line -match 'VALUES.*\bTrue\b' -or $line -match 'VALUES.*\bFalse\b' -or
         $line -match 'WHERE.*=\s*True\b' -or $line -match 'WHERE.*=\s*False\b') -and
        $line -notmatch '"[^"]*\b(True|False)\b[^"]*"') {
        Add-Issue -Type "CRITICAL" -Name "Boolean in SQL" -Line $lineNum `
            -Problem "SQL'de True/False kullanımı" `
            -Suggestion "True → -1, False → 0 kullan"
    }
    
    # Test 5: Date format with # instead of '
    if ($line -match 'VALUES.*#[^#]+#' -or $line -match 'WHERE.*#[^#]+#') {
        Add-Issue -Type "WARN" -Name "Date Format" -Line $lineNum `
            -Problem "Tarih # ile kullanılmış" `
            -Suggestion "' ve mm/dd/yyyy formatı kullan"
    }
}

Write-Host "✓ SQL syntax kontrolleri tamamlandı`n" -ForegroundColor Green

Write-Host "📝 2. Form Tanımlamaları..." -ForegroundColor Yellow

# Test 6: Duplicate control names in forms
$formPattern = 'Private Sub Form_(\w+)_Yap\(\)'
$formMatches = [regex]::Matches($content, $formPattern)

foreach ($match in $formMatches) {
    $formName = $match.Groups[1].Value
    $formStartLine = ($content.Substring(0, $match.Index) -split "`n").Count
    
    # Extract form creation code
    $formEndPattern = "End Sub"
    $formStartPos = $match.Index
    $formEndMatch = [regex]::Match($content.Substring($formStartPos), $formEndPattern)
    
    if ($formEndMatch.Success) {
        $formCode = $content.Substring($formStartPos, $formEndMatch.Index + $formEndMatch.Length)
        
        # Check for duplicate control names
        $controlPattern = '\.name\s*=\s*"(\w+)"'
        $controlMatches = [regex]::Matches($formCode, $controlPattern, [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
        
        $controlNames = @{}
        foreach ($ctrlMatch in $controlMatches) {
            $ctrlName = $ctrlMatch.Groups[1].Value
            if ($controlNames.ContainsKey($ctrlName)) {
                $controlNames[$ctrlName]++
            } else {
                $controlNames[$ctrlName] = 1
            }
        }
        
        # Report duplicates
        foreach ($ctrl in $controlNames.Keys) {
            if ($controlNames[$ctrl] -gt 1) {
                Add-Issue -Type "CRITICAL" -Name "frm$formName" -Line $formStartLine `
                    -Problem "Duplicate control: $ctrl ($($controlNames[$ctrl]) kez tanımlanmış)" `
                    -Suggestion "Duplike kontrol tanımını kaldır"
            }
        }
    }
}

Write-Host "✓ Form tanımlamaları kontrol edildi`n" -ForegroundColor Green

Write-Host "🔍 3. VBA Code Block Kontrolleri..." -ForegroundColor Yellow

# Test 7: Block If without End If (in strCode)
$lineNum = 0
$inStrCode = $false
$ifStack = 0

foreach ($line in $lines) {
    $lineNum++
    
    if ($line -match 'strCode.*If .* Then\s*"' -and $line -notmatch 'Then\s+\w+' -and $line -notmatch ':') {
        # Multi-line If detected
        $ifStack++
    }
    
    if ($line -match 'strCode.*End If') {
        $ifStack--
    }
    
    # Check at End Sub if we have unclosed Ifs
    if ($line -match '^End Sub' -and $ifStack -gt 0) {
        Add-Issue -Type "CRITICAL" -Name "VBA Code Block" -Line $lineNum `
            -Problem "$ifStack End If eksik (strCode içinde)" `
            -Suggestion "Her If...Then için End If ekle"
        $ifStack = 0
    }
}

Write-Host "✓ VBA code block kontrolleri tamamlandı`n" -ForegroundColor Green

Write-Host "📋 4. Function/Sub Varlık Kontrolleri..." -ForegroundColor Yellow

# Test 8: Check for missing Ensure_ functions
$ensureCalls = [regex]::Matches($content, 'Call\s+Ensure_(\w+)\(\)')
$ensureDefs = [regex]::Matches($content, 'Public Sub Ensure_(\w+)\(\)')

$ensureDefsSet = @{}
foreach ($def in $ensureDefs) {
    $ensureDefsSet[$def.Groups[1].Value] = $true
}

foreach ($call in $ensureCalls) {
    $funcName = $call.Groups[1].Value
    if (-not $ensureDefsSet.ContainsKey($funcName)) {
        $lineNum = ($content.Substring(0, $call.Index) -split "`n").Count
        Add-Issue -Type "CRITICAL" -Name "Missing Function" -Line $lineNum `
            -Problem "Ensure_$funcName() tanımlı değil" `
            -Suggestion "Public Sub Ensure_$funcName() fonksiyonunu ekle"
    }
}

# Test 9: Check for missing Form_*_Yap functions referenced but not defined
$formCalls = [regex]::Matches($content, 'Call\s+Form_(\w+)_Yap')
$formDefs = [regex]::Matches($content, 'Private Sub Form_(\w+)_Yap\(\)')

$formDefsSet = @{}
foreach ($def in $formDefs) {
    $formDefsSet[$def.Groups[1].Value] = $true
}

foreach ($call in $formCalls) {
    $formName = $call.Groups[1].Value
    if (-not $formDefsSet.ContainsKey($formName)) {
        $lineNum = ($content.Substring(0, $call.Index) -split "`n").Count
        Add-Issue -Type "CRITICAL" -Name "Missing Form Function" -Line $lineNum `
            -Problem "Form_${formName}_Yap() tanımlı değil" `
            -Suggestion "Private Sub Form_${formName}_Yap() fonksiyonunu ekle"
    }
}

Write-Host "✓ Function/Sub varlık kontrolleri tamamlandı`n" -ForegroundColor Green

Write-Host "📊 5. Report RecordSource Kontrolleri..." -ForegroundColor Yellow

# Test 10: Check report names used vs defined
$reportRefs = [regex]::Matches($content, 'DoCmd\.OpenReport\s+"(\w+)"')
$reportDefs = [regex]::Matches($content, 'Private Sub Rapor_(\w+)_Yap\(\)')

$reportDefsSet = @{}
foreach ($def in $reportDefs) {
    $reportDefsSet["rpt$($def.Groups[1].Value)"] = $true
}

foreach ($ref in $reportRefs) {
    $reportName = $ref.Groups[1].Value
    if (-not $reportDefsSet.ContainsKey($reportName)) {
        $lineNum = ($content.Substring(0, $ref.Index) -split "`n").Count
        Add-Issue -Type "WARN" -Name "Report Reference" -Line $lineNum `
            -Problem "Rapor '$reportName' kullanılmış ama tanımı bulunamadı" `
            -Suggestion "Rapor adını kontrol et veya rapor fonksiyonunu ekle"
    }
}

Write-Host "✓ Report kontrolleri tamamlandı`n" -ForegroundColor Green

# Generate report
Write-Host "`n📝 Rapor oluşturuluyor..." -ForegroundColor Cyan

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# MSU Nobet - Test Raporu")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("**Oluşturma:** $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
[void]$sb.AppendLine("**Kaynak:** $InputFile")
[void]$sb.AppendLine("")

if ($issues.Count -eq 0) {
    [void]$sb.AppendLine("## ✅ TÜM TESTLER GEÇTİ")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("Hiçbir sorun bulunamadı!")
} else {
    $critical = @($issues | Where-Object { $_.Type -eq 'CRITICAL' }).Count
    $warn = @($issues | Where-Object { $_.Type -eq 'WARN' }).Count
    
    [void]$sb.AppendLine("## Ozet")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("- **Critical:** $critical")
    [void]$sb.AppendLine("- **Warning:** $warn")
    [void]$sb.AppendLine("- **Toplam:** $($issues.Count)")
    [void]$sb.AppendLine("")
    
    if ($critical -gt 0) {
        [void]$sb.AppendLine("## ❌ KRİTİK SORUNLAR")
        [void]$sb.AppendLine("")
        foreach ($issue in ($issues | Where-Object { $_.Type -eq 'CRITICAL' } | Sort-Object Line)) {
            [void]$sb.AppendLine("### $($issue.Name) (Satır $($issue.Line))")
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("**Sorun:** $($issue.Problem)")
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("**Öneri:** $($issue.Suggestion)")
            [void]$sb.AppendLine("")
        }
    }
    
    if ($warn -gt 0) {
        [void]$sb.AppendLine("## ⚠️ UYARILAR")
        [void]$sb.AppendLine("")
        foreach ($issue in ($issues | Where-Object { $_.Type -eq 'WARN' } | Sort-Object Line)) {
            [void]$sb.AppendLine("### $($issue.Name) (Satır $($issue.Line))")
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("**Sorun:** $($issue.Problem)")
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("**Öneri:** $($issue.Suggestion)")
            [void]$sb.AppendLine("")
        }
    }
}

$sb.ToString() | Out-File -FilePath $OutputFile -Encoding UTF8

# Console summary
Write-Host "`n═══════════════════════════════════════" -ForegroundColor Cyan
Write-Host "📊 TEST SONUÇLARI" -ForegroundColor Cyan
Write-Host "═══════════════════════════════════════`n" -ForegroundColor Cyan

if ($issues.Count -eq 0) {
    Write-Host "✅ TÜM TESTLER BAŞARILI!" -ForegroundColor Green
    Write-Host "Rapor: $OutputFile`n" -ForegroundColor Gray
    exit 0
} else {
    $critical = @($issues | Where-Object { $_.Type -eq 'CRITICAL' }).Count
    $warn = @($issues | Where-Object { $_.Type -eq 'WARN' }).Count
    
    Write-Host "Toplam Sorun: $($issues.Count)" -ForegroundColor Yellow
    Write-Host "  - Critical: $critical" -ForegroundColor Red
    Write-Host "  - Warning: $warn" -ForegroundColor Yellow
    Write-Host ""
    Write-Host "Detayli rapor: $OutputFile" -ForegroundColor Gray
    Write-Host ""
    
    if ($critical -gt 0) {
        exit 1
    } else {
        exit 0
    }
}
