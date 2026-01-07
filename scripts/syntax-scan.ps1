# MSU Nobet - VBA Syntax/Quote Scan
# Scans msu-nobet.bas for common invalid escape artifacts and quote/parens issues.
# Output: .github\SYNTAX-SCAN.md

param(
    [string]$InputFile = "msu-nobet.bas",
    [string]$OutputFile = ".github\SYNTAX-SCAN.md"
)

$ErrorActionPreference = "Stop"

function Add-Finding {
    param(
        [System.Collections.Generic.List[object]]$Findings,
        [int]$Line,
        [string]$Severity,
        [string]$Rule,
        [string]$Text,
        [string]$Suggestion
    )

    $Findings.Add([PSCustomObject]@{
        Line = $Line
        Severity = $Severity
        Rule = $Rule
        Text = $Text
        Suggestion = $Suggestion
    }) | Out-Null
}

if (-not (Test-Path $InputFile)) {
    Write-Host "❌ Input file not found: $InputFile" -ForegroundColor Red
    exit 2
}

$lines = Get-Content -LiteralPath $InputFile
$findings = New-Object 'System.Collections.Generic.List[object]'

# Collected symbols / structure
$procNames = New-Object 'System.Collections.Generic.HashSet[string]'
$procFirstLine = @{ }
$globalNames = New-Object 'System.Collections.Generic.HashSet[string]'
$blockStack = New-Object 'System.Collections.Generic.Stack[object]'

# Heuristic rules
$lineNumber = 0
foreach ($line in $lines) {
    $lineNumber++

    $trim = $line.Trim()

    # Structure scan: Sub/Function/Property and End ... matching
    if ($trim -match '^(Public|Private|Friend)?\s*(Sub|Function|Property)\s+([\p{L}_][\p{L}\p{Nd}_]*)\b') {
        $kind = $Matches[2]
        $name = $Matches[3]

        $upperName = $name.ToUpperInvariant()
        if ($procNames.Contains($upperName)) {
            $first = $procFirstLine[$upperName]
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "DUPLICATE_PROCEDURE" -Text $trim -Suggestion "Ayni isimli procedure daha once tanimlanmis (ilk: satir $first)." 
        } else {
            [void]$procNames.Add($upperName)
            $procFirstLine[$upperName] = $lineNumber
        }

        $blockStack.Push([PSCustomObject]@{ Kind = $kind; Name = $name; Line = $lineNumber })
    }

    if ($trim -match '^End\s+(Sub|Function|Property)\b') {
        $endKind = $Matches[1]
        if ($blockStack.Count -eq 0) {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "STRAY_END" -Text $trim -Suggestion "Baslayan bir blok yokken $trim bulundu. Yanlis yerde End kullanimi." 
        } else {
            $open = $blockStack.Peek()
            $openKind = [string]$open.Kind

            $expectedEndKind = $openKind
            if ($openKind -eq 'Property') {
                $expectedEndKind = 'Property'
            }

            if ($expectedEndKind -ne $endKind) {
                Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "END_MISMATCH" -Text $trim -Suggestion "$($openKind) '$($open.Name)' (satir $($open.Line)) icin $endKind ile kapanis var. Dogrusu: End $expectedEndKind" 
                [void]$blockStack.Pop()
            } else {
                [void]$blockStack.Pop()
            }
        }
    }

    # Duplicate global declarations (rough heuristic, only when not inside any procedure)
    # Avoid false positives on procedure headers like: Private Sub Foo()
    if (
        $blockStack.Count -eq 0 -and
        $trim -notmatch '^(Public|Private|Friend)?\s*(Sub|Function|Property)\b' -and
        $trim -match '^(Public|Private|Dim|Const)\s+([\p{L}_][\p{L}\p{Nd}_]*)\b'
    ) {
        $gName = $Matches[2]
        $upperG = $gName.ToUpperInvariant()
        if ($globalNames.Contains($upperG)) {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "DUPLICATE_GLOBAL_DECL" -Text $trim -Suggestion "Ayni global isim birden fazla kez declare edilmis olabilir: $gName" 
        } else {
            [void]$globalNames.Add($upperG)
        }
    }

    # R1: Backslash-escaped quote artifacts in VBA (likely copied from other languages)
    if ($line -match '\\"') {
        # Ignore common valid VBA pattern for a literal backslash between strings:  & "\" &
        # Example: CurrentProject.Path & "\" & raporAdi
        if ($line -notmatch '\&\s*"\\"\s*\&') {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "BACKSLASH_QUOTE" -Text $line.Trim() -Suggestion 'VBA içinde \\" geçersizdir. Muhtemelen "" (double-quote escape) olmalı.'
        }
    }

    # R2: Backslash-escaped double quote pair (\"\") => often should be """" in generator strings
    if ($line -match '\\"\\"') {
        Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "BACKSLASH_DOUBLEQUOTE_PAIR" -Text $line.Trim() -Suggestion 'VBA içinde \\\"\\\" yerine "" kullanın. strCode içindeyse hedef koda göre """" gerekebilir.'
    }

    # R3: Common malformed Split delimiter for listbox items: "" - "")
    if ($line -match 'Split\(.*,""\s*-\s*""\)\(0\)') {
        Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "SPLIT_DELIM_MISSING_QUOTE" -Text $line.Trim() -Suggestion 'Delimiter "" - "" tam kapanmalı: Split(..., "" - "")(0)'
    }

    # R4: OpenRecordset(""SELECT ..."" ) missing closing quote in generator string.
    # Keep this WARN very conservative to reduce false positives.
    # Only flag if we see OpenRecordset(""SELECT but do NOT see any later "" before the closing parenthesis.
    if ($line -match 'OpenRecordset\(""SELECT' -and $line -match 'OpenRecordset' -and $line -notmatch '"".*\)') {
        Add-Finding -Findings $findings -Line $lineNumber -Severity "WARN" -Rule "OPENRECORDSET_QUOTE_BALANCE" -Text $line.Trim() -Suggestion 'OpenRecordset icinde baslayan ""SELECT ifadesi genelde ..."" ile kapanmali (generator stringlerinde).' 
    }

    # R5: Trailing "; or leading "; artifacts
    if ($line -match '\\;') {
        Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "BACKSLASH_SEMI" -Text $line.Trim() -Suggestion 'VBA içinde \\; geçersiz. Muhtemelen ";" olmalı.'
    }

    # R6: Unterminated string literal (conservative)
    # Only check generator lines like: strCode = strCode & "..."
    # Heuristic: odd number of double-quote characters in the line => likely broken.
    if ($trim -match '^\s*strCode\s*=') {
        $quoteCount = ([regex]::Matches($line, '"')).Count
        if (($quoteCount % 2) -eq 1) {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "UNTERMINATED_STRING" -Text $trim -Suggestion 'strCode satirinda tek sayida " karakteri var. Muhtemelen kapatilmamis string literal / bozuk escape var.'
        }
    }

    # R7: LEFT JOIN without parentheses (nested joins)
    # Access SQL requires explicit parentheses for nested LEFT JOINs
    if ($line -match 'LEFT JOIN.*LEFT JOIN' -and $line -notmatch '\(\(.*LEFT JOIN.*\).*LEFT JOIN.*\)') {
        # Check if we have nested LEFT JOINs but without proper parentheses
        # This is a heuristic - it might have false positives if the query spans multiple lines
        if ($line -match 'FROM\s+\w+.*LEFT JOIN.*LEFT JOIN' -and $line -notmatch 'FROM\s+\(\(') {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "WARN" -Rule "LEFT_JOIN_MISSING_PARENS" -Text $line.Trim() -Suggestion 'Access SQL nested LEFT JOIN genelde explicit parentheses gerektirir: FROM ((tbl1 LEFT JOIN tbl2 ON ...) LEFT JOIN tbl3 ON ...)'
        }
    }

    # R8: DLookup with ORDER BY in ControlSource (not supported)
    if ($line -match 'DLookUp.*ORDER BY' -or $line -match 'DLookup.*ORDER BY') {
        Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "DLOOKUP_ORDER_BY" -Text $line.Trim() -Suggestion 'DLookup ORDER BY desteklemez. Son/ilk deger icin DMax/DMin kullanin.'
    }

    # R9: Global variable in ControlSource without brackets
    # Pattern: gXxx without [gXxx] in ControlSource or expressions
    # Exclude cases where it's ControlSource = "field_name" (without &)
    if ($line -match 'ControlSource.*\bg[A-Z]\w+\b' -and $line -notmatch '\[g[A-Z]\w+\]') {
        # Only warn if it's in an expression context (has & or =)
        if ($line -match 'ControlSource\s*=\s*".*\&.*\bg[A-Z]\w+\b' -or 
            $line -match '=.*DMax.*\bg[A-Z]\w+\b' -or 
            $line -match '=.*DMin.*\bg[A-Z]\w+\b' -or
            $line -match '=.*DCount.*\bg[A-Z]\w+\b') {
            # Extract the global variable name
            $globalVar = [regex]::Match($line, '\bg[A-Z]\w+\b').Value
            Add-Finding -Findings $findings -Line $lineNumber -Severity "WARN" -Rule "GLOBAL_VAR_NO_BRACKETS" -Text $line.Trim() -Suggestion "ControlSource icinde global degisken $globalVar icin [bracket] kullanin: [$globalVar]"
        }
    }

    # R10: Boolean True/False in SQL (should be -1/0)
    if ($line -match 'VALUES.*\bTrue\b' -or $line -match 'VALUES.*\bFalse\b' -or 
        $line -match 'WHERE.*=\s*True\b' -or $line -match 'WHERE.*=\s*False\b') {
        if ($line -notmatch '"[^"]*\b(True|False)\b[^"]*"') {  # Ignore if in string literal
            Add-Finding -Findings $findings -Line $lineNumber -Severity "CRITICAL" -Rule "BOOLEAN_IN_SQL" -Text $line.Trim() -Suggestion 'Access SQL icinde Boolean: True → -1, False → 0. CheckBox icin IIf(Me.chkXxx, -1, 0) kullanin.'
        }
    }

    # R11: Block If without End If (in strCode concatenation)
    # Only warn for multi-line If blocks, not single-line If...Then statements
    if ($trim -match 'strCode.*If .* Then\s*$' -or $trim -match 'strCode.*If .* Then" \& vbCrLf$') {
        # This is a multi-line If...Then (doesn't end with statement on same line)
        # Check if it's not a single-line If...Then...Else or If...Then statement: statement
        if ($line -notmatch 'Then\s+\w+' -and $line -notmatch 'Then.*:' -and $line -notmatch 'Else') {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "INFO" -Rule "POTENTIAL_MISSING_END_IF" -Text $trim -Suggestion 'strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.'
        }
    }
}

# Pass 2: Undefined Call targets (warn-level heuristic)
$lineNumber = 0
foreach ($line in $lines) {
    $lineNumber++
    $trim = $line.Trim()

    if ($trim -match '^\s*''') {
        continue
    }

    # Ignore cases where Call appears inside a string literal (basic heuristic)
    if ($trim -match '"[^"]*\bCall\b[^"]*"') {
        continue
    }

    if ($trim -match '\bCall\s+([\p{L}_][\p{L}\p{Nd}_]*)\b') {
        $callName = $Matches[1]
        $upperCall = $callName.ToUpperInvariant()
        if (-not $procNames.Contains($upperCall)) {
            Add-Finding -Findings $findings -Line $lineNumber -Severity "WARN" -Rule "UNDEFINED_CALL" -Text $trim -Suggestion "Call hedefi proje icinde bulunamadi: $callName (yanlis isim / eksik procedure olabilir)." 
        }
    }
}

# EOF: Missing End for any open blocks
if ($blockStack.Count -gt 0) {
    foreach ($open in $blockStack.ToArray()) {
        Add-Finding -Findings $findings -Line ([int]$open.Line) -Severity "CRITICAL" -Rule "MISSING_END" -Text "$($open.Kind) $($open.Name)" -Suggestion "Bu blok icin kapanis eksik olabilir: End $($open.Kind)" 
    }
}

# Write markdown report
New-Item -Path (Split-Path $OutputFile) -ItemType Directory -Force -ErrorAction SilentlyContinue | Out-Null

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# VBA Syntax Scan Report")
[void]$sb.AppendLine("")
[void]$sb.AppendLine("**Generated:** $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
[void]$sb.AppendLine("**Input:** $InputFile")
[void]$sb.AppendLine("")

if ($findings.Count -eq 0) {
    [void]$sb.AppendLine("✅ No findings.")
} else {
    $critical = @($findings | Where-Object { $_.Severity -eq 'CRITICAL' }).Count
    $warn = @($findings | Where-Object { $_.Severity -eq 'WARN' }).Count

    [void]$sb.AppendLine("## Summary")
    [void]$sb.AppendLine("")
    [void]$sb.AppendLine("- Critical: $critical")
    [void]$sb.AppendLine("- Warn: $warn")
    [void]$sb.AppendLine("")

    [void]$sb.AppendLine("## Findings")
    [void]$sb.AppendLine("")
    foreach ($f in ($findings | Sort-Object Line)) {
        [void]$sb.AppendLine("### $($f.Severity) - $($f.Rule) (Line $($f.Line))")
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("**Code:**")
        [void]$sb.AppendLine('```vb')
        [void]$sb.AppendLine($f.Text)
        [void]$sb.AppendLine('```')
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("**Suggestion:** $($f.Suggestion)")
        [void]$sb.AppendLine("")
    }
}

$sb.ToString() | Out-File -FilePath $OutputFile -Encoding UTF8

if ($findings.Count -eq 0) {
    Write-Host "✅ Syntax scan clean. Report: $OutputFile" -ForegroundColor Green
    exit 0
}

$criticalCount = @($findings | Where-Object { $_.Severity -eq 'CRITICAL' }).Count
if ($criticalCount -gt 0) {
    Write-Host "❌ Syntax scan found CRITICAL issues ($criticalCount). Report: $OutputFile" -ForegroundColor Red
    exit 1
}

Write-Host "⚠️ Syntax scan found warnings. Report: $OutputFile" -ForegroundColor Yellow
exit 0
