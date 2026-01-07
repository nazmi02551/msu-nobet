# MSU Nobet - Kapsamli Indeks Olusturucu
param([string]$InputFile = "msu-nobet.bas", [string]$OutputFile = ".github\COMPREHENSIVE-INDEX.md")
Write-Host "`n Kapsamli indeks olusturuluyor..." -ForegroundColor Cyan
if (-not (Test-Path $InputFile)) { Write-Host " $InputFile bulunamadi!"-ForegroundColor Red; exit 1 }
$lines = Get-Content $InputFile; $totalLines = $lines.Count; $lineNumber = 0
Write-Host "  Parsing: Global degiskenler..." -ForegroundColor Gray
$globals = @(); foreach ($line in $lines) { $lineNumber++; if ($lineNumber -le 50 -and $line -match '^\s*(Public|Dim)\s+(g\w+)\s+As') { $globals += [PSCustomObject]@{Line=$lineNumber; Name=$Matches[2]; Type=if($line-match'As\s+(\w+)'){$Matches[1]}else{"Variant"}}}}
Write-Host "  Parsing: Tablolar..." -ForegroundColor Gray
$tables = @(); $lineNumber = 0; foreach ($line in $lines) { $lineNumber++; if ($line -match 'CREATE TABLE\s+(\w+)') { $tables += [PSCustomObject]@{Line=$lineNumber; Name=$Matches[1]}}}
Write-Host "  Parsing: Fonksiyonlar..." -ForegroundColor Gray
$functions = @(); $lineNumber = 0; foreach ($line in $lines) { $lineNumber++; if ($line -match '^\s*(Public|Private)\s+(Sub|Function)\s+(\w+)\s*\(') { $functions += [PSCustomObject]@{Line=$lineNumber; Visibility=$Matches[1]; Type=$Matches[2]; Name=$Matches[3]}}}
$kurulum = $functions | Where-Object { $_.Name -match '(Nobet_Sistemi_Kur|Tablolari_Olustur|Test_Data_Olustur)' }
$formlar = $functions | Where-Object { $_.Name -match '^Form_.*_Yap' }
$raporlar = $functions | Where-Object { $_.Name -match '^Report_.*_Yap' }
$sorgular = $functions | Where-Object { $_.Name -match '^Query_.*_Yap' }
$isMantigi = $functions | Where-Object { $_.Name -match '(Otomatik_Nobet_Planla|MD5Hash|Nobette_Mi|Izinli_Mi|Tatil_Gunu_Mu|Son_Nobet_Cok_Yakin_Mi)' }
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("# MSU Nobet - Kapsamli Indeks")
[void]$sb.AppendLine(""); [void]$sb.AppendLine("**Olusturulma:** $(Get-Date -Format 'dd MMMM yyyy HH:mm')")
[void]$sb.AppendLine("**Kaynak:** $InputFile"); [void]$sb.AppendLine("**Toplam Satir:** $totalLines")
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Istatistikler"); [void]$sb.AppendLine("")
[void]$sb.AppendLine("- Toplam Satir: $totalLines"); [void]$sb.AppendLine("- Tablolar: $($tables.Count)")
[void]$sb.AppendLine("- Formlar: $($formlar.Count)"); [void]$sb.AppendLine("- Raporlar: $($raporlar.Count)")
[void]$sb.AppendLine("- Sorgular: $($sorgular.Count)"); [void]$sb.AppendLine("- Fonksiyonlar: $($functions.Count)")
[void]$sb.AppendLine("- Global Degiskenler: $($globals.Count)"); [void]$sb.AppendLine("")
[void]$sb.AppendLine("## Global Degiskenler"); [void]$sb.AppendLine("")
foreach ($g in $globals | Sort-Object Line) { [void]$sb.AppendLine("- ``$($g.Name)`` (Satir $($g.Line)) - Tip: $($g.Type)") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Tablolar ($($tables.Count) adet)"); [void]$sb.AppendLine("")
foreach ($t in $tables | Sort-Object Line) { [void]$sb.AppendLine("- ``$($t.Name)`` (Satir $($t.Line))") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Kurulum"); [void]$sb.AppendLine("")
foreach ($f in $kurulum | Sort-Object Line) { [void]$sb.AppendLine("- ``$($f.Name)()`` - Satir $($f.Line)") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Formlar ($($formlar.Count) adet)"); [void]$sb.AppendLine("")
foreach ($f in $formlar | Sort-Object Line) { $formName = $f.Name -replace '^Form_(.*)_Yap.*$', 'frm$1'; [void]$sb.AppendLine("- ``$($f.Name)()`` → ``$formName`` (Satir $($f.Line))") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Raporlar ($($raporlar.Count) adet)"); [void]$sb.AppendLine("")
foreach ($f in $raporlar | Sort-Object Line) { $rptName = $f.Name -replace '^Report_(.*)_Yap.*$', 'rpt$1'; [void]$sb.AppendLine("- ``$($f.Name)()`` → ``$rptName`` (Satir $($f.Line))") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Sorgular ($($sorgular.Count) adet)"); [void]$sb.AppendLine("")
if ($sorgular.Count -eq 0) { [void]$sb.AppendLine("*(Programatik sorgu olusturma fonksiyonu yok - sorgular runtime'da tanimli)*") }
foreach ($f in $sorgular | Sort-Object Line) { $qryName = $f.Name -replace '^Query_(.*)_Yap.*$', 'qry$1'; [void]$sb.AppendLine("- ``$($f.Name)()`` → ``$qryName`` (Satir $($f.Line))") }
[void]$sb.AppendLine(""); [void]$sb.AppendLine("## Is Mantigi"); [void]$sb.AppendLine("")
foreach ($f in $isMantigi | Sort-Object Line) { [void]$sb.AppendLine("- ``$($f.Name)()`` - Satir $($f.Line)") }
New-Item -Path (Split-Path $OutputFile) -ItemType Directory -Force -ErrorAction SilentlyContinue | Out-Null
$sb.ToString() | Out-File -FilePath $OutputFile -Encoding UTF8
Write-Host " Kapsamli indeks olusturuldu: $OutputFile" -ForegroundColor Green
Write-Host " Toplam: Tablolar=$($tables.Count), Formlar=$($formlar.Count), Raporlar=$($raporlar.Count), Sorgular=$($sorgular.Count), Fonksiyonlar=$($functions.Count), Globals=$($globals.Count)" -ForegroundColor Cyan
Write-Host " Boyut: $([math]::Round((Get-Item $OutputFile).Length / 1KB, 2)) KB" -ForegroundColor Yellow
