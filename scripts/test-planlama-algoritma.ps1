# NOBET PLANLAMA ALGORITMA TEST SCRIPTI
param([int]$Yil = 2026, [int]$Ay = 2)

Write-Host "`n======================================================================"
Write-Host "NOBET PLANLAMA ALGORITMA TESTI"
Write-Host "======================================================================"

# Personel (ID, Ad, RutbeID) - Dusuk RutbeID = Kidemsiz
$personeller = @(
    @{ ID = 6;  Ad = "Huseyin"; RutbeID = 3 }
    @{ ID = 10; Ad = "Kemal";   RutbeID = 2 }
    @{ ID = 14; Ad = "Can";     RutbeID = 5 }
    @{ ID = 2;  Ad = "Yusuf";   RutbeID = 6 }
    @{ ID = 18; Ad = "Ahmet";   RutbeID = 1 }
)

# Tercihler
$tercihler = @(
    @{ PID = 2;  Tarih = "2026-02-01"; Tip = "Istemiyorum" }
    @{ PID = 18; Tarih = "2026-02-01"; Tip = "Istemiyorum" }
    @{ PID = 18; Tarih = "2026-02-10"; Tip = "Tercih" }
    @{ PID = 2;  Tarih = "2026-02-15"; Tip = "Tercih" }
    @{ PID = 2;  Tarih = "2026-02-20"; Tip = "Tercih" }
    @{ PID = 2;  Tarih = "2026-02-25"; Tip = "Tercih" }
    @{ PID = 2;  Tarih = "2026-02-02"; Tip = "Istemiyorum" }
    @{ PID = 2;  Tarih = "2026-02-03"; Tip = "Istemiyorum" }
    @{ PID = 2;  Tarih = "2026-02-04"; Tip = "Istemiyorum" }
    @{ PID = 2;  Tarih = "2026-02-05"; Tip = "Istemiyorum" }
    @{ PID = 2;  Tarih = "2026-02-06"; Tip = "Istemiyorum" }
    @{ PID = 6;  Tarih = "2026-02-18"; Tip = "Tercih" }
    @{ PID = 14; Tarih = "2026-02-12"; Tip = "Tercih" }
    @{ PID = 14; Tarih = "2026-02-28"; Tip = "Istemiyorum" }
    @{ PID = 14; Tarih = "2026-02-27"; Tip = "Istemiyorum" }
    @{ PID = 14; Tarih = "2026-02-26"; Tip = "Istemiyorum" }
    @{ PID = 14; Tarih = "2026-02-25"; Tip = "Istemiyorum" }
)

$nobetSayilari = @{}
$personeller | ForEach-Object { $nobetSayilari[$_.ID] = 0 }
$nobetler = @{}

function Get-Ad($id) { ($personeller | Where-Object { $_.ID -eq $id }).Ad }
function Get-HS($t) { $d = [datetime]::Parse($t); ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday') }
function Test-Ist($pid, $t) { $null -ne ($tercihler | Where-Object { $_.PID -eq $pid -and $_.Tarih -eq $t -and $_.Tip -eq "Istemiyorum" }) }

function Test-Ard($pid, $t) {
    $d = [datetime]::Parse($t)
    $o = $d.AddDays(-1).ToString("yyyy-MM-dd")
    $s = $d.AddDays(1).ToString("yyyy-MM-dd")
    if ($nobetler.ContainsKey($o) -and $nobetler[$o] -eq $pid) { return $true }
    if ($nobetler.ContainsKey($s) -and $nobetler[$s] -eq $pid) { return $true }
    return $false
}

Write-Host "`nFAZ 1: Tercih Ederim atamalari..."
$tercihler | Where-Object { $_.Tip -eq "Tercih" } | Sort-Object { $_.Tarih } | ForEach-Object {
    $t = $_.Tarih; $pid = $_.PID; $ad = Get-Ad $pid
    if ($nobetler.ContainsKey($t)) { Write-Host "  $t P$pid $ad -> RED (dolu)" -ForegroundColor Red; return }
    if (Test-Ard $pid $t) { Write-Host "  $t P$pid $ad -> RED (ardisik)" -ForegroundColor Red; return }
    $nobetler[$t] = $pid; $nobetSayilari[$pid]++
    Write-Host "  $t P$pid $ad -> KABUL" -ForegroundColor Green
}

Write-Host "`nFAZ 2: Greedy Selection..."
$ayBasi = [datetime]::new($Yil, $Ay, 1)
$gunSayisi = [datetime]::DaysInMonth($Yil, $Ay)

for ($g = 1; $g -le $gunSayisi; $g++) {
    $t = $ayBasi.AddDays($g - 1).ToString("yyyy-MM-dd")
    if ($nobetler.ContainsKey($t)) { continue }
    
    # Siralama: En az nobet, sonra en dusuk rutbe
    $uygun = $personeller | Sort-Object { $nobetSayilari[$_.ID] }, { $_.RutbeID }
    $secildi = $false
    
    foreach ($p in $uygun) {
        if (Test-Ist $p.ID $t) { continue }
        if (Test-Ard $p.ID $t) { continue }
        $nobetler[$t] = $p.ID; $nobetSayilari[$p.ID]++
        $hs = if (Get-HS $t) { "HS" } else { "HI" }
        Write-Host "  $t -> P$($p.ID) $($p.Ad) (N:$($nobetSayilari[$p.ID]) R:$($p.RutbeID)) $hs" -ForegroundColor Cyan
        $secildi = $true
        break
    }
    if (-not $secildi) { Write-Host "  $t -> ATANAMADI!" -ForegroundColor Red }
}

Write-Host "`n======================================================================"
Write-Host "SONUC: Personel Nobet Dagilimi"
Write-Host "======================================================================"
$personeller | Sort-Object { $nobetSayilari[$_.ID] } -Descending | ForEach-Object {
    $c = $nobetSayilari[$_.ID]
    $bar = "#" * $c
    Write-Host ("P{0,-2} {1,-10} R:{2} = {3,2} nobet = {4}" -f $_.ID, $_.Ad, $_.RutbeID, $c, $bar)
}

$toplam = ($nobetSayilari.Values | Measure-Object -Sum).Sum
Write-Host "`nToplam: $toplam nobet, Ortalama: $([math]::Round($toplam / $personeller.Count, 1)) nobet/kisi"
Write-Host "======================================================================`n"
