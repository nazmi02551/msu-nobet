# 🔍 MSU Nöbet - Fonksiyon İndeksi Oluşturucu

**Otomatik Güncelleme:** Bu script msu-nobet.bas'ı analiz eder ve fonksiyon indeksini oluşturur.

## Kullanım

```powershell
# Indeks oluştur
.\scripts\generate-function-index.ps1

# Çıktı: .github\FUNCTION-INDEX.md
```

---

## Script

```powershell
# generate-function-index.ps1
param(
    [string]$InputFile = "msu-nobet.bas",
    [string]$OutputFile = ".github\FUNCTION-INDEX.md"
)

Write-Host "📊 Fonksiyon indeksi oluşturuluyor..." -ForegroundColor Cyan

# Dosya kontrolü
if (-not (Test-Path $InputFile)) {
    Write-Host "❌ $InputFile bulunamadı!" -ForegroundColor Red
    exit 1
}

# İndeks başlığı
$content = @"
# 📑 MSU Nöbet - Fonksiyon İndeksi

**Otomatik Oluşturuldu:** $(Get-Date -Format "dd MMMM yyyy HH:mm")  
**Kaynak:** $InputFile  
**Toplam Satır:** $((Get-Content $InputFile).Count)

---

## 📊 İstatistikler

"@

# İstatistikler
$lines = Get-Content $InputFile
$totalLines = $lines.Count
$publicSubs = ($lines | Select-String -Pattern '^\s*Public Sub' -AllMatches).Count
$privateSubs = ($lines | Select-String -Pattern '^\s*Private Sub' -AllMatches).Count
$publicFuncs = ($lines | Select-String -Pattern '^\s*Public Function' -AllMatches).Count
$privateFuncs = ($lines | Select-String -Pattern '^\s*Private Function' -AllMatches).Count

$content += @"

| Kategori | Sayı |
|----------|------|
| Toplam Satır | $totalLines |
| Public Sub | $publicSubs |
| Private Sub | $privateSubs |
| Public Function | $publicFuncs |
| Private Function | $privateFuncs |
| **Toplam Fonksiyon** | **$($publicSubs + $privateSubs + $publicFuncs + $privateFuncs)** |

---

## 📍 Fonksiyon Listesi (Satır Numaraları)

"@

# Fonksiyonları bul
$functionPattern = '^\s*(Public|Private)\s+(Sub|Function)\s+(\w+)\s*\('
$lineNumber = 0
$functions = @()

foreach ($line in $lines) {
    $lineNumber++
    if ($line -match $functionPattern) {
        $visibility = $Matches[1]
        $type = $Matches[2]
        $name = $Matches[3]
        
        $functions += [PSCustomObject]@{
            Line = $lineNumber
            Visibility = $visibility
            Type = $type
            Name = $name
            FullSignature = $line.Trim()
        }
    }
}

# Kategorize et
$categories = @{
    'Kurulum' = @('Nobet_Sistemi_Kur', 'Tablolari_Olustur', 'Test_Data_Olustur')
    'Formlar' = @('Form_.*_Yap')
    'Raporlar' = @('Rapor_.*_Yap')
    'Sorgular' = @('Sorgu_.*_Yap')
    'İş Mantığı' = @('Otomatik_Nobet_Planla', 'MD5Hash', 'Nobette_Mi', 'Izinli_Mi', 'Tatil_Gunu_Mu', 'Son_Nobet_Cok_Yakin_Mi')
}

foreach ($category in $categories.Keys) {
    $content += "`n### $category`n`n"
    $content += "| Fonksiyon | Tip | Satır | Erişim |`n"
    $content += "|-----------|-----|-------|--------|`n"
    
    $matchedFunctions = $functions | Where-Object {
        $funcName = $_.Name
        $patterns = $categories[$category]
        $patterns | Where-Object { $funcName -match $_ }
    }
    
    if ($matchedFunctions) {
        foreach ($func in $matchedFunctions | Sort-Object Line) {
            $content += "| $($func.Name) | $($func.Type) | $($func.Line) | $($func.Visibility) |`n"
        }
    } else {
        $content += "| *Kategori fonksiyonu bulunamadı* | - | - | - |`n"
    }
}

# Kategorize edilmemiş fonksiyonlar
$uncategorized = $functions | Where-Object {
    $funcName = $_.Name
    $allPatterns = $categories.Values | ForEach-Object { $_ }
    -not ($allPatterns | Where-Object { $funcName -match $_ })
}

if ($uncategorized) {
    $content += "`n### Diğer Fonksiyonlar`n`n"
    $content += "| Fonksiyon | Tip | Satır | Erişim |`n"
    $content += "|-----------|-----|-------|--------|`n"
    foreach ($func in $uncategorized | Sort-Object Line) {
        $content += "| $($func.Name) | $($func.Type) | $($func.Line) | $($func.Visibility) |`n"
    }
}

# Footer
$content += @"

---

## 🔄 Güncelleme

Bu dosya otomatik oluşturulmuştur. Güncellemek için:

``````powershell
.\scripts\generate-function-index.ps1
``````

Veya VS Code Task:
``````
Ctrl+Shift+P → Tasks: Run Task → 📑 Generate Function Index
``````

---

**🎯 Token-Efficient:** Bu indeks Copilot'ın fonksiyon lokasyonlarını hızlı bulmasını sağlar.
"@

# Dosyaya yaz
$content | Out-File -FilePath $OutputFile -Encoding UTF8
Write-Host "✅ İndeks oluşturuldu: $OutputFile" -ForegroundColor Green
Write-Host "📊 Toplam fonksiyon: $($functions.Count)" -ForegroundColor Cyan
```

---

## VS Code Task Entegrasyonu

Aşağıdaki task'ı `.vscode/tasks.json` dosyasına ekle:

```json
{
  "label": "📑 Generate Function Index",
  "type": "shell",
  "command": "powershell",
  "args": [
    "-NoProfile",
    "-File",
    "scripts\\generate-function-index.ps1"
  ],
  "group": {
    "kind": "build",
    "isDefault": false
  },
  "problemMatcher": [],
  "presentation": {
    "echo": true,
    "reveal": "always",
    "focus": true,
    "panel": "shared"
  }
}
```

---

## Otomatik Güncelleme (Git Hook)

`.git/hooks/pre-commit` dosyasına ekle:

```powershell
# Fonksiyon indeksini güncelle
if (Test-Path "scripts\generate-function-index.ps1") {
    Write-Host "📑 Fonksiyon indeksi güncelleniyor..." -ForegroundColor Cyan
    & ".\scripts\generate-function-index.ps1"
    git add .github\FUNCTION-INDEX.md
}
```

---

## Çıktı Örneği

`.github/FUNCTION-INDEX.md`:
```markdown
# 📑 MSU Nöbet - Fonksiyon İndeksi

**Otomatik Oluşturuldu:** 18 Aralık 2025 16:30
**Kaynak:** msu-nobet.bas
**Toplam Satır:** 3796

## 📊 İstatistikler

| Kategori | Sayı |
|----------|------|
| Toplam Satır | 3796 |
| Public Sub | 35 |
| Private Sub | 12 |
| **Toplam Fonksiyon** | **47** |

## 📍 Fonksiyon Listesi

### Kurulum
| Fonksiyon | Tip | Satır | Erişim |
|-----------|-----|-------|--------|
| Nobet_Sistemi_Kur | Sub | 11 | Public |
| Tablolari_Olustur | Sub | 46 | Public |
| Test_Data_Olustur | Sub | 501 | Public |

### Formlar
| Fonksiyon | Tip | Satır | Erişim |
|-----------|-----|-------|--------|
| Form_Login_Yap | Sub | 747 | Private |
| Form_AnaMenu_Yap | Sub | 876 | Private |
...
```

---

## Avantajları

1. **Otomatik Güncelleme:** Her değişiklikte manuel güncellemeye gerek yok
2. **Token Tasarrufu:** Copilot fonksiyon lokasyonlarını direkt bulur
3. **Hızlı Referans:** Hangi fonksiyonun nerede olduğu net
4. **İstatistikler:** Proje büyüklüğü takibi

---

**🚀 Kurulum:**
```powershell
# Script klasörü oluştur
New-Item -Path "scripts" -ItemType Directory -Force

# Script'i kaydet
# (Yukarıdaki PowerShell kodunu scripts\generate-function-index.ps1 olarak kaydet)

# İlk kez çalıştır
.\scripts\generate-function-index.ps1

# VS Code task ekle (tasks.json'a)
```
