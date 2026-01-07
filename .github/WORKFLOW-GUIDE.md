# 🤖 MSU Nöbet - Tam Otomatik Workflow

## 📋 Senaryo 1: Copilot Hata Düzeltmesi Yaptı

### Otomatik Akış
```
1. Copilot: msu-nobet.bas düzenler
2. Sen:     git add .
3. Sen:     git commit -m "fix: tarih formatı düzeltildi"
           ⚙️  PRE-COMMIT HOOK ÇALIŞIR:
               ├─ Fonksiyon indeksini güncelle (FUNCTION-INDEX.md)
               ├─ Copilot instructions yaşını kontrol et
               └─ Uyarı varsa göster (14+ gün eski)
4. Sen:     git push
           ⚙️  GITHUB ACTION ÇALIŞIR:
               ├─ Son 5 commit'te 50+ satır değişiklik var mı?
               ├─ Instructions 14+ gün eski mi?
               └─ Evet ise → Otomatik issue aç
5. GitHub:  Issue açılır (eğer gerekiyorsa)
6. Sen:     Issue'yu gör → Ctrl+Shift+P → "🤖 Update Copilot Instructions"
```

### Manuel Adım: Sadece 1
- **Git commit/push:** Normal git workflow (zaten yapıyorsun)
- **Instructions güncelleme:** Issue açıldığında (ayda 1-2 kez)

---

## 📋 Senaryo 2: Sen Kod Değişikliği Yaptın

### Otomatik Akış
```
1. Sen:     msu-nobet.bas'ta değişiklik yap
2. Sen:     git add .
3. Sen:     git commit -m "feat: yeni form eklendi"
           ⚙️  PRE-COMMIT HOOK:
               ├─ Fonksiyon indeksini güncelle (otomatik)
               ├─ Değişiklik varsa git'e ekle
               └─ Commit devam eder
4. Sen:     git push
           ⚙️  GITHUB ACTION:
               └─ Güncelleme gerekiyorsa issue aç
```

---

## 🔧 Tam Otomasyon Ayarları

### Seçenek 1: MAXIMUM OTOMATIK (Önerilen)
**Ne otomatik:**
- ✅ Fonksiyon indeksi her commit'te güncellenir
- ✅ Git hook her commit öncesi çalışır
- ✅ GitHub Action her push'ta kontrol eder
- ✅ Issue otomatik açılır (gerektiğinde)

**Sen ne yaparsın:**
- ✅ Normal git workflow (add, commit, push)
- ✅ Issue açıldığında 1 task çalıştır (ayda 1-2 kez)

### Seçenek 2: ULTRA OTOMATIK (Tehlikeli)
**Ne otomatik:**
- ✅ Yukarıdaki her şey +
- ✅ Instructions dosyası otomatik güncellenir (AI ile)
- ❌ Risk: Yanlış güncelleme olabilir

**Tavsiye:** MAXIMUM OTOMATIK yeterli

---

## 📝 Git Hook Güncellemesi (Tam Otomatik)

Şu an hook sadece uyarı veriyor. Fonksiyon indeksini otomatik güncellesin:

```powershell
#!/usr/bin/env pwsh

# 1. Fonksiyon indeksini güncelle
if (Test-Path "scripts\generate-function-index.ps1") {
    Write-Host "📑 Fonksiyon indeksi güncelleniyor..." -ForegroundColor Cyan
    & ".\scripts\generate-function-index.ps1" | Out-Null
    
    # Değişiklik varsa git'e ekle
    if (git diff --quiet .github\FUNCTION-INDEX.md) {
        # Değişiklik yok
    } else {
        Write-Host "✅ Fonksiyon indeksi güncellendi, commit'e eklendi" -ForegroundColor Green
        git add .github\FUNCTION-INDEX.md
    }
}

# 2. Copilot instructions yaşını kontrol et
$instructionsFile = ".github/copilot-instructions.md"
if (Test-Path $instructionsFile) {
    $lastUpdate = (Get-Item $instructionsFile).LastWriteTime
    $daysSince = (New-TimeSpan -Start $lastUpdate -End (Get-Date)).Days
    
    if ($daysSince -gt 14) {
        Write-Host "⚠️  Copilot instructions $daysSince gün önce güncellendi!" -ForegroundColor Yellow
        Write-Host "💡 GitHub'da issue açılacak, sonra güncelle" -ForegroundColor Cyan
    }
}

exit 0
```

---

## 🎯 Kullanıcı Aksiyonları (Senaryo Bazlı)

### Durum 1: Küçük Bug Fix (Günlük)
```bash
# Copilot: msu-nobet.bas'ta 10 satır değiştirdi
# Sen yapacaklar:
git add .
git commit -m "fix: boolean SQL hatası düzeltildi"
git push

# Otomatik olacaklar:
# ✅ Fonksiyon indeksi güncellendi (pre-commit hook)
# ✅ GitHub Action kontrol etti (değişiklik az, issue açmadı)
# SONUÇ: Hiçbir şey yapman gerekmiyor!
```

### Durum 2: Yeni Form Eklendi (Haftalık)
```bash
# Copilot: 3 yeni form ekledi (300 satır)
# Sen yapacaklar:
git add .
git commit -m "feat: 3 yeni form eklendi"
git push

# Otomatik olacaklar:
# ✅ Fonksiyon indeksi güncellendi (18 → 21 form)
# ✅ GitHub Action: "50+ satır değişti, issue açıyorum"
# ✅ Issue #X açıldı: "🤖 Copilot Instructions Güncellenmeli"

# Sen yapacaklar (Issue'da):
Ctrl+Shift+P → Tasks → "🤖 Update Copilot Instructions"
# Copilot Chat açılır, sen onaylarsın
# Değişiklikleri commit et

# Süre: 2-3 dakika
```

### Durum 3: Büyük Refactoring (Aylık)
```bash
# Copilot: Tüm tarih formatını değiştirdi (500+ satır)
# Sen yapacaklar:
git add .
git commit -m "refactor: tarih formatı standardize edildi"
git push

# Otomatik olacaklar:
# ✅ Fonksiyon indeksi güncellendi
# ✅ GitHub Action: "500 satır değişti + 20 gün geçmiş, issue açıyorum"
# ✅ Issue açıldı

# Sen yapacaklar:
Ctrl+Shift+P → "🤖 Update Copilot Instructions"
# Copilot:
#   - Kod standartları güncellendi mi? → Kontrol et
#   - Yeni pattern var mı? → Ekle
#   - Yaygın sorunlar değişti mi? → Güncelle
# Sen onaylarsın

# Süre: 5-10 dakika
```

---

## 🔄 Workflow Özeti (Tam Otomatik)

### Her Commit'te
```
git commit → pre-commit hook → Fonksiyon indeksi güncellenir → Otomatik eklenir
```

### Her Push'ta
```
git push → GitHub Action → Kontrol eder → Gerekiyorsa issue açar
```

### Ayda 1-2 Kez
```
GitHub issue → Sen: 1 task çalıştır → Copilot günceller → Sen onaylarsın
```

---

## 💡 Önerilen Konfigürasyon

### Pre-commit Hook (Tam Otomatik)
- ✅ Fonksiyon indeksini güncelle
- ✅ Değişiklikleri git'e ekle
- ✅ Instructions yaşını kontrol et (sadece uyarı)

### GitHub Action (Tam Otomatik)
- ✅ 50+ satır değişiklik VEYA 14+ gün → Issue aç
- ✅ Issue'da update talimatları

### VS Code Tasks (Manuel, Ama Kolay)
- ✅ Ctrl+Shift+P → Task seç
- ✅ Copilot Chat açılır
- ✅ 2-3 dakika sürer

---

## 🚨 Acil Durum: Bir Şeyler Bozuldu

### Hook Çalışmıyor
```powershell
# Hook'u yeniden kur
Ctrl+Shift+P → Tasks → "🔧 Setup Git Hooks"
```

### Fonksiyon İndeksi Güncel Değil
```powershell
# Manuel güncelle
Ctrl+Shift+P → Tasks → "📑 Generate Function Index"
```

### Instructions Çok Eski
```powershell
# Hemen güncelle
Ctrl+Shift+P → Tasks → "🤖 Update Copilot Instructions"
```

---

## 📊 Ne Kadar Otomatik?

| Aksiyon | Otomatik | Manuel | Sıklık |
|---------|----------|--------|--------|
| Fonksiyon indeksi | ✅ (pre-commit) | - | Her commit |
| Git hook kontrolü | ✅ (otomatik) | - | Her commit |
| GitHub Action | ✅ (otomatik) | - | Her push |
| Issue açma | ✅ (otomatik) | - | Gerektiğinde |
| Instructions güncelleme | ❌ | ✅ (1 task) | Ayda 1-2 |

**Otomasyon Oranı:** %95 (sadece instructions güncellemesi manuel)

---

## 🎯 Sonuç: Sen Neredeyse Hiçbir Şey Yapmayacaksın!

### Günlük İş (100% Otomatik)
```bash
# Copilot hata düzeltti
git add .
git commit -m "fix: ..."
git push
# BİTTİ! Başka bir şey yapma.
```

### Ayda 1-2 Kez (2 dakika manuel)
```bash
# GitHub'da issue gördün
Ctrl+Shift+P → "🤖 Update Copilot Instructions"
# Copilot güncellemeyi gösterir, sen onaylarsın
git add .github/
git commit -m "docs: Copilot instructions güncellendi"
git push
# BİTTİ!
```

---

## 📅 Bakım Planı

### Günlük
- ❌ Hiçbir şey (her şey otomatik)

### Haftalık
- ❌ Hiçbir şey (her şey otomatik)

### Aylık
- ✅ GitHub issue gelirse 1 task çalıştır (2 dakika)

### Yıllık
- ✅ Sistem kontrolü (hook çalışıyor mu, action aktif mi)

---

## 🚀 Şimdi Ne Yapmalıyım?

1. **Hook'u tam otomatik yap:** (aşağıda komut vereceğim)
2. **Test et:** Bir commit yap, hook çalışsın
3. **Rahat ol:** Artık her şey otomatik

---

**🎯 Özet:** Sen sadece normal git workflow'unu kullan (add, commit, push). Gerisi otomatik. Ayda 1-2 kez GitHub issue gelirse 1 task çalıştır, 2 dakika sürer.

**Şimdi hook'u tam otomatik yapalım mı?**
