# 🤖 Copilot Yönergeleri Sistemi

MSU Nöbet Yönetim Sistemi için otomatik güncellenen Copilot yönergeleri sistemi kurulumu tamamlandı.

## 📁 Oluşturulan Dosyalar

### 1. `.github/copilot-instructions.md` (20 KB)
Proje için kapsamlı Copilot yönergeleri:
- 📋 Proje Özeti (teknoloji: Access VBA, DAO, Turkish UI)
- 🏗️ Mimari ve Yapı (14 tablo, 18 form, 8 rapor)
- 📊 Veritabanı Şeması (tblPersonel, tblNobetler, tblNobetTipleri, vs.)
- 📐 Kod Standartları (Türkçe isimlendirme, form pattern'leri)
- 🔐 Authentication (TC Kimlik No + MD5 hash)
- 🎨 UI/UX Standartları (Material Design renkleri)
- 🐛 Yaygın Sorunlar ve Çözümler (7 yaygın Access hatası)
- 📞 Bağlam Kurtarma Rehberi (token limit için)

### 2. `.github/prompts/update-instructions.prompt.md` (7.5 KB)
Copilot için güncelleme talimatları:
- 📋 Güncelleme adımları (commit analizi, kategori belirleme)
- ✅ Güncelleme kontrol listesi
- 🎯 Güncelleme kriterleri (ne zaman güncellenmeli)
- 📝 Güncelleme template'i
- 💡 Kullanım ipuçları

### 3. `.github/workflows/update-copilot-instructions.yml` (4 KB)
GitHub Action workflow'u:
- **Tetikleyici:** Her push'ta `msu-nobet.bas` değişikliğinde
- **Kontrol:** Son 5 commit'te 50+ satır değişiklik VEYA 14+ gün güncellemesiz
- **Aksiyon:** Otomatik issue oluşturma (label: `copilot-instructions`)
- **Bildirim:** Issue içinde güncelleme talimatları

### 4. `.vscode/tasks.json` (4.8 KB)
VS Code task'ları:
- **🤖 Update Copilot Instructions:** Copilot Chat'i açar, güncelleme prompt'u ile
- **🔍 Check Instructions Age:** Son güncelleme tarihini kontrol eder
- **📊 VBA File Stats:** msu-nobet.bas istatistikleri (satır, form, fonksiyon sayısı)
- **📝 Recent Changes Summary:** Son 20 commit özeti
- **🔧 Setup Git Hooks:** Pre-commit hook kurulumu

### 5. `.git/hooks/pre-commit` (501 byte)
Git hook - her commit öncesi:
- **Kontrol:** Copilot instructions 14 günden eski mi?
- **Uyarı:** Güncelleme gerekiyorsa sarı renkli uyarı
- **Platform:** PowerShell (Windows compatible)

---

## 🚀 Kullanım

### VS Code Task'ları Çalıştırma
```
Ctrl+Shift+P → Tasks: Run Task → İstenen task'ı seç
```

#### Hızlı Başlangıç
1. **🔍 Check Instructions Age** - Güncellik kontrolü
2. **📊 VBA File Stats** - Proje istatistikleri
3. **🤖 Update Copilot Instructions** - Güncelleme başlat

### Manuel Güncelleme
```bash
# 1. Son değişiklikleri incele
git log --oneline -20

# 2. Task çalıştır
Ctrl+Shift+P → Tasks: Run Task → 🤖 Update Copilot Instructions

# 3. Copilot Chat'te otomatik prompt açılır
# 4. Değişiklikleri onayla ve commit et
```

### Otomatik Sistem
- **GitHub Actions:** Her push'ta otomatik kontrol
- **Git Hook:** Her commit öncesi uyarı
- **Issue Oluşturma:** Güncelleme gerektiğinde otomatik issue

---

## 📋 Güncelleme Kriterleri

| Durum | Aksiyon |
|-------|---------|
| Son 5 commit'te 50+ satır değişiklik | ✅ Issue oluştur |
| 14+ gün güncellemesiz | ⚠️ Uyarı ver |
| 30+ gün güncellemesiz | 🚨 Acil güncelleme |
| Yeni form/tablo eklendi | 📝 Mimari bölümü güncelle |
| Yaygın bug fix | 🐛 Sorunlar bölümüne ekle |

---

## 🎯 Özellikler

### ✅ Otomatikleştirilmiş
- GitHub Actions ile sürekli kontrol
- Otomatik issue oluşturma
- Pre-commit hook ile erken uyarı

### 📝 Dokümantasyon
- Kapsamlı proje yönergeleri (20 KB)
- Access VBA özel pattern'ler
- Türkçe kod standartları
- Yaygın hatalar ve çözümleri

### 🔄 Güncellik
- 14 günlük kontrol periyodu
- Commit bazlı değişiklik takibi
- Token limit için öncelik sırası

### 🛠️ VS Code Entegrasyonu
- 5 hazır task (güncelleme, kontrol, istatistik)
- Copilot Chat direkt entegrasyon
- PowerShell ile Windows uyumlu

---

## 📊 Sistem Mimarisi

```
msu-nobet/
├── .github/
│   ├── copilot-instructions.md          # Ana yönergeler (20 KB)
│   ├── prompts/
│   │   └── update-instructions.prompt.md # Güncelleme prompt'u (7.5 KB)
│   └── workflows/
│       └── update-copilot-instructions.yml # GitHub Action (4 KB)
├── .git/hooks/
│   └── pre-commit                        # Commit hook (501 byte)
├── .vscode/
│   └── tasks.json                        # VS Code task'ları (4.8 KB)
└── msu-nobet.bas                         # Ana VBA kodu (3796 satır)
```

---

## 🔍 Test

### Task'ları Test Et
```bash
# 1. Yaş kontrolü
Ctrl+Shift+P → Tasks: Run Task → 🔍 Check Instructions Age

# 2. İstatistikler
Ctrl+Shift+P → Tasks: Run Task → 📊 VBA File Stats

# 3. Son değişiklikler
Ctrl+Shift+P → Tasks: Run Task → 📝 Recent Changes Summary
```

### Git Hook Test Et
```bash
# Commit dene (hook çalışacak)
git add .github/
git commit -m "test: Hook testi"
# Eğer instructions 14+ gün eskiyse uyarı göreceksin
```

### GitHub Action Test Et
```bash
# Push yap
git push origin main
# GitHub'da Actions sekmesinde workflow'u izle
```

---

## 💡 İpuçları

### Copilot'a Özel Talimat
```
@workspace .github/copilot-instructions.md dosyasını oku ve 
Access VBA projesine özel standartları uygula
```

### Token Limiti Durumunda
```
@workspace .github/copilot-instructions.md dosyasındaki 
"Bağlam Kurtarma Rehberi" bölümüne göre özet bilgiyi göster
```

### Yeni Fonksiyon Eklendiğinde
```
@workspace .github/copilot-instructions.md dosyasını güncelle:
- Satır numaralarını yenile
- Yeni fonksiyonu ilgili bölüme ekle
- Son güncelleme tarihini bugüne çek
```

---

## 🎓 Eğitim

### Yeni Geliştirici İçin
1. `.github/copilot-instructions.md` dosyasını oku (20 KB)
2. Proje mimarisini anla (14 tablo, 18 form, 8 rapor)
3. Kod standartlarını öğren (Türkçe isimlendirme, form pattern'leri)
4. Yaygın hataları bil (7 yaygın Access hatası)

### Copilot Kullanımı
- `@workspace` ile proje geneli yönergeler
- Tarih formatı sorununda: `.github/copilot-instructions.md → Yaygın Sorunlar → 3. Tarih Söz Dizimi Hatası`
- Form oluşturma: `.github/copilot-instructions.md → Kod Standartları → Form Oluşturma Standardı`

---

## 📅 Bakım Planı

### Günlük
- ❌ Otomatik (GitHub Actions + Git Hook)

### Haftalık
- ✅ Task ile yaş kontrolü: `🔍 Check Instructions Age`

### Aylık
- ✅ Kapsamlı güncelleme: `🤖 Update Copilot Instructions`
- ✅ Satır numaralarını kontrol et
- ✅ Yeni pattern'leri ekle

---

## 🚀 Sonraki Adımlar

### 1. Git Push
```bash
git add .github/ .vscode/ .git/hooks/
git commit -m "📝 docs: Copilot yönergeleri sistemi kuruldu"
git push origin main
```

### 2. GitHub'da Kontrol
- Actions sekmesinde workflow'u kontrol et
- İlk push sonrası issue oluşabilir (normal)

### 3. VS Code'da Test
- `Ctrl+Shift+P` → Tasks → Tüm task'ları dene
- Copilot Chat ile yönergeleri test et

### 4. Dokümantasyonu Oku
- `.github/copilot-instructions.md` - Ana yönergeler
- `.github/prompts/update-instructions.prompt.md` - Güncelleme rehberi

---

## 📞 Destek

**Sorun mu var?**
- Issue aç: Label `copilot-instructions`
- Task çalıştır: `🔍 Check Instructions Age`
- Dokümana bak: `.github/copilot-instructions.md`

**Güncelleme gerekiyor mu?**
- Otomatik: GitHub Actions issue oluşturacak
- Manuel: Task çalıştır `🤖 Update Copilot Instructions`

---

✅ **Sistem kurulumu tamamlandı!**  
🎯 **Hedef:** Copilot'ın her zaman güncel bilgiye sahip olması  
📅 **Kontrol:** 14 günde bir otomatik  
🔄 **Güncelleme:** 1 task ile kolay  

**🚀 İyi çalışmalar!**

<!-- Test: Hook testi 16:41:47 -->
