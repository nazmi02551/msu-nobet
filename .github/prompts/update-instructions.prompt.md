# 🔄 Copilot Instructions Güncelleme Rehberi

**Amaç:** `.github/copilot-instructions.md` dosyasını son değişikliklere göre güncellemek.

---

## 📋 Güncelleme Adımları

### 1️⃣ Son Değişiklikleri Analiz Et

Aşağıdaki komutu çalıştır ve son 20 commit'i incele:
```bash
git log --oneline -20 --pretty=format:"%h %ad %s" --date=short
```

**Kontrol Listesi:**
- Hangi dosyalarda değişiklik var?
- Yeni fonksiyonlar/formlar eklendi mi?
- Mevcut pattern'ler değişti mi?
- Bug fix'ler yaygın sorunlar listesine eklenmeli mi?

### 2️⃣ Değişen Kategorileri Belirle

| Kategori | Güncelleme Gerekir Mi? | Kontrol Yöntemi |
|----------|------------------------|-----------------|
| 📋 **Proje Özeti** | Yeni özellik eklendiyse | Temel özellikler bölümüne bak |
| 🏗️ **Mimari** | Yeni form/rapor/tablo eklendiyse | Tablolar listesi, form sayısı |
| 📐 **Kod Standartları** | Yeni pattern kullanıldıysa | Yeni kod yapıları, best practice'ler |
| 🔐 **Güvenlik** | Yetkilendirme değiştiyse | Login akışı, rol sistemi |
| 🎨 **UI/UX** | Form tasarımı değiştiyse | Renk paleti, layout pattern'leri |
| 🐛 **Yaygın Sorunlar** | Bug fix commitliyse | "fix:" ile başlayan commit'ler |
| 📊 **Veritabanı Şeması** | Tablo değişikliği varsa | CREATE TABLE statement'ları |

### 3️⃣ Güncelleme Örnekleri

#### Yeni Form Eklendi
```markdown
## Değişiklik
- Commit: "feat: frmNobetDegisimTalepleri eklendi"

## Güncelleme
📋 Proje Özeti → Temel Özellikler:
+ - 🔄 Nöbet değişim talepleri

🏗️ Mimari → VBA Modül Yapısı:
+ 3. **Form Oluşturma Fonksiyonları** (satır 741-2700)  # Satır numarası güncellendi
+    - 19 form (Login, Ana Menü, Admin Dashboard, **Nöbet Değişim**, vs.)
```

#### Yaygın Bug Fix
```markdown
## Değişiklik
- Commit: "fix: ComboBox RowSource AfterUpdate'te NullPointerException"

## Güncelleme
🐛 Yaygın Sorunlar ve Çözümler → Yeni Madde:
### 8. "Object Required" Hatası ComboBox'ta
**Sebep:** `RowSource` set etmeden önce ComboBox null olabilir
**Çözüm:**
'''vb
If Not IsNull(Me.cmbPersonel) Then
    Me.cmbPersonel.RowSource = "SELECT..."
End If
'''
```

#### Tarih Güncellemesi
```markdown
## Her Güncellemede Mutlaka Değiştir
**Son Güncelleme:** 18 Aralık 2025  →  [Bugünün Tarihi]
```

---

## ✅ Güncelleme Kontrol Listesi

Güncelleme yapmadan önce bu soruları sor:

### Genel
- [ ] Son güncelleme tarihi 14 günden eski mi?
- [ ] Son 20 commit'te önemli değişiklik var mı?

### Kod Değişiklikleri
- [ ] Yeni tablo eklendi mi? → Veritabanı Şeması güncelle
- [ ] Yeni form/rapor eklendi mi? → Mimari bölümü güncelle
- [ ] Yeni fonksiyon eklendi mi? → Satır numaraları güncelle
- [ ] Kod standardı değişti mi? → Kod Standartları bölümü güncelle

### Bug Fix'ler
- [ ] Kritik bug çözüldü mü? → Yaygın Sorunlar'a ekle
- [ ] Workaround bulundu mu? → Best Practice'lere ekle

### Mimari Değişiklikler
- [ ] Klasör yapısı değişti mi? → Dosya Organizasyonu güncelle
- [ ] Yeni pattern kullanılıyor mu? → Pattern bölümü güncelle

---

## 🎯 Güncelleme Kriterleri

### ✅ Güncellenmeli
- **Yeni feature:** Form, rapor, tablo, fonksiyon
- **Breaking change:** Pattern değişikliği, API değişimi
- **Yaygın bug:** 2+ kişi aynı hatayı raporladıysa
- **Yeni kural:** Kod standardı, isimlendirme kuralı
- **14 gün geçti:** Son güncelleme 14 günden eskiyse

### ❌ Güncellenmemeli
- **Typo fix:** Küçük yazım hataları
- **Comment güncellemesi:** Sadece yorum değişikliği
- **Whitespace değişimi:** Formatlama
- **Test data:** Test verisi ekleme/çıkarma

---

## 📝 Güncelleme Formatı

### Başlık Güncelleme
```markdown
**Son Güncelleme:** [Tarih]
**Proje Tipi:** Microsoft Access VBA Uygulaması
**Dil:** Türkçe
```

### Bölüm Güncelleme
```markdown
## 📋 Proje Özeti

### Temel Özellikler
- 🔐 TC Kimlik No ile login
- 👥 Rol bazlı yetkilendirme
+ - 🆕 YENİ ÖZELLİK AÇIKLAMASI  # '+' ile işaretle
- ~~❌ KALDIRILDI~~  # '~~' ile işaretle
```

### Kod Örneği Güncelleme
````markdown
```vb
' ❌ ESKİ YÖNTEM (artık kullanılmıyor)
OldFunction()

' ✅ YENİ YÖNTEM (önerilen)
NewFunction()
```
````

---

## 🔍 Hangi Dosyaları İncele?

### Değişiklik Analizi İçin
```bash
# Son 20 commit'te değişen dosyalar
git diff --name-only HEAD~20..HEAD

# Access VBA projesinde sadece 1 dosya var
# msu-nobet.bas - bu dosyayı incele
```

### Satır Numarası Güncellemeleri İçin
```bash
# Fonksiyon tanımlarını bul
grep -n "^Private Sub\|^Public Sub\|^Private Function\|^Public Function" msu-nobet.bas

# Örnek çıktı:
# 11:Public Sub Nobet_Sistemi_Kur()
# 46:Public Sub Tablolari_Olustur()
# 747:Private Sub Form_Login_Yap()
```

**Not:** Satır numaraları sık değişir, her büyük güncelleme sonrası kontrol et.

---

## 🚀 Hızlı Güncelleme Template'i

Aşağıdaki template'i kopyalayarak her güncellemede kullan:

```markdown
# Güncelleme Özeti - [Tarih]

## Değiştirilen Bölümler
- [ ] Proje Özeti
- [ ] Mimari ve Yapı
- [ ] Kod Standartları
- [ ] UI/UX Standartları
- [ ] Yaygın Sorunlar
- [ ] Veritabanı Şeması

## Eklenen İçerik
1. **[Bölüm Adı]**
   - Eklenen: [Açıklama]
   - Sebep: [Commit/Issue ref]

2. **[Bölüm Adı]**
   - Eklenen: [Açıklama]
   - Sebep: [Commit/Issue ref]

## Çıkarılan İçerik
- [Hangi bölümden ne çıkarıldı]

## Satır Numarası Güncellemeleri
- Nobet_Sistemi_Kur: 11 → [yeni satır]
- Form_Login_Yap: 747 → [yeni satır]
- [vs...]

## Kontrol Edildi
- [x] Tarih güncellendi
- [x] Satır numaraları doğru
- [x] Kod örnekleri geçerli
- [x] Türkçe karakter kontrolü
- [x] Link'ler çalışıyor
```

---

## 💡 İpuçları

### Copilot'a Yönlendirme
Güncelleme yaparken şu prompt'u kullan:
```
@workspace .github/copilot-instructions.md dosyasını güncelle:
1. Son 20 commit'i analiz et
2. Yeni formlar/fonksiyonlar ekle
3. Satır numaralarını güncelle
4. Yaygın sorunlara yeni bug fix'leri ekle
5. Son güncelleme tarihini bugüne çek

Sadece değişen bölümleri göster, tüm dosyayı yeniden yazma.
```

### Diff Görüntüleme
```bash
# Copilot instructions son değişiklik
git diff HEAD~1 .github/copilot-instructions.md

# Son 10 commit'te msu-nobet.bas değişiklikleri
git log -p -10 msu-nobet.bas
```

### Token Tasarrufu
- ❌ Tüm dosyayı yeniden yazma
- ✅ Sadece değişen bölümleri göster
- ✅ `replace_string_in_file` kullan
- ✅ Multi-replace ile toplu değişiklik

---

## 📊 Güncelleme Sıklığı

| Durum | Güncelleme Gerekli |
|-------|-------------------|
| Her gün 1-2 commit | Haftalık kontrol |
| Büyük feature merge | Hemen güncelle |
| Bug fix | Kritikse güncelle |
| 14 gün geçti | Mutlaka güncelle |
| 30 gün geçti | **ACİL** güncelle |

---

## ✨ Sonuç

Bu prompt dosyasını kullanarak `.github/copilot-instructions.md`'yi güncel tut. Her büyük değişiklik sonrası çalıştır, minor değişikliklerde haftalık kontrol yap.

**🎯 Hedef:** Copilot'ın her zaman güncel bilgiye sahip olması, token limit durumunda doğru özet bilgiye erişebilmesi.
