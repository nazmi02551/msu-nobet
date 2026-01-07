# MSU Nöbet - Modül Yapısı

**Son Güncelleme:** 2026-01-03

## 📁 Modüller

| Modül | Fonksiyon | Açıklama |
|-------|-----------|----------|
| mod_Global.bas | - | Global değişkenler (gKullaniciID, gRol, vb) |
| mod_Helpers.bas | 28 | Yardımcı fonksiyonlar (Sil_Nesne, LogError, vb) |
| mod_Tables.bas | 1 | Tablo oluşturma (Tablolari_Olustur) |
| mod_Queries.bas | 1 | Sorgu oluşturma (Sorgulari_Olustur) |
| mod_Forms.bas | 46 | Form oluşturma fonksiyonları |
| mod_Reports.bas | 9 | Rapor oluşturma fonksiyonları |
| mod_Business.bas | 12 | İş mantığı (planlama, hash, vb) |
| mod_Main.bas | 2 | Ana kurulum, test verileri |

## 🔧 Kullanım

### Düzenleme Yapma (Copilot ile)
```
1. İlgili modülü belirt: "mod_Forms.bas'taki Form_Login_Yap düzelt"
2. Copilot sadece o modülü okur/düzenler
3. Birleştirme: Tasks → 📦 Merge Modules
```

### Manuel Düzenleme
```powershell
# 1. Modülü düzenle
code modules/mod_Forms.bas

# 2. Birleştir
powershell -File scripts/merge-modules.ps1

# 3. Kontrol et
powershell -File scripts/syntax-scan.ps1
```

### Access'e Import
1. `msu-nobet.bas` dosyasını Access VBA Editor'e import et
2. `Nobet_Sistemi_Kur()` çalıştır

## ⚠️ Önemli Kurallar

1. **msu-nobet.bas MANUEL DÜZENLENMEMELİ!**
2. Tüm değişiklikler `modules/` klasöründe yapılır
3. Değişiklik sonrası `merge-modules.ps1` çalıştırılmalı
4. Birleştirme sırası önemli (bağımlılıklar)

## 🔄 Senkronizasyon

```
modules/*.bas  ──(merge)──►  msu-nobet.bas
    ↑                              │
    │                              ▼
    └────(split)────────────  [ilk kurulum]
```

- **split-modules.ps1**: Ana dosyadan modüller oluşturur (sadece ilk seferde)
- **merge-modules.ps1**: Modüllerden ana dosya oluşturur (her değişiklikte)
