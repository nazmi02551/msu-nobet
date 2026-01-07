# 📚 MSU Nöbet - Hızlı Referans Kılavuzu

**Token-Efficient Cheatsheet** - En sık kullanılan bilgiler

---

## 🎯 Proje Özeti (1 Satır)
Access VBA, 3796 satır, 14 tablo, 18 form, Türkçe, tarih='mm/dd/yyyy', Save-Rename-Open pattern

---

## 📍 Fonksiyon Lokasyonları (Satır Numaraları)

### Kurulum & Test
```
Nobet_Sistemi_Kur()          : 11-45
Tablolari_Olustur()          : 46-500
Test_Data_Olustur()          : 501-740
```

### Formlar (18 adet: 741-2500)
```
Form_Login_Yap()                    : 747-875
Form_AnaMenu_Yap()                  : 876-1050
Form_AdminDashboard_Yap()           : 1051-1200
Form_PersonelYonetimi_Yap()         : 1201-1330
Form_NobetTipleriYonetimi_Yap()     : 1331-1470
Form_NobetTipleriGrupKisiSayisi_Yap(): 1471-1510
Form_NobetGrubuAtama_Yap()          : 1511-1686
Form_RutbeYonetimi_Yap()            : 1687-1772
Form_NobetPlanlama_Yap_Tam()        : 1773-1962
Form_ManuelNobetPlanlama_Yap()      : 1963-2093
Form_PersonelIzin_Yap()             : 2094-2217
Form_TatilGunleri_Yap()             : 2218-2365
Form_KisiselNobet_Yap()             : 2366-2448
Form_RaporGosterim_Yap()            : 2449-2500
```

### Raporlar (8 adet: 2501-2950)
```
Rapor_AylikNobetListesi_Yap()   : 2501-2650
Rapor_PersonelIstatistik_Yap()  : 2651-2775
Rapor_NobetDagilimi_Yap()       : 2776-2850
[Diğer raporlar...]             : 2851-2950
```

### Sorgular (10 adet: 2951-3200)
```
Sorgu_PersonelNobetIstatistik_Yap() : 2951-3050
[Diğer sorgular...]                  : 3051-3200
```

### İş Mantığı (3401-3796)
```
Otomatik_Nobet_Planla_Guncel()  : 3413-3683
MD5Hash()                       : 3684-3705
Nobette_Mi()                    : 3580-3592
Izinli_Mi()                     : 3593-3605
Tatil_Gunu_Mu()                 : 3606-3618
Son_Nobet_Cok_Yakin_Mi()        : 3619-3645
```

---

## ⚡ Kritik Pattern'ler

### Form Oluşturma (ZORUNLU SIRA)
```vb
' 1. Oluştur
Set frm = CreateForm
temp = frm.Name

' 2. Kaydet-Kapat-Rename
DoCmd.Save acForm, temp
DoCmd.Close acForm, temp
DoCmd.Rename "frmXXX", acForm, temp

' 3. Design modunda aç
DoCmd.OpenForm "frmXXX", acDesign
Set frm = Forms("frmXXX")

' 4. Şimdi properties yazılabilir
frm.Caption = "BAŞLIK"

' 5. Header/Footer ekle
DoCmd.RunCommand acCmdFormHdrFtr

' 6. Kontroller ekle
Set ctl = CreateControl(...)

' 7. VBA kodu ekle
Set mdl = frm.Module
mdl.InsertText strCode

' 8. Kaydet
DoCmd.Close acForm, "frmXXX", acSaveYes
```

### Tarih Kullanımı (HAYATI)
```vb
' ❌ ASLA
"VALUES (#" & tarih & "#)"

' ✅ HER ZAMAN
"VALUES ('" & Format(tarih, "mm/dd/yyyy") & "')"
```

### Boolean SQL
```vb
' ❌ ASLA
"VALUES (" & Me.chkAktif & ")"

' ✅ HER ZAMAN
"VALUES (" & IIf(Me.chkAktif, -1, 0) & ")"
```

### String Concat (Form VBA İçinde)
```vb
' Runtime değişken
strCode = strCode & "...WHERE Ad LIKE '*"" & strArama & ""*'..." & vbCrLf
'                                           ^^           ^^ Escape et
```

---

## 🐛 Yaygın Hatalar (Hızlı Çözüm)

| Error | Çözüm |
|-------|-------|
| **3022** Duplicate key | Primary key kontrolü ekle |
| **3075** SQL syntax | Tarih formatı: `'mm/dd/yyyy'` |
| **2467** Property read-only | Save-Rename-Open pattern |
| **Ambiguous name** | Duplicate fonksiyon, sil |
| **Variable not defined** | `""` ile escape, runtime concat |
| **Tarih söz dizimi** | `'mm/dd/yyyy'` kullan, `#` değil |
| **Boolean SQL hata** | `IIf(check, -1, 0)` |

---

## 📊 Veritabanı (14 Tablo)

### Ana Tablolar
- **tblPersonel:** PersonelID, TCNo(11), Ad, Soyad, YetkiTipi, SifreHash, SifreSalt
- **tblNobetler:** NobetID, NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, Durum
- **tblNobetTipleri:** NobetTipiID, TipAdi, ZorlukSeviyesi, GrupKisiSayisi
- **tblNobetGruplari:** GrupID, NobetTipiID, PersonelID, Yil, Ay (UNIQUE: Tip+Personel+Yil+Ay)

### Kural
1 personel her ay sadece 1 gruba atanabilir

---

## 🎨 UI Standartları

### Renkler (Material Design)
```vb
RGB(103, 58, 183)  ' Purple - Header
RGB(76, 175, 80)   ' Green - KAYDET
RGB(33, 150, 243)  ' Blue - YENİ
RGB(244, 67, 54)   ' Red - SİL
```

### Control Prefix
- `txt` TextBox, `cmb` ComboBox, `lst` ListBox
- `btn` Button, `chk` CheckBox, `lbl` Label

### Boyutlar (Twips)
```vb
frm.Width = 12000
frm.Section(acDetail).Height = 7000
frm.Section(acHeader).Height = 800
```

---

## 🔐 Login & Güvenlik

```vb
' Login: TC Kimlik No (11 haneli)
' Şifre: MD5(salt & password & salt)
' Roller: Admin, Planlayıcı, Personel
' Global: gKullaniciID, gRol, gPersonelID, gKullaniciAdi
```

### Test Hesapları
- Admin: TC `10000000100`, Şifre `1234`
- Planlayıcı: TC `10000000101`, Şifre `1234`
- Personel: TC `10000000104`, Şifre `1234`

---

## 📝 İsimlendirme (Türkçe)

- **Tablolar:** `tblPersonel`, `tblNobetler`
- **Formlar:** `frmLogin`, `frmNobetPlanlama`
- **Raporlar:** `rptAylikNobetListesi`
- **Sorgular:** `qryPersonelNobetIstatistik`
- **Değişkenler:** camelCase (personelID, nobetTarihi)
- **Global:** `g` prefix (gKullaniciID)

---

## 🚨 Acil Durum Komutları

```vb
' Tüm formları yeniden oluştur
Nobet_Sistemi_Kur()

' Test verisi ekle
Test_Data_Olustur()

' Tablolar sıfırdan
Tablolari_Olustur()
```

---

**🎯 Bu dosya token-efficient - Copilot'a "@workspace QUICK-REFERENCE.md" ile sor**

**Son Güncelleme:** 18 Aralık 2025  
**Dosya Boyutu:** ~3 KB (instructions.md'nin 1/7'si)
