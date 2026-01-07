# 🎯 MSU Nöbet Sistemi - Copilot Yönergeleri

**Son Güncelleme:** 1 Ocak 2026  
**Proje Tipi:** Microsoft Access VBA Uygulaması  
**Dil:** Türkçe (UI, yorumlar, değişken isimleri)  
**Durum:** Production-ready (11 kritik bug düzeltildi)

---

## 📋 Proje Özeti

**MSU Nöbet Yönetim Sistemi** - Personel nöbet çizelgesi planlama ve yönetimi için Access VBA tabanlı veritabanı uygulaması.

### Teknoloji Stack
- **Platform:** Microsoft Access 2019+
- **Dil:** VBA (Visual Basic for Applications)
- **Veritabanı:** Access Database Engine (ACE)
- **Data Access:** DAO (Data Access Objects)
- **UI:** Programatik Access Forms ve Reports

### Temel Özellikler
- 🔐 TC Kimlik No ile login (11 haneli)
- 👥 Rol bazlı yetkilendirme (Admin, Planlayıcı, Personel)
- 📅 Otomatik nöbet planlama algoritması V2 (weighted round-robin)
- 🗓️ Manuel nöbet atama
- 📊 Nöbet raporlama ve istatistikler
- 🚫 İzin/tatil günleri yönetimi (resmi tatiller otomatik)
- 🔄 Nöbet değişim talepleri
- 📈 Real-time dashboard ve KPI kartları

---

## 🏗️ Mimari ve Yapı

### Dosya Organizasyonu
```
msu-nobet/
├── msu-nobet.bas           # Ana VBA dosyası (tam versiyon, ~6500 satır)
├── modules/                # Modüler VBA dosyaları (token tasarrufu için)
│   ├── mod_Main.bas        # Ana kurulum, global değişkenler (2 fonksiyon)
│   ├── mod_Tables.bas      # Tablo oluşturma (10 fonksiyon)
│   ├── mod_Forms.bas       # Form oluşturma (46 fonksiyon)
│   ├── mod_Reports.bas     # Rapor oluşturma (varsa)
│   ├── mod_Business.bas    # İş mantığı - planlama, hash (14 fonksiyon)
│   ├── mod_Helpers.bas     # Yardımcı fonksiyonlar (27 fonksiyon)
│   └── README.md           # Modül kullanım kılavuzu
├── .github/
│   ├── copilot-instructions.md
│   ├── SYNTAX-SCAN.md      # Otomatik syntax tarama raporu
│   ├── FUNCTION-INDEX.md   # Fonksiyon indeksi (99 fonksiyon)
│   ├── COMPREHENSIVE-INDEX.md # Kapsamlı proje indeksi
│   ├── CONSISTENCY-CHECK.md # Tutarlılık kontrol raporu
│   ├── prompts/
│   │   └── update-instructions.prompt.md
│   └── workflows/
│       └── update-copilot-instructions.yml
├── scripts/
│   ├── syntax-scan.ps1             # VBA syntax tarayıcı
│   ├── vba-consistency-check.ps1   # Tutarlılık kontrolü
│   ├── split-modules.ps1           # Modül ayırma scripti
│   ├── generate-function-index.ps1  # Fonksiyon indeks oluşturucu
│   └── generate-comprehensive-index.ps1 # Kapsamlı indeks
└── .vscode/
    └── tasks.json
```

### 🚀 TOKEN TASARRUFU İÇİN MODÜLER YAPI

**Copilot'a görev verirken:**
- Sadece ilgili modülü belirt: "mod_Forms.bas'taki Form_Login_Yap fonksiyonunu düzelt"
- Veya satır aralığı ver: "msu-nobet.bas satır 2000-2100 arası"
- FUNCTION-INDEX.md'den satır numarası bul

**Modül İçerikleri:**
| Modül | Fonksiyon | Açıklama |
|-------|-----------|----------|
| mod_Main.bas | 2 | Nobet_Sistemi_Kur, global değişkenler |
| mod_Tables.bas | 10 | Tablo oluşturma fonksiyonları |
| mod_Forms.bas | 46 | Form oluşturma (Login, Menü, Dashboard vb) |
| mod_Business.bas | 14 | Planlama, hash, nöbet mantığı |
| mod_Helpers.bas | 27 | Yardımcı fonksiyonlar (Sil_Nesne, LogError vb) |

---

## 🐛 SON YAPILAN DÜZELTMELER (1 Ocak 2026)

### Düzeltilen 11 Kritik Hata:

1. **✅ Rapor SQL Söz Dizimi** - LEFT JOIN parantez hatası (rptPersonelNobetKarnesi, rptBugunkuNobetciler)
2. **✅ Rapor Adı Hatası** - `rptGulnlukNobetciListesi` → `rptGunlukNobetciListesi`
3. **✅ Sub or Function Not Defined** - `Ensure_frmNobetDegisimTalepOlustur()` fonksiyonu eklendi
4. **✅ Block If Without End If** - frmPersonelIzin Form_Load düzeltildi
5. **✅ Kişisel Nöbet #Ad? Hatası** - DLookup/DCount syntax düzeltildi (DMax, DMin kullanımı)
6. **✅ Tercihlerim Formu Parametre** - Unbound form yapıldı, DefaultValue eklendi
7. **✅ Nöbet Grubu Atama** - TÜMÜNÜ EKLE/ÇIKAR butonları ve VBA handler eklendi
8. **✅ Nöbet Onaylama Butonu** - Ana menüye handler eklendi
9. **✅ Dashboard Bugünkü Nöbetçiler** - ListBox RecordSource doğrudan SQL'e çevrildi
10. **✅ Resmi Tatiller** - Yıllık tatil sistemi aktif (6 tatil otomatik, bayramlar manuel)
11. **✅ Test Veri Yükleme** - Tarih ve Boolean format hataları düzeltildi

---

## 📊 Veritabanı Şeması

### Temel Tablolar

#### 1. tblPersonel (Ana Tablo)
```vb
PersonelID COUNTER PRIMARY KEY
TCNo TEXT(11)              ' Login username
Ad TEXT(50)
Soyad TEXT(50)
Sinif TEXT(20)             ' MSÜ Sınıf bilgisi
RutbeID LONG               ' FK → tblRutbe
GörevYeri TEXT(100)
SifreHash TEXT(255)        ' MD5 hash
SifreSalt TEXT(50)         ' Salt değeri
YetkiTipi TEXT(30)         ' Admin, Planlayıcı, Personel
Aktif YESNO
SonGirisTarihi DATETIME
SonNobetTarihi DATETIME
KayitTarihi DATETIME
```

#### 2. tblNobetTipleri
```vb
NobetTipiID COUNTER PRIMARY KEY
TipAdi TEXT(100)           ' Örn: "Sabah Nöbeti", "Gece Nöbeti"
ZorlukSeviyesi LONG        ' 1-5 arası
GrupKisiSayisi LONG        ' Grup başına personel sayısı
DevamlıMı YESNO            ' Resmi tatillerde devam eder mi?
ResmiTatildeNobetVar YESNO ' YENİ: Resmi tatil nöbet kontrolü
Aciklama MEMO
Aktif YESNO
```

#### 3. tblNobetler (Nöbet Çizelgesi)
```vb
NobetID COUNTER PRIMARY KEY
NobetTipiID LONG           ' FK → tblNobetTipleri
PersonelID LONG            ' FK → tblPersonel
NobetTarihi DATETIME       ' Nöbet günü
HaftaSonuMu YESNO
Durum TEXT(30)             ' Planlandı, Onaylandı, Tamamlandı, İptal
OlusturmaTarihi DATETIME
OlusturanKullaniciID LONG
```

#### 4. tblNobetGruplari (Ay Bazlı Grup Atamaları)
```vb
GrupID COUNTER PRIMARY KEY
NobetTipiID LONG
PersonelID LONG
Yil LONG
Ay LONG                    ' 1-12
UNIQUE INDEX: (NobetTipiID, PersonelID, Yil, Ay)
```

**Kural:** 1 personel her ay sadece 1 gruba atanabilir.

### Destek Tabloları
- `tblRutbe` - Rütbe listesi
- `tblNobetDegisimTalepleri` - Nöbet değişim talepleri
- `tblYazilmayacaklar` - İzin/yazılmayacak günler
- `tblNobetGruplariIzinliGunler` - Grup tatil günleri
- `tblPersonelNobetIstemedigiGunler` - Tercih edilmeyen günler
- `tblPersonelNobetPuanlari` - Puan sistemi
- `tblBildirimler` - Sistem bildirimleri
- `tblSistemAyarlari` - Ayarlar (MinNobetArasi, MaxArdisikNobet vs.)
- `tblLog` - İşlem logları
- `tblPersonelAktifPasif` - Aktiflik geçmişi

---

## 📐 Kod Standartları

### Dil ve İsimlendirme
- **UI Dili:** Türkçe (form başlıkları, buton isimleri, mesajlar)
- **Değişken İsimleri:** Türkçe (örn: `personelID`, `nobetTarihi`, `zorlukSeviyesi`)
- **Yorum Dili:** Türkçe
- **Karakter Seti:** UTF-8, Türkçe karakterler (`ğ`, `ü`, `ş`, `ı`, `ö`, `ç`, `Ğ`, `Ü`, `Ş`, `İ`, `Ö`, `Ç`)

### İsimlendirme Kuralları

#### Tablolar
- Prefix: `tbl`
- PascalCase, Türkçe
- Örnek: `tblPersonel`, `tblNobetTipleri`, `tblYazilmayacaklar`

#### Formlar
- Prefix: `frm`
- PascalCase
- Örnek: `frmLogin`, `frmNobetPlanlama`, `frmPersonelYonetimi`

#### Raporlar
- Prefix: `rpt`
- PascalCase
- Örnek: `rptAylikNobetListesi`, `rptPersonelIstatistik`

#### Sorgular
- Prefix: `qry`
- PascalCase
- Örnek: `qryPersonelNobetIstatistik`, `qryAylikNobetOzet`

#### Kontroller (Form/Report)
- **TextBox:** `txt` (örn: `txtAd`, `txtTCNo`)
- **ComboBox:** `cmb` (örn: `cmbNobetTipi`, `cmbPersonel`)
- **ListBox:** `lst` (örn: `lstAtanmamis`, `lstAtanmis`)
- **Button:** `btn` (örn: `btnKaydet`, `btnYeniKayit`, `btnSil`)
- **CheckBox:** `chk` (örn: `chkAktif`, `chkHaftaSonu`)
- **Label:** `lbl` (opsiyonel, genelde kullanılmaz)

#### Değişkenler
- **Lokal:** camelCase (örn: `personelID`, `nobetTarihi`, `zorlukSeviyesi`)
- **Global:** `g` prefix (örn: `gKullaniciID`, `gRol`, `gPersonelID`)
- **Sabitler:** UPPER_SNAKE_CASE (kullanım az)

### Form Oluşturma Standardı

**Zorunlu Pattern:**
```vb
Private Sub Form_XXX_Yap()
    Dim fName As String: fName = "frmXXX"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    ' 1. Form oluştur
    Set frm = CreateForm
    temp = frm.Name
    
    ' 2. Kaydet ve kapat
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    
    ' 3. Yeniden adlandır
    DoCmd.Rename fName, acForm, temp
    
    ' 4. Design modunda aç (properties yazılabilir)
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    ' 5. Properties ayarla
    frm.Caption = "FORM BAŞLIĞI"
    frm.AutoCenter = True
    ' ...
    
    ' 6. Header/Footer ekle
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    ' ...
    
    ' 7. Kontroller oluştur
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , x, y, width, height)
    ctl.Name = "txtXXX"
    ' ...
    
    ' 8. VBA kodu ekle
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnXXX_Click()" & vbCrLf
    ' ...
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' 9. Kaydet ve kapat
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ✓ frmXXX oluşturuldu"
End Sub
```

**Kritik Kurallar:**
- ❌ `CreateForm` hemen sonra properties **yazılamaz** (read-only)
- ✅ Save → Rename → OpenForm acDesign → sonra yazılabilir
- ✅ Header/Footer için `DoCmd.RunCommand acCmdFormHdrFtr` **zorunlu**
- ✅ Rapor Header/Footer için `DoCmd.RunCommand acCmdReportHdrFtr`

### SQL Standartları

#### Access SQL Tarihleri
```vb
' ❌ YANLIŞ
db.Execute "INSERT INTO tblNobetler (NobetTarihi) VALUES (#" & Me.txtTarih & "#)"

' ✅ DOĞRU
db.Execute "INSERT INTO tblNobetler (NobetTarihi) VALUES ('" & Format(Me.txtTarih, "mm/dd/yyyy") & "')"
```

**Kurallar:**
- Tarih için `'` kullan, `#` değil
- Tarih formatı: `mm/dd/yyyy` (Access SQL standardı)
- Boolean: `-1` (True), `0` (False)
- String concat: `""` ile escape et (`""Ad"" & ' ' & ""Soyad""`)

#### CREATE TABLE (Access SQL)
```vb
' ❌ YANLIŞ (SQL Server syntax)
CREATE TABLE tbl (
    ID AUTOINCREMENT CONSTRAINT PK_Name PRIMARY KEY,
    Field TEXT DEFAULT 'value'
)

' ✅ DOĞRU (Access SQL)
CREATE TABLE tbl (
    ID COUNTER PRIMARY KEY,
    Field TEXT
)
```

**Sınırlamalar:**
- `DEFAULT` değer desteklenmez (runtime'da set et)
- `UNIQUE` constraint doğrudan desteklenmez (index oluştur)
- `AUTOINCREMENT` → `COUNTER`

### VBA String Concatenation

#### Form VBA Kodu İçinde
```vb
' Çalışma zamanında değerlendirilecek değişkenler
strCode = strCode & "    Me.cmbPersonel.RowSource = ""SELECT PersonelID, Ad FROM tblPersonel WHERE Aktif=True AND PersonelID="" & Me.cmbFilter" & vbCrLf
'                                                      ^^ çift tırnak escape                                                          ^^ değişken concat
```

**Kurallar:**
- String içinde `"` → `""`
- Runtime değişkenleri → `""` & değişken & `""`
- Satır sonu → `& vbCrLf`
- ❌ `& _` kullanma (VBA line continuation, string içinde geçersiz)

### Tarih Kontrolleri (TextBox)

```vb
' ✅ DOĞRU Format
ctl.Format = "Short Date"
ctl.InputMask = "00/00/0000;0;_"

' ❌ YANLIŞ (çalışmaz)
ctl.ShowDatePicker = 1  ' Access forms'ta sorunlu
```

---

## 🔐 Authentication ve Güvenlik

### Login Akışı
1. **Form:** `frmLogin`
2. **Username:** TC Kimlik No (11 haneli, numerik)
3. **Password:** MD5(salt & password & salt)
4. **Validation:**
   ```vb
   SELECT PersonelID, Ad, Soyad, YetkiTipi, SifreSalt, SifreHash 
   FROM tblPersonel 
   WHERE TCNo='...' AND Aktif=True
   ```
5. **Hash Karşılaştırma:**
   ```vb
   If MD5Hash(salt & password & salt) = SifreHash Then
       ' Login başarılı
   End If
   ```
6. **Global Değişkenler:**
   ```vb
   gKullaniciID = rs!PersonelID
   gRol = rs!YetkiTipi
   gPersonelID = rs!PersonelID
   gKullaniciAdi = rs!Ad & " " & rs!Soyad
   ```

### Rol Bazlı Yetkilendirme

| Rol | Yetkiler |
|-----|----------|
| **Admin** | Tüm formlara erişim, personel/nöbet tipi yönetimi, sistem ayarları |
| **Planlayıcı** | Nöbet planlama, grup atamaları, raporlar |
| **Personel** | Sadece kendi nöbetlerini görüntüleme, izin talebi |

**Kontrol Mekanizması:**
```vb
Private Sub AnaMenu_FormAc(formName As String)
    Select Case gRol
        Case "Admin"
            ' Tüm menüler açık
        Case "Planlayıcı"
            ' Personel yönetimi kapalı
            Me.btnPersonelYonetimi.Enabled = False
        Case "Personel"
            ' Sadece kendi bilgileri
            DoCmd.OpenForm "frmKisiselNobet", , , "PersonelID=" & gPersonelID
    End Select
End Sub
```

### Şifre Yönetimi
- **Algoritma:** MD5 (basit proje için yeterli)
- **Salt:** Rastgele 10 karakter
- **Format:** `MD5Hash(salt & password & salt)`
- **Default Şifre:** `1234` (test ortamı)

---

## 🎨 UI/UX Standartları

### Form Layout
```vb
' Standart boyutlar
frm.Width = 12000          ' Twips (1 cm ≈ 567 twips)
frm.Section(acDetail).Height = 7000

' Header
frm.Section(acHeader).Height = 800
frm.Section(acHeader).BackColor = RGB(103, 58, 183)  ' Material Purple

' Control spacing
Dim lblX As Long: lblX = 1000    ' Label X pozisyonu
Dim ctrlX As Long: ctrlX = 3000  ' Control X pozisyonu
Dim yPos As Long: yPos = 500     ' Başlangıç Y
Dim yGap As Long: yGap = 600     ' Satır arası
```

### Renk Paleti (Material Design)
```vb
' Primary colors
RGB(103, 58, 183)  ' Deep Purple - Headers
RGB(255, 87, 34)   ' Deep Orange - Warning
RGB(0, 96, 100)    ' Teal - Alt headers

' Action buttons
RGB(76, 175, 80)   ' Green - Save/Confirm
RGB(33, 150, 243)  ' Blue - Info/New
RGB(244, 67, 54)   ' Red - Delete/Cancel
RGB(255, 152, 0)   ' Orange - Update
RGB(156, 39, 176)  ' Purple - Special actions

' Backgrounds
RGB(240, 240, 240) ' Light Gray - Disabled controls
RGB(255, 255, 255) ' White - Default
```

### Button Layout Pattern
```vb
' Yan yana 3 buton (KAYDET, YENİ, SİL)
Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 1900, 600)
ctl.Name = "btnKaydet": ctl.Caption = "KAYDET"
ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
ctl.FontSize = 14: ctl.FontWeight = 700

Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 2100, yPos, 1900, 600)
ctl.Name = "btnYeniKayit": ctl.Caption = "YENİ KAYIT"
ctl.BackColor = RGB(33, 150, 243)

Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 4200, yPos, 1900, 600)
ctl.Name = "btnSil": ctl.Caption = "SİL"
ctl.BackColor = RGB(244, 67, 54)
```

### Dual ListBox Pattern (Atama Formları)
```vb
' Sol: Atanmamış
Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 1400, 5000, 5500)
ctl.Name = "lstAtanmamis"
ctl.MultiSelect = 2  ' Extended selection

' Orta: Butonlar (EKLE >, < ÇIKAR, TÜMÜNÜ EKLE >>, << TÜMÜNÜ ÇIKAR)
btnX = 5800
' 4 buton oluştur...

' Sağ: Atanmış
Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 7500, 1400, 5000, 5500)
ctl.Name = "lstAtanmis"
ctl.MultiSelect = 2
```

---

## 🧪 Test ve Debug

### Test Verisi
```vb
' Test_Data_Olustur() fonksiyonu:
' - 20 personel (10000000100-119 TC No)
' - 4 nöbet tipi
' - 2 ay nöbet verisi
' - İzin kayıtları
' - Tatil günleri
```

### Debug.Print Kullanımı
```vb
' Kurulum sırasında progress
Debug.Print "📊 Tablolar oluşturuluyor..."
Debug.Print "  ✓ tblPersonel oluşturuldu"
Debug.Print "📝 Formlar oluşturuluyor..."
Debug.Print "  ✓ frmLogin oluşturuldu"
```

### Hata Yakalama Standardı
```vb
Private Sub btnKaydet_Click()
    On Error GoTo Err_Handle
    
    ' Validation
    If IsNull(Me.txtAd) Then
        MsgBox "Ad giriniz!", vbExclamation
        Exit Sub
    End If
    
    ' İşlem
    DoCmd.RunCommand acCmdSaveRecord
    MsgBox "Kaydedildi!", vbInformation
    
    Exit Sub
Err_Handle:
    If Err.Number = 3022 Then  ' Duplicate key
        MsgBox "Bu kayıt zaten mevcut!", vbCritical
    Else
        MsgBox "Hata: " & Err.Description, vbCritical
    End If
End Sub
```

### Yaygın Access Hataları

| Error | Açıklama | Çözüm |
|-------|----------|-------|
| **3022** | Duplicate key violation | Primary key/unique constraint kontrolü |
| **3021** | No current record | `rs.EOF` kontrolü ekle |
| **3075** | Syntax error in SQL | String concat kontrol et, tarih formatı |
| **2465** | Form bulunamadı | `DoCmd.OpenForm` öncesi form var mı kontrol et |
| **2467** | Property read-only | Save-Rename-OpenForm pattern kullan |

---

## 🚀 Kurulum ve Deployment

### İlk Kurulum
1. **Access Aç:** Boş veritabanı oluştur (`.accdb`)
2. **VBA Editor:** Alt+F11
3. **Module Ekle:** Insert → Module
4. **Kod Yapıştır:** msu-nobet.bas içeriğini kopyala
5. **Kaydet:** Ctrl+S
6. **Çalıştır:** `Nobet_Sistemi_Kur()` fonksiyonunu çalıştır (F5)
7. **Test:** `Test_Data_Olustur()` ile örnek veri ekle

### Kurulum Sonrası
- Login: TC `10000000100`, Şifre `1234` (Admin)
- Ana menü açılır
- Tüm formlar Navigation Pane'de görünür

### Access Versiyonu
- **Minimum:** Access 2016
- **Önerilen:** Access 2019 veya Microsoft 365
- **Motor:** ACE (Access Database Engine)

---

## 🐛 Yaygın Sorunlar ve Çözümler

### 1. "Ambiguous Name Detected"
**Sebep:** Aynı isimli fonksiyon/sub birden fazla kez tanımlanmış  
**Çözüm:** Ctrl+F ile fonksiyon adını ara, duplicate'i sil

### 2. "Variable Not Defined"
**Sebep:** VBA string concatenation'da değişken yanlış kullanılmış  
**Örnek Hata:**
```vb
strCode = strCode & "...WHERE Ad LIKE '*" & strArama & "*'..."
'                                             ^^^^^^^^^ Bu compile-time değişken değil!
```
**Çözüm:**
```vb
strCode = strCode & "...WHERE Ad LIKE '*"" & strArama & ""*'..."
'                                         ^^           ^^  Escape et
```

### 3. "Tarih Söz Dizimi Hatası"
**Sebep:** `#` ile tarih gönderme sorunları  
**Çözüm:**
```vb
' ❌ YANLIŞ
"VALUES (#" & Me.txtTarih & "#)"

' ✅ DOĞRU
"VALUES ('" & Format(Me.txtTarih, "mm/dd/yyyy") & "')"
```

### 4. "Form Özelliği Salt-Okunur"
**Sebep:** `CreateForm` sonrası properties yazılamaz  
**Çözüm:** Save-Rename-OpenForm pattern kullan (yukarıda detaylı)

### 5. "Girdiğiniz Bölüm Numarası Geçersiz"
**Sebep:** Header/Footer section oluşturulmamış  
**Çözüm:**
```vb
DoCmd.RunCommand acCmdFormHdrFtr      ' Formlar için
DoCmd.RunCommand acCmdReportHdrFtr    ' Raporlar için
```

### 6. "Method 'InsertText' of Object Failed"
**Sebep:** Form modülü henüz oluşmamış  
**Çözüm:** `Set mdl = frm.Module` otomatik oluşturur, kod eklemeden önce kullan

### 7. Boolean Değerler SQL'de Hata
**Sebep:** `Me.chkAktif` direkt kulanımı  
**Çözüm:**
```vb
' ❌ YANLIŞ
"VALUES (" & Me.chkAktif & ")"

' ✅ DOĞRU
"VALUES (" & IIf(Me.chkAktif, -1, 0) & ")"
```

### 8. LEFT JOIN Parantez Hatası (KRİTİK)
**Sebep:** Access SQL'de nested LEFT JOIN parentheses gerektirir  
**Örnek Hata:**
```vb
' ❌ YANLIŞ - Compile error
rpt.RecordSource = "SELECT ... FROM tblPersonel p LEFT JOIN (tblNobetler n INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) ON p.PersonelID=n.PersonelID"
```
**Çözüm:**
```vb
' ✅ DOĞRU - Her LEFT JOIN açıkça parantezlenmeli
rpt.RecordSource = "SELECT ... FROM ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID)"
```

### 9. #Ad? Hatası ControlSource'ta (KRİTİK)
**Sebep:** DLookup ORDER BY desteklenmez, global değişkenler bracket gerektirir  
**Örnek Hata:**
```vb
' ❌ YANLIŞ - #Ad? hatası verir
ctl.ControlSource = "=DLookUp(""NobetTarihi"",""tblNobetler"",""PersonelID="" & gPersonelID & "" ORDER BY NobetTarihi DESC"")"
'                                                                                  ^^^^^^^^^ bracket yok
'                                                                                                      ^^^^^^^^ ORDER BY desteklenmez
```
**Çözüm:**
```vb
' ✅ DOĞRU - DMax/DMin kullan, global değişkenleri [bracket]'le
ctl.ControlSource = "=Nz(DMax(""NobetTarihi"",""tblNobetler"",""PersonelID="" & [gPersonelID] & "" AND Durum='Tamamlandı'""),""Yok"")"
'                      ^^^                                                        ^^^^^^^^^^^^^           ^^^^^^^^^^^ ve uygun koşul
```

**Pattern:**
- DLookup → DMax (son değer), DMin (ilk değer), DCount (sayım)
- Global değişken: `gPersonelID` → `[gPersonelID]`
- Nz() ile null check

### 10. Parametre İstemi Hatası (Unbound Form Pattern)
**Sebep:** Bound form + ControlSource parametre sorar  
**Örnek Hata:**
```vb
' ❌ YANLIŞ - "PersonelID parametresini girin" sorar
frm.RecordSource = "tblPersonelNobetIstemedigiGunler"
ctl.ControlSource = "PersonelID"  ' Boş kayıtta parametre sorar
```
**Çözüm:**
```vb
' ✅ DOĞRU - Unbound form + Manuel INSERT
frm.RecordSource = ""  ' Unbound
ctl.ControlSource = ""  ' Unbound
ctl.DefaultValue = "Date()"  ' Varsayılan değer

' VBA btnKaydet_Click:
sql = "INSERT INTO tblPersonelNobetIstemedigiGunler (PersonelID, Tarih, Aciklama) VALUES (" & _
      Me.cmbPersonel & ", '" & Format(Me.txtTarih, "mm/dd/yyyy") & "', '" & _
      Replace(Nz(Me.txtAciklama, ""), "'", "''") & "')"
db.Execute sql
```

**Ne Zaman Unbound Kullan:**
- Yeni kayıt oluşturma formları (parametre sormaması için)
- Karmaşık validation mantığı
- Çoklu tablo INSERT/UPDATE

### 11. Block If Without End If
**Sebep:** strCode concatenation'da End If unutulur  
**Örnek Hata:**
```vb
' ❌ YANLIŞ - Compile error
strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
strCode = strCode & "    Me.cmbPersonel.Requery" & vbCrLf  ' End If yok!
```
**Çözüm:**
```vb
' ✅ DOĞRU
strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
strCode = strCode & "    End If" & vbCrLf  ' Eklendi
strCode = strCode & "    Me.cmbPersonel.Requery" & vbCrLf
```

### 12. CreateControl vs CreateReportControl
**Sebep:** Yanlış fonksiyon kullanımı  
**Çözüm:**
```vb
' ✅ FORMLAR İÇİN
Set ctl = CreateControl(frm.Name, acTextBox, acDetail, ...)

' ✅ RAPORLAR İÇİN
Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, ...)
```

---

## 🚨 KRİTİK VBA PATTERNLERİ (1 Ocak 2026 Dersleri)

### ControlSource Expressions Cheatsheet

| İhtiyaç | ❌ YANLIŞ | ✅ DOĞRU |
|---------|-----------|----------|
| Son değer | DLookup ORDER BY | DMax |
| İlk değer | DLookup ORDER BY | DMin |
| Sayım | DLookup COUNT(*) | DCount |
| Global değişken | `& gPersonelID &` | `& [gPersonelID] &` |
| Null check | Hiç | Nz(..., "Yok") |
| Tarih formatı | `#...#` | `'mm/dd/yyyy'` |

### Access SQL LEFT JOIN Patterns

```vb
' ✅ İKİ TABLO
"FROM tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID"

' ✅ ÜÇ TABLO - NESTED LEFT JOIN
"FROM ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) " & _
     "LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID)"
'     ^^                                                          ^^ Her seviye parantezli

' ✅ DÖRT TABLO
"FROM (((tbl1 LEFT JOIN tbl2 ON ...) LEFT JOIN tbl3 ON ...) LEFT JOIN tbl4 ON ...)"
'     ^^^                         ^^                      ^^                     ^^
```

**Kural:** Her ek LEFT JOIN için bir kat daha parentheses

### Bound vs Unbound Form Karar Matrisi

| Senaryo | Bound | Unbound | Sebep |
|---------|-------|---------|-------|
| Basit tablo edit | ✅ | ❌ | RecordSource yeterli |
| Yeni kayıt + combo | ❌ | ✅ | Parametre sorar |
| Çoklu tablo INSERT | ❌ | ✅ | Transaction gerekir |
| Karmaşık validation | ❌ | ✅ | Manuel kontrol gerekir |
| Rapor parametresi | ❌ | ✅ | WhereCondition için |

### Form VBA Handler Checklist

1. **Button Click Handler:**
```vb
strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
strCode = strCode & "    " & vbCrLf
strCode = strCode & "    ' Validation" & vbCrLf
strCode = strCode & "    If IsNull(Me.txtAd) Then" & vbCrLf
strCode = strCode & "        MsgBox ""Ad giriniz!"", vbExclamation" & vbCrLf
strCode = strCode & "        Me.txtAd.SetFocus" & vbCrLf
strCode = strCode & "        Exit Sub" & vbCrLf
strCode = strCode & "    End If" & vbCrLf
strCode = strCode & "    " & vbCrLf
strCode = strCode & "    ' İşlem" & vbCrLf
strCode = strCode & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
strCode = strCode & "    MsgBox ""Kaydedildi!"", vbInformation" & vbCrLf
strCode = strCode & "    " & vbCrLf
strCode = strCode & "    Exit Sub" & vbCrLf
strCode = strCode & "Err_Handle:" & vbCrLf
strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
strCode = strCode & "End Sub" & vbCrLf & vbCrLf
```

2. **Form_Load Pattern:**
```vb
strCode = strCode & "Private Sub Form_Load()" & vbCrLf
strCode = strCode & "    ' Combo doldur" & vbCrLf
strCode = strCode & "    Me.cmbPersonel.RowSource = ""SELECT PersonelID, Ad & ' ' & Soyad AS Personel FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad""" & vbCrLf
strCode = strCode & "    " & vbCrLf
strCode = strCode & "    ' Rol kontrolü" & vbCrLf
strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
strCode = strCode & "        Me.cmbPersonel.Enabled = False" & vbCrLf
strCode = strCode & "    End If" & vbCrLf  ' ← UNUTMA!
strCode = strCode & "End Sub" & vbCrLf & vbCrLf
```

### Rapor RecordSource Template

```vb
' ✅ PERSONEL NÖBET KARNESI (LEFT JOIN pattern)
rpt.RecordSource = _
    "SELECT " & _
    "    p.Ad & ' ' & p.Soyad AS Personel, " & _
    "    r.RutbeAdi, " & _
    "    p.Sinif, " & _
    "    p.GörevYeri, " & _
    "    n.NobetTarihi, " & _
    "    t.TipAdi AS NobetTipi, " & _
    "    n.Durum " & _
    "FROM " & _
    "    ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) " & _
    "     LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) " & _
    "    LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID " & _
    "WHERE " & _
    "    p.Aktif=-1 " & _
    "ORDER BY " & _
    "    p.Ad, n.NobetTarihi"
```

---

## 📝 Git Workflow

### Commit Mesajları (Türkçe)
```
✨ feat: Yeni nöbet değişim talebi formu eklendi
🐛 fix: Tarih formatı hatası düzeltildi
♻️ refactor: Form oluşturma pattern'i standartlaştırıldı
📝 docs: Copilot instructions güncellendi
🎨 style: Button renkleri Material Design'a uyarlandı
⚡️ perf: Otomatik planlama algoritması optimize edildi
```

### Branch Stratejisi
```
main                 # Stable, production-ready
├── develop          # Development branch
├── feature/xxx      # Yeni özellikler
├── fix/xxx          # Bug fix'ler
└── refactor/xxx     # Code cleanup
```

### Pre-commit Kontroller
- ✅ Copilot instructions güncel mi? (14 günden eski mi?)
- ✅ Syntax error var mı?
- ✅ Test data çalışıyor mu?

---

## 📞 Bağlam Kurtarma Rehberi

### Token Limit Durumunda

**Öncelik Sırası:**
1. **Bu dosya** (.github/copilot-instructions.md) - EN ÖNEMLİ
2. Son 20 commit log
3. Değişen dosyaların diff'i
4. Aktif çalışılan fonksiyon/bölüm

**Özet Bilgi (Token Tasarrufu):**
```
Proje: Access VBA, Nöbet Yönetimi, 6,278 satır
Tablolar: 15 (tblPersonel, tblNobetler, tblNobetTipleri, tblResmiTatiller, vs.)
Formlar: 26 (programatik oluşturma, Save-Rename-Open pattern)
Raporlar: 10
Fonksiyonlar: 89 (yeni: RaporVarMi, FormVarMi, Ensure_*, DMax/DMin kullanımı)
Ana Algoritma: Otomatik_Nobet_Planla_V2_Weighted()
Login: TC No + MD5(salt+pass+salt)
Dil: Türkçe (UI, yorumlar, değişkenler)
Tarih Formatı: 'mm/dd/yyyy' (tek tırnak)
Boolean SQL: -1 (True), 0 (False)
```

**Hızlı Referans - Fonksiyon Satır Numaraları:**
```
Nobet_Sistemi_Kur                : 11-45
Tablolari_Olustur                : 46-1330
Form_Login_Yap                   : 1331-1480
Form_NobetPlanlama_Yap_Tam       : ~1900-2100
Otomatik_Nobet_Planla_V2_Weighted: ~5300-5600
MD5Hash                          : ~6200-6250
RaporVarMi                       : ~1480-1490
FormVarMi                        : ~1490-1500
Ensure_frmNobetDegisimTalepOlustur: ~1500-1510
Resmi_Tatil_Mi                   : ~5800-5850
```

### Copilot'a Söylenmesi Gerekenler (Her Oturumda)

```markdown
Bu bir **Microsoft Access VBA** projesidir:
- Tek dosya: msu-nobet.bas
- Dil: Türkçe
- Forms programatik oluşturuluyor (CreateForm)
- Pattern: Save→Rename→OpenForm→SetProperties
- SQL: Access SQL (tarihlerde 'mm/dd/yyyy', # değil)
- Header/Footer için DoCmd.RunCommand gerekli
- VBA string concat: "" ile escape
```

---

## 📚 Ek Kaynaklar

### Microsoft Docs
- [Access VBA Reference](https://docs.microsoft.com/en-us/office/vba/api/overview/access)
- [DAO Object Model](https://docs.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/dao-object-model)

### Proje İçi Referanslar
- Test Login: TC `10000000100`, Şifre `1234`
- Planlayıcı Login: TC `10000000101`, Şifre `1234`
- Personel Login: TC `10000000104`, Şifre `1234`

---

**🎯 Copilot'a Not:** Bu proje **Türkçe** dilinde yazılıyor. Form başlıkları, buton isimleri, mesajlar, yorumlar ve değişken isimleri Türkçe. İngilizce sadece VBA keyword'leri için kullanılıyor. Türkçe karakter kullanımına dikkat et (ğ, ü, ş, ı, ö, ç).
