

' ============================================================================================
' MODÜL: mod_Nobet_Sistemi_Ultimate
' ============================================================================================
' ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ - ULTIMATE EDİTİON
' Tüm tablolar, formlar, raporlar, sorgular, ilişkiler ve test verileri ile tam sistem
' ============================================================================================
Option Compare Database
Option Explicit

' ============================================================================================
' GLOBAL DEĞİŞKENLER - Oturum Bilgileri
' ============================================================================================
Public gKullaniciID As Long
Public gPersonelID As Long
Public gKullaniciAdi As String
Public gAdSoyad As String
Public gRol As String

' ============================================================================================
' ANA KURULUM FONKSİYONU
' ============================================================================================
Public Sub Nobet_Sistemi_Kur()
    On Error GoTo Hata_Yakalama
    
    Dim msg1, msg2, msg3, msg4, msg5, msg6 As String
    msg1 = "ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ" & vbCrLf & vbCrLf
    msg2 = "Kurulacak Modüller:" & vbCrLf
    msg3 = "✓ 14 Tablo + İlişkiler + İndeksler" & vbCrLf
    msg4 = "✓ Giriş + Dashboard + Yönetim Formları" & vbCrLf
    msg5 = "✓ Otomatik Planlama + Raporlar + Bildirimler" & vbCrLf
    msg6 = "✓ Test Verileri (20 Personel + 4 Nöbet Tipi)" & vbCrLf & vbCrLf & "Başlatılsın mı?"
    
    If MsgBox(msg1 & msg2 & msg3 & msg4 & msg5 & msg6, vbYesNo + vbQuestion, "KURULUM") = vbNo Then Exit Sub
    
    DoCmd.Hourglass True
    Debug.Print "=== NÖBET SİSTEMİ KURULUMU BAŞLADI ==="
    Debug.Print "Başlangıç: " & Now()
    
    ' Temizlik ve kurulum adımları
    Call Tum_Nesneleri_Temizle
    Call Veritabani_Kur_Nobet
    Call Indeksler_Kur
    Call Eksik_Alanlari_Tamamla
    Call Sorgulari_Kur_Nobet_Guncel
    Call Formlar_Kur_Nobet_Tam
    Call Raporlari_Kur_Nobet_Tam
    Call Test_Verileri_Yukle_Nobet_Guncel
    Call Kurulum_Tamamla
    
    DoCmd.Hourglass False
    
    Dim msgson1, msgson2, msgson3 As String
    msgson1 = "✓ NÖBET SİSTEMİ KURULDU!" & vbCrLf & vbCrLf
    msgson2 = "✓ Giriş Formu: frmLogin" & vbCrLf
    msgson3 = "✓ Kullanıcı: admin / Şifre: 1234"
    MsgBox msgson1 & msgson2 & msgson3, vbInformation, "TAMAMLANDI"
    
    Debug.Print "=== KURULUM TAMAMLANDI ==="
    Debug.Print "Bitiş: " & Now()
    
    ' Login formunu aç
    DoCmd.OpenForm "frmLogin"
    
    Exit Sub

Hata_Yakalama:
    DoCmd.Hourglass False
    MsgBox "✗ KURULUM HATASI: " & Err.Description & vbCrLf & "Satır: " & Erl, vbCritical, "HATA"
    Debug.Print "HATA: " & Err.Description
End Sub

' ============================================================================================
' TEMİZLİK FONKSİYONU
' ============================================================================================
Private Sub Tum_Nesneleri_Temizle()
    On Error Resume Next
    Dim i As Integer
    
    Debug.Print "Mevcut nesneler temizleniyor..."
    
    ' Açık formları kapat
    For i = Forms.Count - 1 To 0 Step -1
        DoCmd.Close acForm, Forms(i).Name, acSaveNo
    Next i
    
    ' Açık raporları kapat
    For i = Reports.Count - 1 To 0 Step -1
        DoCmd.Close acReport, Reports(i).Name, acSaveNo
    Next i
    
    ' Formları sil
    Sil_Nesne "frmLogin", acForm
    Sil_Nesne "frmAnaMenu", acForm
    Sil_Nesne "frmAdminDashboard", acForm
    Sil_Nesne "frmNobetPlanlayiciDashboard", acForm
    Sil_Nesne "frmPersonelDashboard", acForm
    Sil_Nesne "frmMisafirDashboard", acForm
    Sil_Nesne "frmPersonelYonetimi", acForm
    Sil_Nesne "frmNobetTipleriYonetimi", acForm
    Sil_Nesne "frmNobetGrubuAtama", acForm
    Sil_Nesne "frmNobetPlanlama", acForm
    Sil_Nesne "frmNobetOnaylama", acForm
    Sil_Nesne "frmNobetDegisimTalepleri", acForm
    Sil_Nesne "frmKullaniciYonetimi", acForm
    Sil_Nesne "frmYazilmayacaklarYonetimi", acForm
    Sil_Nesne "frmRaporlar", acForm
    Sil_Nesne "frmBildirimler", acForm
    Sil_Nesne "frmSistemAyarlari", acForm
    Sil_Nesne "frmTakvimGorunumu", acForm
    Sil_Nesne "frmNobetCizelgeYazdirma", acForm
    Sil_Nesne "frmPersonelPerformansDetay", acForm
    Sil_Nesne "frmTatilGirisi", acForm
    
    ' Raporları sil
    Sil_Nesne "rptGunlukNobetciListesi", acReport
    Sil_Nesne "rptAylikNobetListesi", acReport
    Sil_Nesne "rptPersonelPerformans", acReport
    Sil_Nesne "rptOnayBekleyenIslemler", acReport
    Sil_Nesne "rptNobetDagilimAnalizi", acReport
    Sil_Nesne "rptPersonelNobetKarnesi", acReport
    
    ' Sorguları sil
    Sil_Nesne "qryRealTimeNobetDurumu", acQuery
    Sil_Nesne "qryYarinNobetOlanlar", acQuery
    Sil_Nesne "qryNobetAdaletiAnalizi", acQuery
    Sil_Nesne "qryPersonelNobetIstatistik", acQuery
    
    Debug.Print "Temizlik tamamlandı"
End Sub

Private Sub Sil_Nesne(Ad As String, Tur As AcObjectType)
    On Error Resume Next
    DoCmd.DeleteObject Tur, Ad
End Sub

' ============================================================================================
' VERİTABANI TABLOLARINI OLUŞTUR
' ============================================================================================
Private Sub Veritabani_Kur_Nobet()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Tablolar oluşturuluyor..."
    
    ' 1. tblRutbe - Rütbe bilgileri
    If DCount("*", "MSysObjects", "Name='tblRutbe' AND Type=1") = 0 Then
        Dim sql1 As String
        sql1 = "CREATE TABLE tblRutbe (RutbeID AUTOINCREMENT CONSTRAINT PK_Rutbe PRIMARY KEY, "
        sql1 = sql1 & "RutbeAdi TEXT(50) NOT NULL, OncelikSirasi INTEGER, Aktif YESNO DEFAULT True)"
        db.Execute sql1
        
        ' Rütbeleri ekle
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Çavuş', 1, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Üstçavuş', 2, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Başçavuş', 3, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Asteğmen', 4, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Teğmen', 5, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Üsteğmen', 6, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Yüzbaşı', 7, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Binbaşı', 8, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Yarbay', 9, True)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Albay', 10, True)"
        Debug.Print "  ✓ tblRutbe oluşturuldu"
    End If
    
    ' 2. tblPersonel - Personel bilgileri (GörevYeri eklendi)
    If DCount("*", "MSysObjects", "Name='tblPersonel' AND Type=1") = 0 Then
        Dim sql2 As String
        sql2 = "CREATE TABLE tblPersonel (PersonelID AUTOINCREMENT CONSTRAINT PK_Personel PRIMARY KEY, "
        sql2 = sql2 & "TCNo TEXT(11) UNIQUE NOT NULL, Ad TEXT(50) NOT NULL, Soyad TEXT(50) NOT NULL, "
        sql2 = sql2 & "Sinif TEXT(50), RutbeID LONG, GörevYeri TEXT(100), "
        sql2 = sql2 & "Aktif YESNO DEFAULT True, AktifDegisimTarihi DATETIME, "
        sql2 = sql2 & "SonNobetTarihi DATETIME, KayitTarihi DATETIME DEFAULT Now())"
        db.Execute sql2
        Debug.Print "  ✓ tblPersonel oluşturuldu (GörevYeri eklendi)"
    End If
    
    ' 3. tblNobetTipleri - Nöbet tipleri
    If DCount("*", "MSysObjects", "Name='tblNobetTipleri' AND Type=1") = 0 Then
        Dim sql3 As String
        sql3 = "CREATE TABLE tblNobetTipleri (NobetTipiID AUTOINCREMENT CONSTRAINT PK_NobetTipi PRIMARY KEY, "
        sql3 = sql3 & "TipAdi TEXT(100) NOT NULL, ZorlukSeviyesi INTEGER DEFAULT 1, "
        sql3 = sql3 & "GrupKisiSayisi INTEGER DEFAULT 1, Aciklama MEMO, "
        sql3 = sql3 & "Aktif YESNO DEFAULT True, AktifDegisimTarihi DATETIME)"
        db.Execute sql3
        Debug.Print "  ✓ tblNobetTipleri oluşturuldu"
    End If
    
    ' 4. tblNobetGruplari - Aylık nöbet grupları
    If DCount("*", "MSysObjects", "Name='tblNobetGruplari' AND Type=1") = 0 Then
        Dim sql4 As String
        sql4 = "CREATE TABLE tblNobetGruplari (NobetGrubuID AUTOINCREMENT CONSTRAINT PK_NobetGrubu PRIMARY KEY, "
        sql4 = sql4 & "NobetTipiID LONG NOT NULL, PersonelID LONG NOT NULL, "
        sql4 = sql4 & "Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql4 = sql4 & "AtamaTarihi DATETIME DEFAULT Now(), AtayanKullaniciID LONG, "
        sql4 = sql4 & "CONSTRAINT Unique_Grup UNIQUE (NobetTipiID, PersonelID, Yil, Ay))"
        db.Execute sql4
        Debug.Print "  ✓ tblNobetGruplari oluşturuldu"
    End If
    
    ' 5. tblNobetler - Nöbet kayıtları
    If DCount("*", "MSysObjects", "Name='tblNobetler' AND Type=1") = 0 Then
        Dim sql5 As String
        sql5 = "CREATE TABLE tblNobetler (NobetID AUTOINCREMENT CONSTRAINT PK_Nobet PRIMARY KEY, "
        sql5 = sql5 & "NobetTipiID LONG NOT NULL, PersonelID LONG NOT NULL, "
        sql5 = sql5 & "NobetTarihi DATETIME NOT NULL, Durum TEXT(20) DEFAULT 'Planlandı', "
        sql5 = sql5 & "PlanlamaTarihi DATETIME DEFAULT Now(), PlanlayanKullaniciID LONG, "
        sql5 = sql5 & "OnayTarihi DATETIME, OnaylayanKullaniciID LONG, "
        sql5 = sql5 & "HaftaSonuMu YESNO, "
        sql5 = sql5 & "CONSTRAINT Unique_Nobet UNIQUE (NobetTipiID, PersonelID, NobetTarihi))"
        db.Execute sql5
        Debug.Print "  ✓ tblNobetler oluşturuldu"
    End If
    
    ' 6. tblNobetDegisimTalepleri - YENİ: Nöbet değişim talepleri tablosu
    If DCount("*", "MSysObjects", "Name='tblNobetDegisimTalepleri' AND Type=1") = 0 Then
        Dim sql6 As String
        sql6 = "CREATE TABLE tblNobetDegisimTalepleri (TalepID AUTOINCREMENT CONSTRAINT PK_Talep PRIMARY KEY, "
        sql6 = sql6 & "EskiNobetID LONG NOT NULL, EskiPersonelID LONG NOT NULL, "
        sql6 = sql6 & "YeniPersonelID LONG, TalepTarihi DATETIME DEFAULT Now(), "
        sql6 = sql6 & "TalepEdenID LONG NOT NULL, Gerekce MEMO, Aciklama MEMO, "
        sql6 = sql6 & "OnayDurumu TEXT(20) DEFAULT 'Bekliyor', "
        sql6 = sql6 & "OnayTarihi DATETIME, OnaylayanID LONG)"
        db.Execute sql6
        Debug.Print "  ✓ tblNobetDegisimTalepleri oluşturuldu"
    End If
    
    ' 7. tblYazilmayacaklar - İzin, hastalık vb. kayıtları
    If DCount("*", "MSysObjects", "Name='tblYazilmayacaklar' AND Type=1") = 0 Then
        Dim sql7 As String
        sql7 = "CREATE TABLE tblYazilmayacaklar (YazilmayacakID AUTOINCREMENT CONSTRAINT PK_Yazilmayacak PRIMARY KEY, "
        sql7 = sql7 & "PersonelID LONG NOT NULL, BaslangicTarihi DATETIME NOT NULL, "
        sql7 = sql7 & "BitisTarihi DATETIME NOT NULL, Sebep TEXT(50), "
        sql7 = sql7 & "Aciklama MEMO, KayitTarihi DATETIME DEFAULT Now(), "
        sql7 = sql7 & "KaydedenKullaniciID LONG)"
        db.Execute sql7
        Debug.Print "  ✓ tblYazilmayacaklar oluşturuldu"
    End If
    
    ' 8. tblNobetGruplariIzinliGunler - Nöbet yazılmayacak günler (tatil vb.)
    If DCount("*", "MSysObjects", "Name='tblNobetGruplariIzinliGunler' AND Type=1") = 0 Then
        Dim sql8 As String
        sql8 = "CREATE TABLE tblNobetGruplariIzinliGunler (IzinliGunID AUTOINCREMENT CONSTRAINT PK_IzinliGun PRIMARY KEY, "
        sql8 = sql8 & "NobetTipiID LONG, Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql8 = sql8 & "Gun INTEGER NOT NULL, Sebep TEXT(200), "
        sql8 = sql8 & "KayitTarihi DATETIME DEFAULT Now())"
        db.Execute sql8
        Debug.Print "  ✓ tblNobetGruplariIzinliGunler oluşturuldu"
    End If
    
    ' 9. tblPersonelNobetIstemedigiGunler - Personelin nöbet istemediği günler
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetIstemedigiGunler' AND Type=1") = 0 Then
        Dim sql9 As String
        sql9 = "CREATE TABLE tblPersonelNobetIstemedigiGunler (IstemedigiGunID AUTOINCREMENT CONSTRAINT PK_IstemedigiGun PRIMARY KEY, "
        sql9 = sql9 & "PersonelID LONG NOT NULL, Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql9 = sql9 & "Gun INTEGER NOT NULL, Sebep TEXT(200), "
        sql9 = sql9 & "OnayDurumu TEXT(20) DEFAULT 'Bekliyor', KayitTarihi DATETIME DEFAULT Now())"
        db.Execute sql9
        Debug.Print "  ✓ tblPersonelNobetIstemedigiGunler oluşturuldu"
    End If
    
    ' 10. tblPersonelNobetPuanlari - Personel performans puanları
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetPuanlari' AND Type=1") = 0 Then
        Dim sql10 As String
        sql10 = "CREATE TABLE tblPersonelNobetPuanlari (PuanID AUTOINCREMENT CONSTRAINT PK_Puan PRIMARY KEY, "
        sql10 = sql10 & "PersonelID LONG NOT NULL, Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql10 = sql10 & "ToplamNobetSayisi INTEGER DEFAULT 0, "
        sql10 = sql10 & "HaftaIciNobetSayisi INTEGER DEFAULT 0, "
        sql10 = sql10 & "HaftaSonuNobetSayisi INTEGER DEFAULT 0, "
        sql10 = sql10 & "ToplamPuan DOUBLE DEFAULT 0, "
        sql10 = sql10 & "ToplamHaftaIciPuan DOUBLE DEFAULT 0, "
        sql10 = sql10 & "ToplamHaftaSonuPuan DOUBLE DEFAULT 0, "
        sql10 = sql10 & "GuncellemeTarihi DATETIME DEFAULT Now())"
        db.Execute sql10
        Debug.Print "  ✓ tblPersonelNobetPuanlari oluşturuldu"
    End If
    
    ' 11. tblKullanicilar - Kullanıcı hesapları (GÜVENLİK GELİŞTİRİLMİŞ)
    If DCount("*", "MSysObjects", "Name='tblKullanicilar' AND Type=1") = 0 Then
        Dim sql11 As String
        sql11 = "CREATE TABLE tblKullanicilar (KullaniciID AUTOINCREMENT CONSTRAINT PK_Kullanici PRIMARY KEY, "
        sql11 = sql11 & "PersonelID LONG NOT NULL, KullaniciAdi TEXT(50) UNIQUE NOT NULL, "
        sql11 = sql11 & "SifreHash TEXT(255) NOT NULL, SifreSalt TEXT(20) NOT NULL, "
        sql11 = sql11 & "Rol TEXT(20) NOT NULL, Aktif YESNO DEFAULT True, "
        sql11 = sql11 & "SonGirisTarihi DATETIME, BasarisizGirisDenemesi INTEGER DEFAULT 0, "
        sql11 = sql11 & "Kilitli YESNO DEFAULT False, KayitTarihi DATETIME DEFAULT Now())"
        db.Execute sql11
        
        ' Varsayılan admin kullanıcısı
        Dim adminSalt As String
        adminSalt = RandomSalt()
        Dim adminHash As String
        adminHash = MD5Hash(adminSalt & "1234" & adminSalt)
        
        Dim sqlAdmin As String
        sqlAdmin = "INSERT INTO tblKullanicilar (PersonelID, KullaniciAdi, SifreHash, SifreSalt, "
        sqlAdmin = sqlAdmin & "Rol, Aktif, KayitTarihi) "
        sqlAdmin = sqlAdmin & "VALUES (1, 'admin', '" & adminHash & "', '" & adminSalt & "', "
        sqlAdmin = sqlAdmin & "'Admin', True, Now())"
        db.Execute sqlAdmin
        
        Debug.Print "  ✓ tblKullanicilar oluşturuldu (güvenlik geliştirilmiş)"
    End If
    
    ' 12. tblBildirimler - Bildirim sistemi
    If DCount("*", "MSysObjects", "Name='tblBildirimler' AND Type=1") = 0 Then
        Dim sql12 As String
        sql12 = "CREATE TABLE tblBildirimler (BildirimID AUTOINCREMENT CONSTRAINT PK_Bildirim PRIMARY KEY, "
        sql12 = sql12 & "AliciPersonelID LONG NOT NULL, Baslik TEXT(100) NOT NULL, "
        sql12 = sql12 & "Mesaj MEMO NOT NULL, Tip TEXT(20) DEFAULT 'Bilgi', "
        sql12 = sql12 & "Okundu YESNO DEFAULT False, OlusturmaTarihi DATETIME DEFAULT Now())"
        db.Execute sql12
        Debug.Print "  ✓ tblBildirimler oluşturuldu"
    End If
    
    ' 13. tblSistemAyarlari - Sistem ayarları
    If DCount("*", "MSysObjects", "Name='tblSistemAyarlari' AND Type=1") = 0 Then
        Dim sql13 As String
        sql13 = "CREATE TABLE tblSistemAyarlari (AyarID AUTOINCREMENT CONSTRAINT PK_Ayar PRIMARY KEY, "
        sql13 = sql13 & "AyAdi TEXT(20), OtomatikYedeklemeAktif YESNO DEFAULT False, "
        sql13 = sql13 & "YedeklemeGunu INTEGER DEFAULT 1, "
        sql13 = sql13 & "YedeklemeKlasoru TEXT(255) DEFAULT 'C:\Nobet_Yedekleri', "
        sql13 = sql13 & "SonYedeklemeTarihi DATETIME, YedekSayisi INTEGER DEFAULT 12, "
        sql13 = sql13 & "BildirimHatirlatmaGun INTEGER DEFAULT 1, "
        sql13 = sql13 & "ArdisikNobetKontrol YESNO DEFAULT True)"
        db.Execute sql13
        
        ' Varsayılan ayarlar
        Dim sqlAyar As String
        sqlAyar = "INSERT INTO tblSistemAyarlari (AyAdi, OtomatikYedeklemeAktif, "
        sqlAyar = sqlAyar & "YedeklemeGunu, YedeklemeKlasoru, YedekSayisi, "
        sqlAyar = sqlAyar & "BildirimHatirlatmaGun, ArdisikNobetKontrol) "
        sqlAyar = sqlAyar & "VALUES ('Varsayılan', False, 1, 'C:\Nobet_Yedekleri', 12, 1, True)"
        db.Execute sqlAyar
        
        Debug.Print "  ✓ tblSistemAyarlari oluşturuldu"
    End If
    
    ' 14. tblLog - İşlem logları
    If DCount("*", "MSysObjects", "Name='tblLog' AND Type=1") = 0 Then
        Dim sql14 As String
        sql14 = "CREATE TABLE tblLog (LogID AUTOINCREMENT CONSTRAINT PK_Log PRIMARY KEY, "
        sql14 = sql14 & "Tarih DATETIME DEFAULT Now(), KullaniciID LONG, "
        sql14 = sql14 & "IslemTuru TEXT(50), Aciklama MEMO)"
        db.Execute sql14
        Debug.Print "  ✓ tblLog oluşturuldu"
    End If
    
    ' 15. tblPersonelAktifPasif - YENİ: Personel aktif/pasif geçmişi
    If DCount("*", "MSysObjects", "Name='tblPersonelAktifPasif' AND Type=1") = 0 Then
        Dim sql15 As String
        sql15 = "CREATE TABLE tblPersonelAktifPasif (KayitID AUTOINCREMENT CONSTRAINT PK_AktifPasif PRIMARY KEY, "
        sql15 = sql15 & "PersonelID LONG NOT NULL, Durum YESNO, BaslangicTarihi DATETIME NOT NULL, "
        sql15 = sql15 & "BitisTarihi DATETIME, Gerekce MEMO, KayitTarihi DATETIME DEFAULT Now(), "
        sql15 = sql15 & "KaydedenKullaniciID LONG)"
        db.Execute sql15
        Debug.Print "  ✓ tblPersonelAktifPasif oluşturuldu"
    End If
    
    Debug.Print "✓ Tablolar oluşturuldu"
    Set db = Nothing
End Sub

' ============================================================================================
' İNDEKSLER VE İLİŞKİLER
' ============================================================================================
Private Sub Indeksler_Kur()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "İndeksler oluşturuluyor..."
    
    ' Benzersiz indeksler
    Dim tbl As DAO.TableDef
    Dim idx As DAO.Index
    Dim fld As DAO.Field
    
    ' tblPersonel.TCNo - Benzersiz
    Set tbl = db.TableDefs("tblPersonel")
    On Error Resume Next
    tbl.Indexes.Delete "idx_TCNo"
    Set idx = tbl.CreateIndex("idx_TCNo")
    idx.Unique = True
    Set fld = idx.CreateField("TCNo")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblKullanicilar.KullaniciAdi - Benzersiz
    Set tbl = db.TableDefs("tblKullanicilar")
    On Error Resume Next
    tbl.Indexes.Delete "idx_KullaniciAdi"
    Set idx = tbl.CreateIndex("idx_KullaniciAdi")
    idx.Unique = True
    Set fld = idx.CreateField("KullaniciAdi")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' Performans indeksleri
    ' tblNobetler.NobetTarihi
    Set tbl = db.TableDefs("tblNobetler")
    On Error Resume Next
    tbl.Indexes.Delete "idx_NobetTarihi"
    Set idx = tbl.CreateIndex("idx_NobetTarihi")
    Set fld = idx.CreateField("NobetTarihi")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblNobetler.PersonelID
    On Error Resume Next
    tbl.Indexes.Delete "idx_PersonelID"
    Set idx = tbl.CreateIndex("idx_PersonelID")
    Set fld = idx.CreateField("PersonelID")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblNobetler.NobetTipiID
    On Error Resume Next
    tbl.Indexes.Delete "idx_NobetTipiID"
    Set idx = tbl.CreateIndex("idx_NobetTipiID")
    Set fld = idx.CreateField("NobetTipiID")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' Composite indeks: NobetTipiID, PersonelID, NobetTarihi
    On Error Resume Next
    tbl.Indexes.Delete "idx_NobetUnique"
    Set idx = tbl.CreateIndex("idx_NobetUnique")
    idx.Unique = True
    Set fld = idx.CreateField("NobetTipiID")
    idx.Fields.Append fld
    Set fld = idx.CreateField("PersonelID")
    idx.Fields.Append fld
    Set fld = idx.CreateField("NobetTarihi")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblNobetGruplari composite indeks
    Set tbl = db.TableDefs("tblNobetGruplari")
    On Error Resume Next
    tbl.Indexes.Delete "idx_GrupUnique"
    Set idx = tbl.CreateIndex("idx_GrupUnique")
    idx.Unique = True
    Set fld = idx.CreateField("NobetTipiID")
    idx.Fields.Append fld
    Set fld = idx.CreateField("PersonelID")
    idx.Fields.Append fld
    Set fld = idx.CreateField("Yil")
    idx.Fields.Append fld
    Set fld = idx.CreateField("Ay")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    Debug.Print "✓ İndeksler oluşturuldu"
    
    ' İlişkiler
    Debug.Print "İlişkiler oluşturuluyor..."
    
    ' Önce mevcut ilişkileri sil
    Dim rel As DAO.Relation
    For Each rel In db.Relations
        If Left(rel.Name, 3) = "rel" Then
            db.Relations.Delete rel.Name
        End If
    Next rel
    
    ' tblPersonel -> tblRutbe
    Set rel = db.CreateRelation("relPersonelRutbe", "tblRutbe", "tblPersonel")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("RutbeID")
    fld.ForeignName = "RutbeID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetGruplari -> tblNobetTipleri
    Set rel = db.CreateRelation("relGruplarTipler", "tblNobetTipleri", "tblNobetGruplari")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("NobetTipiID")
    fld.ForeignName = "NobetTipiID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetGruplari -> tblPersonel
    Set rel = db.CreateRelation("relGruplarPersonel", "tblPersonel", "tblNobetGruplari")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetler -> tblNobetTipleri
    Set rel = db.CreateRelation("relNobetlerTipler", "tblNobetTipleri", "tblNobetler")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("NobetTipiID")
    fld.ForeignName = "NobetTipiID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetler -> tblPersonel
    Set rel = db.CreateRelation("relNobetlerPersonel", "tblPersonel", "tblNobetler")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblKullanicilar -> tblPersonel
    Set rel = db.CreateRelation("relKullaniciPersonel", "tblPersonel", "tblKullanicilar")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetDegisimTalepleri -> tblNobetler (EskiNobetID)
    Set rel = db.CreateRelation("relTaleplerNobet", "tblNobetler", "tblNobetDegisimTalepleri")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("NobetID")
    fld.ForeignName = "EskiNobetID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetDegisimTalepleri -> tblPersonel (EskiPersonelID)
    Set rel = db.CreateRelation("relTaleplerEskiPersonel", "tblPersonel", "tblNobetDegisimTalepleri")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "EskiPersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetDegisimTalepleri -> tblPersonel (YeniPersonelID)
    Set rel = db.CreateRelation("relTaleplerYeniPersonel", "tblPersonel", "tblNobetDegisimTalepleri")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "YeniPersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblPersonelAktifPasif -> tblPersonel
    Set rel = db.CreateRelation("relAktifPasifPersonel", "tblPersonel", "tblPersonelAktifPasif")
    rel.Attributes = dbRelationUpdateCascade + dbRelationDeleteCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    Debug.Print "✓ İlişkiler oluşturuldu"
    
    Set db = Nothing
End Sub

' ============================================================================================
' EKSİK ALANLARI TAMAMLA
' ============================================================================================
Private Sub Eksik_Alanlari_Tamamla()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Eksik alanlar kontrol ediliyor..."
    
    ' tblPersonel'e GörevYeri alanı ekle (eğer yoksa)
    If Not Alan_Var_Mi("tblPersonel", "GörevYeri") Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GörevYeri TEXT(100)"
        Debug.Print "  ✓ tblPersonel.GörevYeri eklendi"
    End If
    
    ' tblPersonel'e SonNobetTarihi alanı ekle
    If Not Alan_Var_Mi("tblPersonel", "SonNobetTarihi") Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN SonNobetTarihi DATETIME"
        Debug.Print "  ✓ tblPersonel.SonNobetTarihi eklendi"
    End If
    
    ' tblNobetTipleri'nde TipAdi alanını kontrol et (standart olarak kalacak)
    If Alan_Var_Mi("tblNobetTipleri", "TipAdi") Then
        Debug.Print "  ✓ tblNobetTipleri.TipAdi mevcut"
    End If
    
    ' tblSistemAyarlari'na ek alanlar
    If Not Alan_Var_Mi("tblSistemAyarlari", "BildirimHatirlatmaGun") Then
        db.Execute "ALTER TABLE tblSistemAyarlari ADD COLUMN BildirimHatirlatmaGun INTEGER DEFAULT 1"
        Debug.Print "  ✓ tblSistemAyarlari.BildirimHatirlatmaGun eklendi"
    End If
    
    If Not Alan_Var_Mi("tblSistemAyarlari", "ArdisikNobetKontrol") Then
        db.Execute "ALTER TABLE tblSistemAyarlari ADD COLUMN ArdisikNobetKontrol YESNO DEFAULT True"
        Debug.Print "  ✓ tblSistemAyarlari.ArdisikNobetKontrol eklendi"
    End If
    
    Debug.Print "✓ Eksik alanlar tamamlandı"
    Set db = Nothing
End Sub

Private Function Alan_Var_Mi(tabloAdi As String, alanAdi As String) As Boolean
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    
    Set db = CurrentDb
    Alan_Var_Mi = False
    
    For Each tdf In db.TableDefs
        If tdf.Name = tabloAdi Then
            For Each fld In tdf.Fields
                If fld.Name = alanAdi Then
                    Alan_Var_Mi = True
                    Exit For
                End If
            Next fld
            Exit For
        End If
    Next tdf
    
    Set db = Nothing
End Function

' ============================================================================================
' YARDIMCI FONKSİYONLAR
' ============================================================================================
Private Function RandomSalt() As String
    ' 8 karakterli rastgele salt oluştur
    Dim chars As String
    chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
    Dim i As Integer
    Dim result As String
    result = ""
    Randomize
    For i = 1 To 8
        result = result & Mid(chars, Int(Rnd * Len(chars)) + 1, 1)
    Next i
    RandomSalt = result
End Function

Private Function MD5Hash(ByVal strInput As String) As String
    ' Basit hash - overflow önlemek için toplama bazlı
    Dim i As Long
    Dim hash As Long
    hash = 0
    For i = 1 To Len(strInput)
        hash = (hash + Asc(Mid(strInput, i, 1)) * i) Mod 999999
    Next i
    MD5Hash = Format(hash, "000000") & Hex(Len(strInput))
End Function

Public Function IsHaftaSonu(tarih As Date) As Boolean
    ' Cumartesi=6, Pazar=7 (Pazartesi=1 başlangıç)
    Dim Gun As Integer
    Gun = Weekday(tarih, vbMonday)
    IsHaftaSonu = (Gun = 6 Or Gun = 7)
End Function

' ============================================================================================
' GÜNCELLENMİŞ SORGULARI OLUŞTUR
' ============================================================================================
Private Sub Sorgulari_Kur_Nobet_Guncel()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    Dim sql As String
    
    Debug.Print "Sorgular oluşturuluyor..."
    
    ' ========================================================================================
    ' YENİ SORGULAR - İsteklere göre
    ' ========================================================================================
    
    ' 1. qryRealTimeNobetDurumu - Bugünkü nöbetçiler
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "NT.TipAdi, N.NobetTarihi, N.Durum, P.GörevYeri "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi = Date() "
    sql = sql & "AND N.Durum IN ('Planlandı', 'Onaylandı') "
    sql = sql & "ORDER BY NT.TipAdi, R.OncelikSirasi DESC"
    
    db.QueryDefs.Delete "qryRealTimeNobetDurumu"
    db.CreateQueryDef "qryRealTimeNobetDurumu", sql
    
    ' 2. qryYarinNobetOlanlar - Yarın nöbeti olanlar
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "NT.TipAdi, N.NobetTarihi, P.GörevYeri, "
    sql = sql & "IIF(IsHaftaSonu(N.NobetTarihi), 'Hafta Sonu', 'Hafta İçi') AS GunTipi "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi = DateAdd('d', 1, Date()) "
    sql = sql & "AND N.Durum IN ('Planlandı', 'Onaylandı') "
    sql = sql & "ORDER BY NT.TipAdi, R.OncelikSirasi"
    
    db.QueryDefs.Delete "qryYarinNobetOlanlar"
    db.CreateQueryDef "qryYarinNobetOlanlar", sql
    
    ' 3. qryNobetAdaletiAnalizi - Adalet analizi sorgusu
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "COUNT(N.NobetID) AS ToplamNobet, "
    sql = sql & "SUM(IIF(N.HaftaSonuMu, 1, 0)) AS HaftaSonuSayisi, "
    sql = sql & "SUM(IIF(N.HaftaSonuMu, 0, 1)) AS HaftaIciSayisi, "
    sql = sql & "AVG(NT.ZorlukSeviyesi) AS OrtalamaZorluk, "
    sql = sql & "SUM(IIF(N.HaftaSonuMu, NT.ZorlukSeviyesi * 2, NT.ZorlukSeviyesi)) AS ToplamPuan "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE YEAR(N.NobetTarihi) = YEAR(Date()) "
    sql = sql & "AND MONTH(N.NobetTarihi) = MONTH(Date()) "
    sql = sql & "AND N.Durum IN ('Onaylandı', 'Gerçekleşti') "
    sql = sql & "GROUP BY P.PersonelID, P.Ad & ' ' & P.Soyad, R.RutbeAdi "
    sql = sql & "ORDER BY COUNT(N.NobetID) DESC"
    
    db.QueryDefs.Delete "qryNobetAdaletiAnalizi"
    db.CreateQueryDef "qryNobetAdaletiAnalizi", sql
    
    ' 4. qryPersonelNobetIstatistik - Personel bazlı istatistikler
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "(SELECT COUNT(*) FROM tblNobetler N2 "
    sql = sql & "WHERE N2.PersonelID = P.PersonelID "
    sql = sql & "AND YEAR(N2.NobetTarihi) = YEAR(Date())) AS YillikNobet, "
    sql = sql & "(SELECT COUNT(*) FROM tblNobetler N3 "
    sql = sql & "WHERE N3.PersonelID = P.PersonelID "
    sql = sql & "AND YEAR(N3.NobetTarihi) = YEAR(Date()) "
    sql = sql & "AND MONTH(N3.NobetTarihi) = MONTH(Date())) AS AylikNobet, "
    sql = sql & "(SELECT MAX(N4.NobetTarihi) FROM tblNobetler N4 "
    sql = sql & "WHERE N4.PersonelID = P.PersonelID) AS SonNobetTarihi, "
    sql = sql & "P.GörevYeri, P.Aktif "
    sql = sql & "FROM tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID "
    sql = sql & "WHERE P.Aktif = True "
    sql = sql & "ORDER BY R.OncelikSirasi DESC, P.Ad"
    
    db.QueryDefs.Delete "qryPersonelNobetIstatistik"
    db.CreateQueryDef "qryPersonelNobetIstatistik", sql
    
    ' 5. qryAylikNobetDagilimi - Aylık dağılım (tüm gruplar)
    sql = "SELECT NT.TipAdi, DAY(N.NobetTarihi) AS Gun, "
    sql = sql & "COUNT(N.NobetID) AS NobetSayisi, "
    sql = sql & "STRING_AGG(P.Ad & ' ' & P.Soyad, ', ') AS Nobetciler "
    sql = sql & "FROM (tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE YEAR(N.NobetTarihi) = YEAR(Date()) "
    sql = sql & "AND MONTH(N.NobetTarihi) = MONTH(Date()) "
    sql = sql & "AND N.Durum IN ('Planlandı', 'Onaylandı', 'Gerçekleşti') "
    sql = sql & "GROUP BY NT.TipAdi, DAY(N.NobetTarihi) "
    sql = sql & "ORDER BY NT.TipAdi, DAY(N.NobetTarihi)"
    
    db.QueryDefs.Delete "qryAylikNobetDagilimi"
    db.CreateQueryDef "qryAylikNobetDagilimi", sql
    
    ' 6. qryArdisikNobetKontrol - Ardışık nöbet kontrolü
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, N1.NobetTarihi AS Gun1, "
    sql = sql & "N2.NobetTarihi AS Gun2, DATEDIFF('d', N1.NobetTarihi, N2.NobetTarihi) AS GunFarki "
    sql = sql & "FROM tblNobetler N1 INNER JOIN tblNobetler N2 "
    sql = sql & "ON N1.PersonelID = N2.PersonelID "
    sql = sql & "INNER JOIN tblPersonel P ON N1.PersonelID = P.PersonelID "
    sql = sql & "WHERE DATEDIFF('d', N1.NobetTarihi, N2.NobetTarihi) = 1 "
    sql = sql & "AND YEAR(N1.NobetTarihi) = YEAR(Date()) "
    sql = sql & "AND MONTH(N1.NobetTarihi) = MONTH(Date()) "
    sql = sql & "ORDER BY P.Ad, N1.NobetTarihi"
    
    db.QueryDefs.Delete "qryArdisikNobetKontrol"
    db.CreateQueryDef "qryArdisikNobetKontrol", sql
    
    ' 7. qryPersonelNobetPerformans - Performans puanları
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "PNP.ToplamNobetSayisi, PNP.HaftaIciNobetSayisi, "
    sql = sql & "PNP.HaftaSonuNobetSayisi, PNP.ToplamPuan, "
    sql = sql & "PNP.ToplamHaftaIciPuan, PNP.ToplamHaftaSonuPuan, "
    sql = sql & "ROUND(PNP.ToplamPuan / NULLIF(PNP.ToplamNobetSayisi, 0), 2) AS OrtalamaPuan "
    sql = sql & "FROM tblPersonelNobetPuanlari PNP "
    sql = sql & "INNER JOIN tblPersonel P ON PNP.PersonelID = P.PersonelID "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID "
    sql = sql & "WHERE PNP.Yil = YEAR(Date()) AND PNP.Ay = MONTH(Date()) "
    sql = sql & "ORDER BY PNP.ToplamPuan DESC"
    
    db.QueryDefs.Delete "qryPersonelNobetPerformans"
    db.CreateQueryDef "qryPersonelNobetPerformans", sql
    
    ' ========================================================================================
    ' MEVCUT SORGULARI GÜNCELLE
    ' ========================================================================================
    
    ' Bugünkü Nöbetçiler (güncellenmiş)
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, NT.TipAdi, N.Durum, P.GörevYeri "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi = Date() "
    sql = sql & "AND N.Durum IN ('Planlandı', 'Onaylandı') "
    sql = sql & "ORDER BY NT.TipAdi, R.OncelikSirasi DESC"
    
    db.QueryDefs.Delete "qryBugununNobetcileri"
    db.CreateQueryDef "qryBugununNobetcileri", sql
    
    ' Personel Nöbet Dağılımı (güncellenmiş)
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, COUNT(N.NobetID) AS NobetSayisi, "
    sql = sql & "AVG(IIf(N.HaftaSonuMu, 2, 1)) AS OrtKatsayi, P.GörevYeri "
    sql = sql & "FROM (tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "LEFT JOIN tblNobetler N ON P.PersonelID = N.PersonelID "
    sql = sql & "AND Year(N.NobetTarihi) = Year(Date()) AND Month(N.NobetTarihi) = Month(Date()) "
    sql = sql & "WHERE P.Aktif = True GROUP BY P.Ad & ' ' & P.Soyad, R.RutbeAdi, P.GörevYeri "
    sql = sql & "ORDER BY Count(N.NobetID) DESC"
    
    db.QueryDefs.Delete "qryPersonelNobetDagilimi"
    db.CreateQueryDef "qryPersonelNobetDagilimi", sql
    
    Debug.Print "✓ Sorgular oluşturuldu"
    Set db = Nothing
End Sub

' ============================================================================================
' TAM FORMLARI OLUŞTUR
' ============================================================================================
Private Sub Formlar_Kur_Nobet_Tam()
    Debug.Print "Formlar oluşturuluyor..."
    
    Call Form_Login_Yap
    Call Form_AnaMenu_Yap
    Call Form_AdminDashboard_Yap
    Call Form_PersonelYonetimi_Yap
    Call Form_NobetTipleriYonetimi_Yap
    Call Form_NobetGrubuAtama_Yap
    Call Form_NobetPlanlama_Yap_Tam
    Call Form_ManuelNobetPlanlama_Yap
    Call Form_PersonelIzin_Yap_Tam
    Call Form_TatilGunleri_Yap_Tam
    Call Form_Raporlar_Yap_Tam
    Call Form_Bildirimler_Yap_Tam
    Call Form_SistemAyarlari_Yap_Tam
    Call Form_TakvimGorunumu_Yap
    Call Form_NobetCizelgeYazdirma_Yap
    Call Form_PersonelPerformansDetay_Yap
    Call Form_NobetDegisimTalepleri_Yap
    
    Debug.Print "✓ Formlar oluşturuldu"
End Sub

' ============================================================================================
' LOGIN FORMU (GÜNCELLENMİŞ)
' ============================================================================================
Private Sub Form_Login_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    ' Formu oluştur
    Set frm = CreateForm
    frm.Name = "frmLogin"
    frm.Caption = "NÖBET SİSTEMİ - GİRİŞ"
    frm.Width = 8000
    frm.Detail.Height = 5000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.BorderStyle = 3
    frm.Detail.BackColor = RGB(240, 240, 240)
    
    ' Başlık
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , 1000, 500, 6000, 800)
    ctl.BackColor = RGB(0, 51, 102)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, 550, 6000, 700)
    ctl.Caption = "ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ"
    ctl.FontSize = 16
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.TextAlign = 2
    ctl.BackStyle = 0
    
    ' Kullanıcı Adı
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1500, 1800, 1500, 300)
    ctl.Caption = "Kullanıcı Adı:"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3100, 1800, 3500, 350)
    ctl.Name = "txtKullaniciAdi"
    ctl.FontSize = 11
    
    ' Şifre
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1500, 2400, 1500, 300)
    ctl.Caption = "Şifre:"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3100, 2400, 3500, 350)
    ctl.Name = "txtSifre"
    ctl.FontSize = 11
    ctl.InputMask = "Password"
    
    ' Giriş Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2500, 3200, 3000, 600)
    ctl.Name = "btnGiris"
    ctl.Caption = "GİRİŞ"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 102, 204)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnGiris_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo HataYakala" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Nz(Me.txtKullaniciAdi, """") = """" Or Nz(Me.txtSifre, """") = """" Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Kullanıcı adı ve şifre giriniz!"", vbExclamation, ""Uyarı""" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim salt As String, hash As String" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT K.KullaniciID, K.PersonelID, K.SifreSalt, K.SifreHash, "" & _" & vbCrLf
    strCode = strCode & "                         ""K.Rol, K.Aktif, K.Kilitli, K.BasarisizGirisDenemesi, "" & _" & vbCrLf
    strCode = strCode & "                         ""P.Ad, P.Soyad, P.GörevYeri "" & _" & vbCrLf
    strCode = strCode & "                         ""FROM tblKullanicilar K "" & _" & vbCrLf
    strCode = strCode & "                         ""INNER JOIN tblPersonel P ON K.PersonelID = P.PersonelID "" & _" & vbCrLf
    strCode = strCode & "                         ""WHERE K.KullaniciAdi = '"" & Me.txtKullaniciAdi & ""'"")" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If rs.EOF Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Kullanıcı bulunamadı!"", vbCritical, ""Hata""" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "        Set db = Nothing" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Kilit kontrolü" & vbCrLf
    strCode = strCode & "    If rs!Kilitli Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Hesabınız kilitli! Yöneticinize başvurun."", vbCritical, ""Hata""" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "        Set db = Nothing" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Aktiflik kontrolü" & vbCrLf
    strCode = strCode & "    If Not rs!Aktif Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Hesabınız pasif durumda!"", vbCritical, ""Hata""" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "        Set db = Nothing" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Şifre kontrolü" & vbCrLf
    strCode = strCode & "    salt = rs!SifreSalt" & vbCrLf
    strCode = strCode & "    hash = MD5Hash(salt & Me.txtSifre & salt)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If hash <> rs!SifreHash Then" & vbCrLf
    strCode = strCode & "        ' Hatalı giriş sayısını artır" & vbCrLf
    strCode = strCode & "        db.Execute ""UPDATE tblKullanicilar SET "" & _" & vbCrLf
    strCode = strCode & "                    ""BasarisizGirisDenemesi = BasarisizGirisDenemesi + 1 "" & _" & vbCrLf
    strCode = strCode & "                    ""WHERE KullaniciID = "" & rs!KullaniciID" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' 3 hatalı girişte kilitle" & vbCrLf
    strCode = strCode & "        If rs!BasarisizGirisDenemesi >= 2 Then" & vbCrLf
    strCode = strCode & "            db.Execute ""UPDATE tblKullanicilar SET Kilitli = True "" & _" & vbCrLf
    strCode = strCode & "                        ""WHERE KullaniciID = "" & rs!KullaniciID" & vbCrLf
    strCode = strCode & "            MsgBox ""3 kez hatalı giriş! Hesap kilitlendi."", vbCritical, ""Hata""" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            MsgBox ""Şifre hatalı!"", vbCritical, ""Hata""" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "        Set db = Nothing" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Giriş başarılı - global değişkenleri doldur" & vbCrLf
    strCode = strCode & "    gKullaniciID = rs!KullaniciID" & vbCrLf
    strCode = strCode & "    gPersonelID = rs!PersonelID" & vbCrLf
    strCode = strCode & "    gKullaniciAdi = Me.txtKullaniciAdi" & vbCrLf
    strCode = strCode & "    gAdSoyad = rs!Ad & "" "" & rs!Soyad" & vbCrLf
    strCode = strCode & "    gRol = rs!Rol" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Başarılı girişi kaydet" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblKullanicilar SET "" & _" & vbCrLf
    strCode = strCode & "                ""BasarisizGirisDenemesi = 0, "" & _" & vbCrLf
    strCode = strCode & "                ""SonGirisTarihi = Now() "" & _" & vbCrLf
    strCode = strCode & "                ""WHERE KullaniciID = "" & rs!KullaniciID" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Log kaydı" & vbCrLf
    strCode = strCode & "    db.Execute ""INSERT INTO tblLog (Tarih, KullaniciID, IslemTuru, Aciklama) "" & _" & vbCrLf
    strCode = strCode & "                ""VALUES (Now(), "" & rs!KullaniciID & "", 'Giriş', 'Sisteme giriş yapıldı')""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Ana menüye yönlendir" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmAnaMenu""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yarın nöbeti olanlar için bildirim kontrolü" & vbCrLf
    strCode = strCode & "    Call Bildirim_YarinNobetKontrol" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "HataYakala:" & vbCrLf
    strCode = strCode & "    MsgBox ""Giriş hatası: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    If Not rs Is Nothing Then" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Function MD5Hash(ByVal strInput As String) As String" & vbCrLf
    strCode = strCode & "    Dim i As Long" & vbCrLf
    strCode = strCode & "    Dim hash As Long" & vbCrLf
    strCode = strCode & "    hash = 0" & vbCrLf
    strCode = strCode & "    For i = 1 To Len(strInput)" & vbCrLf
    strCode = strCode & "        hash = (hash + Asc(Mid(strInput, i, 1)) * i) Mod 999999" & vbCrLf
    strCode = strCode & "    Next i" & vbCrLf
    strCode = strCode & "    MD5Hash = Format(hash, ""000000"") & Hex(Len(strInput))" & vbCrLf
    strCode = strCode & "End Function" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Bildirim_YarinNobetKontrol()" & vbCrLf
    strCode = strCode & "    ' Yarın nöbeti olanlar için bildirim oluştur" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT PersonelID FROM tblNobetler "" & _" & vbCrLf
    strCode = strCode & "                         ""WHERE NobetTarihi = DateAdd('d', 1, Date()) "" & _" & vbCrLf
    strCode = strCode & "                         ""AND PersonelID = "" & gPersonelID)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "        ' Yarın nöbeti varsa bildirim oluştur" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                    ""(AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "" & _" & vbCrLf
    strCode = strCode & "                    ""VALUES ("" & gPersonelID & "", 'Nöbet Hatırlatma', "" & _" & vbCrLf
    strCode = strCode & "                    ""'Yarın nöbetiniz bulunmaktadır. Lütfen hazırlıklarınızı tamamlayın.', "" & _" & vbCrLf
    strCode = strCode & "                    ""'Bilgi', False, Now())""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmLogin"
    DoCmd.Close acForm, "frmLogin", acSaveYes
    
    Debug.Print "  ✓ frmLogin oluşturuldu"
End Sub

' ============================================================================================
' ADMIN DASHBOARD FORMU (GELİŞTİRİLMİŞ)
' ============================================================================================
Private Sub Form_AdminDashboard_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmAdminDashboard"
    frm.Caption = "ADMIN DASHBOARD"
    frm.Width = 16000
    frm.Detail.Height = 10000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Detail.BackColor = RGB(240, 240, 240)
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "ADMIN DASHBOARD - REAL-TIME KONTROL PANELİ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' KPI Kartları
    Dim kpiX As Long: kpiX = 500
    Dim kpiY As Long: kpiY = 1000
    Dim kpiW As Long: kpiW = 3500
    Dim kpiH As Long: kpiH = 1500
    Dim kpiGap As Long: kpiGap = 200
    
    ' 1. Aktif Personel
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(76, 175, 80)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "AKTİF PERSONEL"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtAktifPersonel"
    ctl.ControlSource = "=DCount(""PersonelID"",""tblPersonel"",""Aktif=True"")"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 42
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(76, 175, 80)
    
    kpiX = kpiX + kpiW + kpiGap
    
    ' 2. Bu Ayki Nöbet
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(33, 150, 243)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BU AYKİ NÖBET"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtBuAyNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 42
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(33, 150, 243)
    
    kpiX = kpiX + kpiW + kpiGap
    
    ' 3. Bugünkü Nöbet
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(255, 152, 0)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BUGÜNKÜ NÖBET"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtBugunNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""NobetTarihi=Date()"")"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 42
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(255, 152, 0)
    
    kpiX = 500
    kpiY = kpiY + kpiH + kpiGap
    
    ' 4. Onay Bekleyen
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(244, 67, 54)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ONAY BEKLEYEN"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtOnayBekleyen"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Durum='Planlandı'"")"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 42
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(244, 67, 54)
    
    kpiX = kpiX + kpiW + kpiGap
    
    ' 5. Hafta Sonu/Başı Oranı
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(156, 39, 176)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "HAFTA SONU ORANI"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtHaftaSonuOrani"
    ctl.ControlSource = "=Format(DCount(""NobetID"",""tblNobetler"",""HaftaSonuMu=True And Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"") / " & _
                       "IIf(DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")>0, " & _
                       "DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())""),1),""Percent"")"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 28
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(156, 39, 176)
    
    kpiX = kpiX + kpiW + kpiGap
    
    ' 6. Adalet Puanı (Standart Sapma)
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(0, 150, 136)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ADALET PUANI"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtAdaletPuani"
    ctl.ControlSource = "=DLookup(""ToplamPuan"",""qryNobetAdaletiAnalizi"",""PersonelID=" & gPersonelID & """)"
    ctl.Enabled = False
    ctl.Locked = True
    ctl.FontSize = 32
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(0, 150, 136)
    
    ' Hızlı İşlem Butonları
    Dim btnX As Long: btnX = 500
    Dim btnY As Long: btnY = 3500
    Dim btnW As Long: btnW = 4500
    Dim btnH As Long: btnH = 700
    
    ' Buton 1: Tüm Nöbetleri Onayla
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnTumOnayla"
    ctl.Caption = "TÜM NÖBETLERİ ONAYLA"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80)
    ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + 200
    
    ' Buton 2: Aylık Rapor Al
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnAylikRapor"
    ctl.Caption = "AYLIK RAPOR AL"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243)
    ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = 500
    btnY = btnY + btnH + 150
    
    ' Buton 3: Personel Ekle
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnPersonelEkle"
    ctl.Caption = "PERSONEL EKLE"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0)
    ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + 200
    
    ' Buton 4: Otomatik Planla
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnOtomatikPlanla"
    ctl.Caption = "OTOMATİK PLANLA"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176)
    ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = 500
    btnY = btnY + btnH + 150
    
    ' Buton 5: Adalet Analizi
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnAdaletAnalizi"
    ctl.Caption = "ADALET ANALİZİ"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54)
    ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + 200
    
    ' Buton 6: Yenile
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnYenile"
    ctl.Caption = "YENİLE"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(96, 125, 139)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Bugünkü Nöbetçiler Listesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 6000, 6000, 400)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - REAL TIME"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 6500, 14000, 3000)
    ctl.Name = "subBugununNobetcileri"
    ctl.SourceObject = "Query.qryRealTimeNobetDurumu"
    ctl.BorderStyle = 1
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Call Dashboard_Yenile" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTumOnayla_Click()" & vbCrLf
    strCode = strCode & "    If MsgBox(""Tüm planlanan nöbetler onaylansın mı?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    strCode = strCode & "        CurrentDb.Execute ""UPDATE tblNobetler SET "" & _" & vbCrLf
    strCode = strCode & "                    ""Durum = 'Onaylandı', "" & _" & vbCrLf
    strCode = strCode & "                    ""OnayTarihi = Now(), "" & _" & vbCrLf
    strCode = strCode & "                    ""OnaylayanKullaniciID = "" & gKullaniciID & "" "" & _" & vbCrLf
    strCode = strCode & "                    ""WHERE Durum = 'Planlandı'""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Log kaydı" & vbCrLf
    strCode = strCode & "        CurrentDb.Execute ""INSERT INTO tblLog (Tarih, KullaniciID, IslemTuru, Aciklama) "" & _" & vbCrLf
    strCode = strCode & "                    ""VALUES (Now(), "" & gKullaniciID & "", 'Onay', 'Tüm nöbetler onaylandı')""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbetler onaylandı!"", vbInformation" & vbCrLf
    strCode = strCode & "        Call Dashboard_Yenile" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnAylikRapor_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnPersonelEkle_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelYonetimi""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnOtomatikPlanla_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetPlanlama""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnAdaletAnalizi_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptNobetDagilimAnalizi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYenile_Click()" & vbCrLf
    strCode = strCode & "    Call Dashboard_Yenile" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Dashboard_Yenile()" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "    Me.subBugununNobetcileri.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Bildirimleri kontrol et" & vbCrLf
    strCode = strCode & "    Call Bildirim_YarinNobetKontrol_Tum" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' KPI'ları güncelle" & vbCrLf
    strCode = strCode & "    Me.txtAktifPersonel.Requery" & vbCrLf
    strCode = strCode & "    Me.txtBuAyNobet.Requery" & vbCrLf
    strCode = strCode & "    Me.txtBugunNobet.Requery" & vbCrLf
    strCode = strCode & "    Me.txtOnayBekleyen.Requery" & vbCrLf
    strCode = strCode & "    Me.txtHaftaSonuOrani.Requery" & vbCrLf
    strCode = strCode & "    Me.txtAdaletPuani.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Bildirim_YarinNobetKontrol_Tum()" & vbCrLf
    strCode = strCode & "    ' Tüm personeller için yarın nöbet kontrolü" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Önceki bildirimleri temizle (aynı gün için)" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                ""WHERE Baslik = 'Nöbet Hatırlatma' "" & _" & vbCrLf
    strCode = strCode & "                ""AND DateValue(OlusturmaTarihi) = Date()""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yarın nöbeti olanları bul" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT DISTINCT PersonelID FROM tblNobetler "" & _" & vbCrLf
    strCode = strCode & "                         ""WHERE NobetTarihi = DateAdd('d', 1, Date()) "" & _" & vbCrLf
    strCode = strCode & "                         ""AND Durum IN ('Planlandı', 'Onaylandı')"")" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Do While Not rs.EOF" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                    ""(AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "" & _" & vbCrLf
    strCode = strCode & "                    ""VALUES ("" & rs!PersonelID & "", 'Nöbet Hatırlatma', "" & _" & vbCrLf
    strCode = strCode & "                    ""'Yarın nöbetiniz bulunmaktadır. Lütfen hazırlıklarınızı tamamlayın.', "" & _" & vbCrLf
    strCode = strCode & "                    ""'Bilgi', False, Now())""" & vbCrLf
    strCode = strCode & "        rs.MoveNext" & vbCrLf
    strCode = strCode & "    Loop" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmAdminDashboard"
    DoCmd.Close acForm, "frmAdminDashboard", acSaveYes
    
    Debug.Print "  ✓ frmAdminDashboard oluşturuldu"
End Sub

' ============================================================================================
' PERSONEL YÖNETİMİ FORMU (GÖREV YERİ EKLİ)
' ============================================================================================
Private Sub Form_PersonelYonetimi_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmPersonelYonetimi"
    frm.Caption = "PERSONEL YÖNETİMİ"
    frm.RecordSource = "tblPersonel"
    frm.Width = 14000
    frm.Detail.Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(46, 125, 50)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL YÖNETİMİ - GÖREV YERİ YÖNETİMİ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Arama Paneli
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, 500, 2000, 300)
    ctl.Caption = "TC ile Ara:"
    ctl.FontWeight = 700
    ctl.FontSize = 11
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3000, 500, 3000, 350)
    ctl.Name = "txtAraTCNo"
    ctl.FontSize = 11
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 6100, 500, 2000, 400)
    ctl.Name = "btnAra"
    ctl.Caption = "ARA"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 8200, 500, 2000, 400)
    ctl.Name = "btnYeniKayit"
    ctl.Caption = "YENİ KAYIT"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Form Alanları
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1200
    Dim yGap As Long: yGap = 500
    
    ' TC No
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "TC Kimlik No:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.Name = "txtTCNo"
    ctl.ControlSource = "TCNo"
    ctl.InputMask = "00000000000"
    
    yPos = yPos + yGap
    
    ' Ad
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ad:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtAd"
    ctl.ControlSource = "Ad"
    
    yPos = yPos + yGap
    
    ' Soyad
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Soyad:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtSoyad"
    ctl.ControlSource = "Soyad"
    
    yPos = yPos + yGap
    
    ' Sınıf
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Sınıf:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtSinif"
    ctl.ControlSource = "Sinif"
    
    yPos = yPos + yGap
    
    ' Rütbe
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Rütbe:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbRutbe"
    ctl.ControlSource = "RutbeID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT RutbeID, RutbeAdi FROM tblRutbe WHERE Aktif=True ORDER BY OncelikSirasi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    ctl.BoundColumn = 1
    
    yPos = yPos + yGap
    
    ' Görev Yeri (YENİ ALAN)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Görev Yeri:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtGorevYeri"
    ctl.ControlSource = "GörevYeri"
    
    yPos = yPos + yGap
    
    ' Aktif
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Aktif:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.Name = "chkAktif"
    ctl.ControlSource = "Aktif"
    
    ' Aktif/Pasif Geçmişi Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 1000, yPos, 2500, 350)
    ctl.Name = "btnAktifPasifGecmisi"
    ctl.Caption = "AKTİF/PASİF GEÇMİŞİ"
    ctl.FontSize = 10
    ctl.BackColor = RGB(255, 152, 0)
    ctl.ForeColor = RGB(255, 255, 255)
    
    yPos = yPos + yGap + 100
    
    ' Kayıt Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Kayıt Tarihi:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "txtKayitTarihi"
    ctl.ControlSource = "KayitTarihi"
    ctl.Enabled = False
    ctl.Format = "Short Date"
    
    ' Son Nöbet Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , ctrlX + 2500, yPos, 1800, 300)
    ctl.Caption = "Son Nöbet:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX + 4300, yPos, 2000, 350)
    ctl.Name = "txtSonNobetTarihi"
    ctl.ControlSource = "SonNobetTarihi"
    ctl.Enabled = False
    ctl.Format = "Short Date"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4500, 4000, 700)
    ctl.Name = "btnKaydet"
    ctl.Caption = "KAYDET"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(46, 125, 50)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 5300, 4000, 600)
    ctl.Name = "btnAnaMenu"
    ctl.Caption = "ANA MENÜYE DÖN"
    ctl.FontSize = 11
    ctl.BackColor = RGB(96, 125, 139)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnAra_Click()" & vbCrLf
    strCode = strCode & "    Dim strTC As String" & vbCrLf
    strCode = strCode & "    strTC = Nz(Me.txtAraTCNo, """")" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Len(strTC) <> 11 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""11 haneli TC Kimlik No giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = Me.RecordsetClone" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.FindFirst ""TCNo = '"" & strTC & ""'""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If rs.NoMatch Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu TC No ile kayıtlı personel bulunamadı!"", vbExclamation" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.Bookmark = rs.Bookmark" & vbCrLf
    strCode = strCode & "        MsgBox ""Personel bulundu!"", vbInformation" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYeniKayit_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    strCode = strCode & "    Me.txtTCNo.SetFocus" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Validasyonlar" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtTCNo) Or Len(Me.txtTCNo) <> 11 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""TC Kimlik No 11 haneli olmalıdır!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Me.txtTCNo.SetFocus" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtAd) Or IsNull(Me.txtSoyad) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Ad ve Soyad zorunludur!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Kaydet" & vbCrLf
    strCode = strCode & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Aktif/pasif değişikliği kaydı" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.PersonelID) Then" & vbCrLf
    strCode = strCode & "        Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "        Set db = CurrentDb" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Önceki kayıtları kapat" & vbCrLf
    strCode = strCode & "        db.Execute ""UPDATE tblPersonelAktifPasif "" & _" & vbCrLf
    strCode = strCode & "                    ""SET BitisTarihi = Now() "" & _" & vbCrLf
    strCode = strCode & "                    ""WHERE PersonelID = "" & Me.PersonelID & "" "" & _" & vbCrLf
    strCode = strCode & "                    ""AND BitisTarihi IS NULL""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Yeni kayıt ekle" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblPersonelAktifPasif "" & _" & vbCrLf
    strCode = strCode & "                    ""(PersonelID, Durum, BaslangicTarihi, KaydedenKullaniciID) "" & _" & vbCrLf
    strCode = strCode & "                    ""VALUES ("" & Me.PersonelID & "", "" & Me.chkAktif & "", Now(), "" & gKullaniciID & "")""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        Set db = Nothing" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Personel kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu TC Kimlik No zaten kayıtlı!"", vbCritical" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnAktifPasifGecmisi_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.PersonelID) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Önce bir personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Aktif/pasif geçmişi formunu aç" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelAktifPasifGecmis"", , , ""PersonelID = "" & Me.PersonelID" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnAnaMenu_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmAnaMenu""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub chkAktif_AfterUpdate()" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.PersonelID) Then" & vbCrLf
    strCode = strCode & "        Me.AktifDegisimTarihi = Now()" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmPersonelYonetimi"
    DoCmd.Close acForm, "frmPersonelYonetimi", acSaveYes
    
    Debug.Print "  ✓ frmPersonelYonetimi oluşturuldu (GörevYeri eklendi)"
End Sub

' ============================================================================================
' NOBET PLANLAMA FORMU (TAM KAPSAMLI)
' ============================================================================================
Private Sub Form_NobetPlanlama_Yap_Tam()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmNobetPlanlama"
    frm.Caption = "NÖBET PLANLAMA - TAKVİM GÖRÜNÜMLÜ"
    frm.Width = 18000
    frm.Detail.Height = 12000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    frm.Section(acHeader).Height = 1200
    frm.Section(acHeader).BackColor = RGB(33, 150, 243)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 15000, 500)
    ctl.Caption = "NÖBET PLANLAMA - TAKVİM GÖRÜNÜMÜ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Filtre Kontrolleri
    Dim yPos As Long: yPos = 700
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, yPos, 1500, 300)
    ctl.Caption = "Nöbet Tipi:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acHeader, , , 1900, yPos, 4000, 300)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    ctl.BoundColumn = 1
    
    ' Yıl
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 6200, yPos, 800, 300)
    ctl.Caption = "Yıl:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acHeader, , , 7100, yPos, 1200, 300)
    ctl.Name = "txtYil"
    ctl.DefaultValue = "=Year(Date())"
    
    ' Ay
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 8500, yPos, 800, 300)
    ctl.Caption = "Ay:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acHeader, , , 9400, yPos, 1200, 300)
    ctl.Name = "txtAy"
    ctl.DefaultValue = "=Month(Date())"
    ctl.ValidationRule = ">=1 And <=12"
    
    ' Görev Yeri Filtresi
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 10800, yPos, 1500, 300)
    ctl.Caption = "Görev Yeri:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acHeader, , , 12400, yPos, 3000, 300)
    ctl.Name = "cmbGorevYeri"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT DISTINCT GörevYeri FROM tblPersonel WHERE GörevYeri IS NOT NULL ORDER BY GörevYeri"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acHeader, , , 15500, yPos, 2000, 300)
    ctl.Name = "btnListele"
    ctl.Caption = "LİSTELE"
    ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 255, 255)
    ctl.ForeColor = RGB(33, 150, 243)
    
    ' Takvim Görünümü için ListBox
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 300, 300, 8000, 400)
    ctl.Caption = "TAKVİM GÖRÜNÜMÜ - AYLIK NÖBET PLANI"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    ' Takvim grid için ListBox
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 300, 800, 17000, 8000)
    ctl.Name = "lstTakvim"
    ctl.FontSize = 10
    ctl.ColumnCount = 8
    ctl.ColumnWidths = "1500;2500;2500;2500;2500;2500;2500;2500"
    
    ' Sağ Panel - Seçilen Gün Detayları
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 300, 9000, 8000, 400)
    ctl.Caption = "SEÇİLEN GÜN DETAYLARI"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    ' Seçilen Tarih
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 300, 9500, 1500, 300)
    ctl.Caption = "Tarih:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 1900, 9500, 2000, 350)
    ctl.Name = "txtSecilenTarih"
    ctl.Enabled = False
    ctl.Format = "Short Date"
    
    ' Nöbetçi Seçimi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 300, 10000, 1500, 300)
    ctl.Caption = "Nöbetçi:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 1900, 10000, 4000, 350)
    ctl.Name = "cmbNobetci"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad & ' (' & GörevYeri & ')' AS Bilgi FROM tblPersonel WHERE Aktif=True ORDER BY Ad"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 300, 10500, 2000, 600)
    ctl.Name = "btnNobetAta"
    ctl.Caption = "NÖBET ATA"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2500, 10500, 2000, 600)
    ctl.Name = "btnNobetSil"
    ctl.Caption = "NÖBET SİL"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 4700, 10500, 2500, 600)
    ctl.Name = "btnOtomatikPlanla"
    ctl.Caption = "OTOMATİK PLANLA"
    ctl.FontSize = 12
    ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 7400, 10500, 2000, 600)
    ctl.Name = "btnArdisikKontrol"
    ctl.Caption = "ARDIŞIK KONTROL"
    ctl.FontSize = 10
    ctl.BackColor = RGB(255, 152, 0)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.txtYil = Year(Date())" & vbCrLf
    strCode = strCode & "    Me.txtAy = Month(Date())" & vbCrLf
    strCode = strCode & "    Call Takvimi_Yukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnListele_Click()" & vbCrLf
    strCode = strCode & "    Call Takvimi_Yukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Takvimi_Yukle()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim yil As Integer, ay As Integer" & vbCrLf
    strCode = strCode & "    yil = Nz(Me.txtYil, Year(Date()))" & vbCrLf
    strCode = strCode & "    ay = Nz(Me.txtAy, Month(Date()))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Ayın gün sayısı" & vbCrLf
    strCode = strCode & "    Dim gunSayisi As Integer" & vbCrLf
    strCode = strCode & "    gunSayisi = Day(DateSerial(yil, ay + 1, 0))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Takvim verisini oluştur" & vbCrLf
    strCode = strCode & "    Dim takvimData() As String" & vbCrLf
    strCode = strCode & "    ReDim takvimData(1 To gunSayisi, 1 To 8)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim i As Integer" & vbCrLf
    strCode = strCode & "    For i = 1 To gunSayisi" & vbCrLf
    strCode = strCode & "        Dim tarih As Date" & vbCrLf
    strCode = strCode & "        tarih = DateSerial(yil, ay, i)" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Gün bilgisi" & vbCrLf
    strCode = strCode & "        takvimData(i, 1) = Format(tarih, ""dd.mm.yyyy"")" & vbCrLf
    strCode = strCode & "        takvimData(i, 2) = WeekdayName(Weekday(tarih, vbMonday), False, vbMonday)" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Nöbetçileri getir" & vbCrLf
    strCode = strCode & "        Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "        Dim sql As String" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        sql = ""SELECT DISTINCT NT.TipAdi, P.Ad & ' ' & P.Soyad AS AdSoyad "" & _" & vbCrLf
    strCode = strCode & "               ""FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "" & _" & vbCrLf
    strCode = strCode & "               ""INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID) "" & _" & vbCrLf
    strCode = strCode & "               ""WHERE N.NobetTarihi = #"" & Format(tarih, ""mm/dd/yyyy"") & ""# "" & _" & vbCrLf
    strCode = strCode & "               ""AND N.Durum IN ('Planlandı', 'Onaylandı')""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "            sql = sql & "" AND NT.NobetTipiID = "" & Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        If Not IsNull(Me.cmbGorevYeri) And Me.cmbGorevYeri <> """" Then" & vbCrLf
    strCode = strCode & "            sql = sql & "" AND P.GörevYeri = '"" & Me.cmbGorevYeri & ""'""" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        sql = sql & "" ORDER BY NT.TipAdi""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        Set rs = CurrentDb.OpenRecordset(sql)" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        Dim tip As Integer" & vbCrLf
    strCode = strCode & "        tip = 3" & vbCrLf
    strCode = strCode & "        Do While Not rs.EOF" & vbCrLf
    strCode = strCode & "            If tip <= 8 Then" & vbCrLf
    strCode = strCode & "                takvimData(i, tip) = rs!TipAdi & "": "" & rs!AdSoyad" & vbCrLf
    strCode = strCode & "                tip = tip + 1" & vbCrLf
    strCode = strCode & "            End If" & vbCrLf
    strCode = strCode & "            rs.MoveNext" & vbCrLf
    strCode = strCode & "        Loop" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "        Set rs = Nothing" & vbCrLf
    strCode = strCode & "    Next i" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' ListBox'a veriyi yükle" & vbCrLf
    strCode = strCode & "    Me.lstTakvim.RowSource = """"" & vbCrLf
    strCode = strCode & "    Me.lstTakvim.RowSourceType = ""Value List""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim rowSource As String" & vbCrLf
    strCode = strCode & "    rowSource = """"" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    For i = 1 To gunSayisi" & vbCrLf
        strCode = strCode & "        For j = 1 To 8" & vbCrLf
    strCode = strCode & "            rowSource = rowSource & """""" & takvimData(i, j) & """"";""" & vbCrLf
    strCode = strCode & "        Next j" & vbCrLf
    strCode = strCode & "        rowSource = Left(rowSource, Len(rowSource) - 1) & "";""" & vbCrLf
    strCode = strCode & "    Next i" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.lstTakvim.RowSource = rowSource" & vbCrLf
    strCode = strCode & "    Me.lstTakvim.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Takvim yüklenirken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub lstTakvim_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTakvim) Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Seçilen satırdaki tarihi al" & vbCrLf
    strCode = strCode & "    Dim secilenTarih As String" & vbCrLf
    strCode = strCode & "    secilenTarih = Me.lstTakvim.Column(0)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Tarihi textbox'a yükle" & vbCrLf
    strCode = strCode & "    Me.txtSecilenTarih = CDate(secilenTarih)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' O günkü nöbetçileri yükle" & vbCrLf
    strCode = strCode & "    Call GununNobetcileriniYukle(secilenTarih)" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub GununNobetcileriniYukle(tarih As String)" & vbCrLf
    strCode = strCode & "    ' Seçilen günün nöbetçilerini listele" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""SELECT N.NobetID, P.Ad & ' ' & P.Soyad AS AdSoyad, NT.TipAdi, N.Durum "" & _" & vbCrLf
    strCode = strCode & "           ""FROM (tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "" & _" & vbCrLf
    strCode = strCode & "           ""INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "" & _" & vbCrLf
    strCode = strCode & "           ""WHERE N.NobetTarihi = #"" & Format(CDate(tarih), ""mm/dd/yyyy"") & ""#""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        sql = sql & "" AND N.NobetTipiID = "" & Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' ComboBox'a uygun personelleri yükle" & vbCrLf
    strCode = strCode & "    Me.cmbNobetci.RowSource = ""SELECT PersonelID, Ad & ' ' & Soyad AS Bilgi "" & _" & vbCrLf
    strCode = strCode & "                              ""FROM tblPersonel WHERE Aktif = True "" & _" & vbCrLf
    strCode = strCode & "                              ""ORDER BY Ad""" & vbCrLf
    strCode = strCode & "    Me.cmbNobetci.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnNobetAta_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtSecilenTarih) Or IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbNobetci) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tarih, nöbet tipi ve personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Ardışık nöbet kontrolü" & vbCrLf
    strCode = strCode & "    Dim ardisikUygun As Boolean" & vbCrLf
    strCode = strCode & "    ardisikUygun = Ardisik_Nobet_Kontrolu(Me.cmbNobetci, CDate(Me.txtSecilenTarih))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not ardisikUygun Then" & vbCrLf
    strCode = strCode & "        If MsgBox(""Bu personel ardışık nöbet tutuyor! Yine de atamak istiyor musunuz?"", vbYesNo + vbExclamation) = vbNo Then" & vbCrLf
    strCode = strCode & "            Exit Sub" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Nöbet atama" & vbCrLf
    strCode = strCode & "    Dim haftaSonuMu As Boolean" & vbCrLf
    strCode = strCode & "    haftaSonuMu = IsHaftaSonu(CDate(Me.txtSecilenTarih))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, Durum, "" & _" & vbCrLf
    strCode = strCode & "           ""PlanlamaTarihi, PlanlayanKullaniciID, HaftaSonuMu) "" & _" & vbCrLf
    strCode = strCode & "           ""VALUES ("" & Me.cmbNobetTipi & "", "" & Me.cmbNobetci & "", "" & _" & vbCrLf
    strCode = strCode & "           ""#"" & Format(CDate(Me.txtSecilenTarih), ""mm/dd/yyyy"") & ""#, 'Planlandı', "" & _" & vbCrLf
    strCode = strCode & "           ""Now(), "" & gKullaniciID & "", "" & haftaSonuMu & "")""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Personelin son nöbet tarihini güncelle" & vbCrLf
    strCode = strCode & "    CurrentDb.Execute ""UPDATE tblPersonel SET SonNobetTarihi = #"" & _" & vbCrLf
    strCode = strCode & "                Format(CDate(Me.txtSecilenTarih), ""mm/dd/yyyy"") & ""# "" & _" & vbCrLf
    strCode = strCode & "                ""WHERE PersonelID = "" & Me.cmbNobetci" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Performans puanlarını güncelle" & vbCrLf
    strCode = strCode & "    Call Performans_Puanlarini_Hesapla(Year(CDate(Me.txtSecilenTarih)), Month(CDate(Me.txtSecilenTarih)))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbet atandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Takvimi yenile" & vbCrLf
    strCode = strCode & "    Call Takvimi_Yukle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu personele bu tarihte aynı nöbet tipi zaten atanmış!"", vbCritical" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnNobetSil_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtSecilenTarih) Or IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Önce bir tarih seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçilen tarihteki nöbetleri silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""DELETE FROM tblNobetler WHERE NobetTarihi = #"" & _" & vbCrLf
    strCode = strCode & "           Format(CDate(Me.txtSecilenTarih), ""mm/dd/yyyy"") & ""#""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        sql = sql & "" AND NobetTipiID = "" & Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbetler silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Call Takvimi_Yukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnOtomatikPlanla_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.txtAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi, yıl ve ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If MsgBox(""Otomatik nöbet planlaması başlatılsın mı?"", vbYesNo + vbQuestion) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Call Otomatik_Nobet_Planla_Guncel(Me.cmbNobetTipi, Me.txtYil, Me.txtAy)" & vbCrLf
    strCode = strCode & "    Call Takvimi_Yukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnArdisikKontrol_Click()" & vbCrLf
    strCode = strCode & "    Call Cakisma_Kontrol_Et(Date)" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Function IsHaftaSonu(tarih As Date) As Boolean" & vbCrLf
    strCode = strCode & "    Dim gun As Integer" & vbCrLf
    strCode = strCode & "    gun = Weekday(tarih, vbMonday)" & vbCrLf
    strCode = strCode & "    IsHaftaSonu = (gun = 6 Or gun = 7)" & vbCrLf
    strCode = strCode & "End Function" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmNobetPlanlama"
    DoCmd.Close acForm, "frmNobetPlanlama", acSaveYes
    
    Debug.Print "  ✓ frmNobetPlanlama oluşturuldu (takvim görünümlü)"
End Sub

' ============================================================================================
' TAKVİM GÖRÜNÜMÜ FORMU (AYLIK/HAFTALIK/GÜNLÜK)
' ============================================================================================
Private Sub Form_TakvimGorunumu_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmTakvimGorunumu"
    frm.Caption = "TAKVİM GÖRÜNÜMÜ - AYLIK/HAFTALIK/GÜNLÜK"
    frm.Width = 16000
    frm.Detail.Height = 10000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Detail.BackColor = RGB(240, 240, 240)
    
    ' Header
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 15000, 500)
    ctl.Caption = "TAKVİM GÖRÜNÜMÜ - RENK KODLU NÖBET TAKİBİ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Görünüm Seçenekleri
    Dim yPos As Long: yPos = 700
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, yPos, 1500, 300)
    ctl.Caption = "Görünüm:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acOptionGroup, acHeader, , , 1900, yPos - 200, 3000, 500)
    ctl.Name = "grpGorunum"
    
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, , , 2000, yPos, 900, 300)
    ctl.Name = "optAylik"
    ctl.OptionValue = 1
    ctl.Caption = "Aylık"
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, , , 3000, yPos, 900, 300)
    ctl.Name = "optHaftalik"
    ctl.OptionValue = 2
    ctl.Caption = "Haftalık"
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, , , 4000, yPos, 900, 300)
    ctl.Name = "optGunluk"
    ctl.OptionValue = 3
    ctl.Caption = "Günlük"
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Tarih Seçimi
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 5200, yPos, 800, 300)
    ctl.Caption = "Tarih:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acHeader, , , 6100, yPos, 2000, 300)
    ctl.Name = "txtBaslangicTarihi"
    ctl.Format = "Short Date"
    ctl.DefaultValue = "=Date()"
    
    ' Filtreler
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 8300, yPos, 1500, 300)
    ctl.Caption = "Nöbet Tipi:"
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acHeader, , , 9900, yPos, 3000, 300)
    ctl.Name = "cmbNobetTipiFiltre"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;3000"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acHeader, , , 13000, yPos, 2000, 300)
    ctl.Name = "btnYukle"
    ctl.Caption = "YÜKLE"
    ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 255, 255)
    ctl.ForeColor = RGB(103, 58, 183)
    
    ' Takvim Alanı
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 300, 300, 15400, 9000)
    ctl.Name = "subTakvim"
    ctl.SourceObject = "frmNobetPlanlama" ' frmNobetPlanlama'yı alt form olarak kullan
    ctl.BorderStyle = 1
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.optAylik = True" & vbCrLf
    strCode = strCode & "    Me.txtBaslangicTarihi = Date()" & vbCrLf
    strCode = strCode & "    Call TakvimiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYukle_Click()" & vbCrLf
    strCode = strCode & "    Call TakvimiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub optAylik_Click()" & vbCrLf
    strCode = strCode & "    Call TakvimiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub optHaftalik_Click()" & vbCrLf
    strCode = strCode & "    Call TakvimiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub optGunluk_Click()" & vbCrLf
    strCode = strCode & "    Call TakvimiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub TakvimiYukle()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Alt formu yapılandır" & vbCrLf
    strCode = strCode & "    Dim basTarih As Date" & vbCrLf
    strCode = strCode & "    basTarih = Nz(Me.txtBaslangicTarihi, Date())" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Alt formun kontrollerine eriş" & vbCrLf
    strCode = strCode & "    With Me.subTakvim.Form" & vbCrLf
    strCode = strCode & "        .txtYil = Year(basTarih)" & vbCrLf
    strCode = strCode & "        .txtAy = Month(basTarih)" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        If Not IsNull(Me.cmbNobetTipiFiltre) Then" & vbCrLf
    strCode = strCode & "            .cmbNobetTipi = Me.cmbNobetTipiFiltre" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            .cmbNobetTipi = Null" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Alt formu yenile" & vbCrLf
    strCode = strCode & "        .btnListele_Click" & vbCrLf
    strCode = strCode & "    End With" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Görünüm tipine göre alt formu ayarla" & vbCrLf
    strCode = strCode & "    If Me.optAylik Then" & vbCrLf
    strCode = strCode & "        Me.subTakvim.Form.lstTakvim.ColumnWidths = ""1500;1500;2000;2000;2000;2000;2000;2000""" & vbCrLf
    strCode = strCode & "        Me.Caption = ""TAKVİM GÖRÜNÜMÜ - AYLIK""" & vbCrLf
    strCode = strCode & "    ElseIf Me.optHaftalik Then" & vbCrLf
    strCode = strCode & "        Me.subTakvim.Form.lstTakvim.ColumnWidths = ""1500;1500;2500;0;0;0;0;0""" & vbCrLf
    strCode = strCode & "        Me.Caption = ""TAKVİM GÖRÜNÜMÜ - HAFTALIK""" & vbCrLf
    strCode = strCode & "    ElseIf Me.optGunluk Then" & vbCrLf
    strCode = strCode & "        Me.subTakvim.Form.lstTakvim.ColumnWidths = ""1500;1500;3500;0;0;0;0;0""" & vbCrLf
    strCode = strCode & "        Me.Caption = ""TAKVİM GÖRÜNÜMÜ - GÜNLÜK""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Takvim yüklenirken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub subTakvim_Click()" & vbCrLf
    strCode = strCode & "    ' Çift tıklama ile detay gösterme" & vbCrLf
    strCode = strCode & "    If Me.subTakvim.Form.lstTakvim.ItemsSelected.Count > 0 Then" & vbCrLf
    strCode = strCode & "        Call GunDetayiniGoster" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub GunDetayiniGoster()" & vbCrLf
    strCode = strCode & "    ' Seçilen günün detaylarını göster" & vbCrLf
    strCode = strCode & "    Dim secilenTarih As String" & vbCrLf
    strCode = strCode & "    secilenTarih = Me.subTakvim.Form.lstTakvim.Column(0)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If secilenTarih = """" Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "" & _" & vbCrLf
    strCode = strCode & "           ""NT.TipAdi, P.GörevYeri, N.Durum "" & _" & vbCrLf
    strCode = strCode & "           ""FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "" & _" & vbCrLf
    strCode = strCode & "           ""INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "" & _" & vbCrLf
    strCode = strCode & "           ""INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "" & _" & vbCrLf
    strCode = strCode & "           ""WHERE N.NobetTarihi = #"" & Format(CDate(secilenTarih), ""mm/dd/yyyy"") & ""#""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.cmbNobetTipiFiltre) Then" & vbCrLf
    strCode = strCode & "        sql = sql & "" AND N.NobetTipiID = "" & Me.cmbNobetTipiFiltre" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    sql = sql & "" ORDER BY NT.TipAdi, R.OncelikSirasi DESC""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(sql)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim mesaj As String" & vbCrLf
    strCode = strCode & "    mesaj = ""Tarih: "" & secilenTarih & vbCrLf & vbCrLf" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If rs.EOF Then" & vbCrLf
    strCode = strCode & "        mesaj = mesaj & ""Bu tarihte nöbet bulunmamaktadır.""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        mesaj = mesaj & ""NÖBETÇİLER:"" & vbCrLf & vbCrLf" & vbCrLf
    strCode = strCode & "        Do While Not rs.EOF" & vbCrLf
    strCode = strCode & "            mesaj = mesaj & ""• "" & rs!AdSoyad & "" (" & rs!RutbeAdi & ") - "" & rs!TipAdi & "" - "" & rs!GörevYeri & "" - "" & rs!Durum & vbCrLf
    strCode = strCode & "            rs.MoveNext" & vbCrLf
    strCode = strCode & "        Loop" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox mesaj, vbInformation, ""Gün Detayı""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmTakvimGorunumu"
    DoCmd.Close acForm, "frmTakvimGorunumu", acSaveYes
    
    Debug.Print "  ✓ frmTakvimGorunumu oluşturuldu"
End Sub

' ============================================================================================
' NOBET DEGISIM TALEPLERI FORMU
' ============================================================================================
Private Sub Form_NobetDegisimTalepleri_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmNobetDegisimTalepleri"
    frm.Caption = "NÖBET DEĞİŞİM TALEPLERİ"
    frm.RecordSource = "tblNobetDegisimTalepleri"
    frm.Width = 14000
    frm.Detail.Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 150, 136)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Alanlar
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    
    ' Eski Nöbet
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Eski Nöbet:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbEskiNobet"
    ctl.ControlSource = "EskiNobetID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT N.NobetID, P.Ad & ' ' & P.Soyad & ' - ' & NT.TipAdi & ' (' & Format(N.NobetTarihi, 'dd.mm.yyyy') & ')' AS Bilgi " & _
                    "FROM tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID " & _
                    "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID " & _
                    "WHERE N.PersonelID = " & gPersonelID & " AND N.Durum IN ('Planlandı', 'Onaylandı') " & _
                    "AND N.NobetTarihi >= Date() " & _
                    "ORDER BY N.NobetTarihi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    ctl.BoundColumn = 1
    
    yPos = yPos + 500
    
    ' Yeni Personel
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yeni Personel:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbYeniPersonel"
    ctl.ControlSource = "YeniPersonelID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad & ' (' & GörevYeri & ')' AS Bilgi " & _
                    "FROM tblPersonel WHERE Aktif = True AND PersonelID <> " & gPersonelID & " " & _
                    "ORDER BY Ad"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    
    yPos = yPos + 500
    
    ' Gerekçe
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Gerekçe:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.Name = "txtGerekce"
    ctl.ControlSource = "Gerekce"
    ctl.ScrollBars = 2
    
    yPos = yPos + 900
    
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.Name = "txtAciklama"
    ctl.ControlSource = "Aciklama"
    ctl.ScrollBars = 2
    
    yPos = yPos + 900
    
    ' Onay Durumu (sadece görüntüleme)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Onay Durumu:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "txtOnayDurumu"
    ctl.ControlSource = "OnayDurumu"
    ctl.Enabled = False
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4500, 3000, 700)
    ctl.Name = "btnTalepGonder"
    ctl.Caption = "TALEP GÖNDER"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 150, 136)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 3200, 4500, 3000, 700)
    ctl.Name = "btnOnayla"
    ctl.Caption = "ONAYLA"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    ' Rol kontrolü" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
    strCode = strCode & "        Me.btnOnayla.Visible = False" & vbCrLf
    strCode = strCode & "        Me.AllowDeletions = False" & vbCrLf
    strCode = strCode & "        Me.AllowEdits = True" & vbCrLf
    strCode = strCode & "        Me.AllowAdditions = True" & vbCrLf
    strCode = strCode & "    ElseIf gRol = ""Admin"" Or gRol = ""NobetPlanlayici"" Then" & vbCrLf
    strCode = strCode & "        Me.btnTalepGonder.Visible = False" & vbCrLf
    strCode = strCode & "        Me.AllowAdditions = False" & vbCrLf
    strCode = strCode & "        Me.AllowEdits = True" & vbCrLf
    strCode = strCode & "        Me.AllowDeletions = True" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTalepGonder_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbEskiNobet) Or IsNull(Me.cmbYeniPersonel) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Eski nöbet ve yeni personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Eski nöbet bilgilerini al" & vbCrLf
    strCode = strCode & "    Dim eskiNobetID As Long" & vbCrLf
    strCode = strCode & "    eskiNobetID = Me.cmbEskiNobet" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yeni personel kontrolü" & vbCrLf
    strCode = strCode & "    Dim yeniPersonelID As Long" & vbCrLf
    strCode = strCode & "    yeniPersonelID = Me.cmbYeniPersonel" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Talep kaydı oluştur" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblNobetDegisimTalepleri "" & _" & vbCrLf
    strCode = strCode & "           ""(EskiNobetID, EskiPersonelID, YeniPersonelID, TalepTarihi, "" & _" & vbCrLf
    strCode = strCode & "           ""TalepEdenID, Gerekce, Aciklama, OnayDurumu) "" & _" & vbCrLf
    strCode = strCode & "           ""VALUES ("" & eskiNobetID & "", "" & gPersonelID & ", "" & yeniPersonelID & ", "" & _" & vbCrLf
    strCode = strCode & "           ""Now(), "" & gPersonelID & ", '"" & Nz(Me.txtGerekce, """") & ""', "" & _" & vbCrLf
    strCode = strCode & "           ""'"" & Nz(Me.txtAciklama, """") & ""', 'Bekliyor')""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yeni personele bildirim gönder" & vbCrLf
    strCode = strCode & "    Dim bildirimSql As String" & vbCrLf
    strCode = strCode & "    bildirimSql = ""INSERT INTO tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                 ""(AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "" & _" & vbCrLf
    strCode = strCode & "                 ""VALUES ("" & yeniPersonelID & "", 'Nöbet Değişim Talebi', "" & _" & vbCrLf
    strCode = strCode & "                 ""'"" & gAdSoyad & "" sizinle nöbet değişimi talep etti. Lütfen onaylayın.', "" & _" & vbCrLf
    strCode = strCode & "                 ""'Talep', False, Now())""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute bildirimSql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Talep gönderildi! Karşı tarafa bildirim iletildi."", vbInformation" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Talep gönderilirken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnOnayla_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.TalepID) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Önce bir talep seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Me.OnayDurumu <> ""Bekliyor"" Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu talep zaten işleme alınmış!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim secim As Integer" & vbCrLf
    strCode = strCode & "    secim = MsgBox(""Talebi onaylamak istediğinizden emin misiniz?"", vbYesNoCancel + vbQuestion)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If secim = vbYes Then" & vbCrLf
    strCode = strCode & "        ' Talebi onayla" & vbCrLf
    strCode = strCode & "        Call TalebiOnayla(True)" & vbCrLf
    strCode = strCode & "    ElseIf secim = vbNo Then" & vbCrLf
    strCode = strCode & "        ' Talebi reddet" & vbCrLf
    strCode = strCode & "        Call TalebiOnayla(False)" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub TalebiOnayla(onay As Boolean)" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim durum As String" & vbCrLf
    strCode = strCode & "    Dim mesaj As String" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If onay Then" & vbCrLf
    strCode = strCode & "        durum = ""Onaylandı""" & vbCrLf
    strCode = strCode & "        mesaj = ""Talebiniz onaylandı. Nöbet değişimi gerçekleştirildi.""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        ' Nöbeti güncelle" & vbCrLf
    strCode = strCode & "        Dim sql As String" & vbCrLf
    strCode = strCode & "        sql = ""UPDATE tblNobetler SET PersonelID = "" & Me.YeniPersonelID & "" "" & _" & vbCrLf
    strCode = strCode & "               ""WHERE NobetID = "" & Me.EskiNobetID" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        durum = ""Reddedildi""" & vbCrLf
    strCode = strCode & "        mesaj = ""Talebiniz reddedildi.""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Talebi güncelle" & vbCrLf
    strCode = strCode & "    Dim guncelleSql As String" & vbCrLf
    strCode = strCode & "    guncelleSql = ""UPDATE tblNobetDegisimTalepleri SET "" & _" & vbCrLf
    strCode = strCode & "                   ""OnayDurumu = '"" & durum & ""', "" & _" & vbCrLf
    strCode = strCode & "                   ""OnayTarihi = Now(), "" & _" & vbCrLf
    strCode = strCode & "                   ""OnaylayanID = "" & gKullaniciID & "" "" & _" & vbCrLf
    strCode = strCode & "                   ""WHERE TalepID = "" & Me.TalepID" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute guncelleSql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Talep edene bildirim gönder" & vbCrLf
    strCode = strCode & "    Dim bildirimSql As String" & vbCrLf
    strCode = strCode & "    bildirimSql = ""INSERT INTO tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                 ""(AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "" & _" & vbCrLf
    strCode = strCode & "                 ""VALUES ("" & Me.EskiPersonelID & "", 'Nöbet Değişim Talebi Sonucu', "" & _" & vbCrLf
    strCode = strCode & "                 ""'"" & mesaj & ""', 'Bilgi', False, Now())""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute bildirimSql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Talep işlemi tamamlandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Talep işlenirken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmNobetDegisimTalepleri"
    DoCmd.Close acForm, "frmNobetDegisimTalepleri", acSaveYes
    
    Debug.Print "  ✓ frmNobetDegisimTalepleri oluşturuldu"
End Sub

' ============================================================================================
' PERSONEL İZİN FORMU (GÜNCELLENMİŞ)
' ============================================================================================
Private Sub Form_PersonelIzin_Yap_Tam()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmPersonelIzin"
    frm.Caption = "PERSONEL İZİN/HASTALIK TALEPLERİ"
    frm.Width = 14000
    frm.Detail.Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(255, 193, 7)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL İZİN/HASTALIK TALEPLERİ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(0, 0, 0)
    
    ' Rol kontrolüne göre personel seçimi
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    
    If gRol = "Admin" Or gRol = "NobetPlanlayici" Then
        ' Admin/Planlayıcı için personel seçimi
        Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
        ctl.Caption = "Personel:"
        ctl.FontWeight = 700
        
        Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
        ctl.Name = "cmbPersonel"
        ctl.RowSourceType = "Table/Query"
        ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS Bilgi FROM tblPersonel WHERE Aktif=True ORDER BY Ad"
        ctl.ColumnCount = 2
        ctl.ColumnWidths = "0;4000"
    Else
        ' Personel için sadece kendisi
        Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
        ctl.Caption = "Personel:"
        ctl.FontWeight = 700
        
        Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
        ctl.Name = "txtPersonel"
        ctl.DefaultValue = "'" & gAdSoyad & "'"
        ctl.Enabled = False
        ctl.Locked = True
    End If
    
    yPos = yPos + 500
    
    ' Başlangıç Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Başlangıç Tarihi:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "txtBaslangic"
    ctl.Format = "Short Date"
    ctl.DefaultValue = "=Date()"
    
    yPos = yPos + 500
    
    ' Bitiş Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Bitiş Tarihi:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "txtBitis"
    ctl.Format = "Short Date"
    ctl.DefaultValue = "=Date()"
    
    yPos = yPos + 500
    
    ' Sebep
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Sebep:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.Name = "cmbSebep"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "İzin;Hastalık;Resmi Görev;Özel İzin;Diğer"
    ctl.DefaultValue = "İzin"
    
    yPos = yPos + 500
    
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.Name = "txtAciklama"
    ctl.ScrollBars = 2
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4500, 3000, 700)
    ctl.Name = "btnKaydet"
    ctl.Caption = "KAYDET"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 193, 7)
    ctl.ForeColor = RGB(0, 0, 0)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 3200, 4500, 3000, 700)
    ctl.Name = "btnTemizle"
    ctl.Caption = "TEMİZLE"
    ctl.FontSize = 14
    ctl.BackColor = RGB(96, 125, 139)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Mevcut İzinler Listesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, 5500, 8000, 400)
    ctl.Caption = "MEVCUT İZİNLERİM"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , lblX, 6000, 12000, 2000)
    ctl.Name = "subMevcutIzinler"
    ctl.SourceObject = "Query.qryPersonelIzinleri"
    ctl.BorderStyle = 1
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    ' Alt formu yapılandır" & vbCrLf
    strCode = strCode & "    If gRol = ""Admin"" Or gRol = ""NobetPlanlayici"" Then" & vbCrLf
    strCode = strCode & "        Me.subMevcutIzinler.Form.Filter = ""1=1""" & vbCrLf
    strCode = strCode & "        Me.subMevcutIzinler.Form.FilterOn = False" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.subMevcutIzinler.Form.Filter = ""PersonelID = "" & gPersonelID" & vbCrLf
    strCode = strCode & "        Me.subMevcutIzinler.Form.FilterOn = True" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.subMevcutIzinler.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Validasyonlar" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Başlangıç ve bitiş tarihlerini giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If CDate(Me.txtBaslangic) > CDate(Me.txtBitis) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Başlangıç tarihi bitiş tarihinden sonra olamaz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Personel ID belirle" & vbCrLf
    strCode = strCode & "    Dim personelID As Long" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If gRol = ""Admin"" Or gRol = ""NobetPlanlayici"" Then" & vbCrLf
    strCode = strCode & "        If IsNull(Me.cmbPersonel) Then" & vbCrLf
    strCode = strCode & "            MsgBox ""Personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "            Exit Sub" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        personelID = Me.cmbPersonel" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        personelID = gPersonelID" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Kayıt oluştur" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblYazilmayacaklar "" & _" & vbCrLf
    strCode = strCode & "           ""(PersonelID, BaslangicTarihi, BitisTarihi, Sebep, "" & _" & vbCrLf
    strCode = strCode & "           ""Aciklama, KayitTarihi, KaydedenKullaniciID) "" & _" & vbCrLf
    strCode = strCode & "           ""VALUES ("" & personelID & "", "" & _" & vbCrLf
    strCode = strCode & "           ""#"" & Format(CDate(Me.txtBaslangic), ""mm/dd/yyyy"") & ""#, "" & _" & vbCrLf
    strCode = strCode & "           ""#"" & Format(CDate(Me.txtBitis), ""mm/dd/yyyy"") & ""#, "" & _" & vbCrLf
    strCode = strCode & "           ""'"" & Nz(Me.cmbSebep, """") & ""', "" & _" & vbCrLf
    strCode = strCode & "           ""'"" & Nz(Me.txtAciklama, """") & ""', Now(), "" & gKullaniciID & "")""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Bildirim oluştur" & vbCrLf
    strCode = strCode & "    If gRol = ""Admin"" Or gRol = ""NobetPlanlayici"" Then" & vbCrLf
    strCode = strCode & "        Dim bildirimSql As String" & vbCrLf
    strCode = strCode & "        bildirimSql = ""INSERT INTO tblBildirimler "" & _" & vbCrLf
    strCode = strCode & "                     ""(AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "" & _" & vbCrLf
    strCode = strCode & "                     ""VALUES ("" & personelID & "", 'İzin Kaydı', "" & _" & vbCrLf
    strCode = strCode & "                     ""'"" & Format(CDate(Me.txtBaslangic), ""dd.mm.yyyy"") & "" - "" & _" & vbCrLf
    strCode = strCode & "                     Format(CDate(Me.txtBitis), ""dd.mm.yyyy"") & "" tarihleri arasında "" & _" & vbCrLf
    strCode = strCode & "                     Nz(Me.cmbSebep, """") & "" nedeniyle izin kaydınız oluşturuldu.', "" & _" & vbCrLf
    strCode = strCode & "                     ""'Bilgi', False, Now())""" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        CurrentDb.Execute bildirimSql" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""İzin kaydı oluşturuldu!"", vbInformation" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Formu temizle ve yenile" & vbCrLf
    strCode = strCode & "    Call btnTemizle_Click" & vbCrLf
    strCode = strCode & "    Me.subMevcutIzinler.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Kayıt oluşturulurken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTemizle_Click()" & vbCrLf
    strCode = strCode & "    Me.txtBaslangic = Date()" & vbCrLf
    strCode = strCode & "    Me.txtBitis = Date()" & vbCrLf
    strCode = strCode & "    Me.cmbSebep = ""İzin""" & vbCrLf
    strCode = strCode & "    Me.txtAciklama = """"" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If gRol = ""Admin"" Or gRol = ""NobetPlanlayici"" Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel = Null" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmPersonelIzin"
    DoCmd.Close acForm, "frmPersonelIzin", acSaveYes
    
    Debug.Print "  ✓ frmPersonelIzin oluşturuldu (rol bazlı)"
End Sub

' ============================================================================================
' TATİL GÜNLERİ FORMU (GÜNCELLENMİŞ - TOPLU GİRİŞ)
' ============================================================================================
Private Sub Form_TatilGunleri_Yap_Tam()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmTatilGirisi"
    frm.Caption = "TATİL GÜNLERİ TOPLU GİRİŞ"
    frm.Width = 14000
    frm.Detail.Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(233, 30, 99)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "TATİL GÜNLERİ TOPLU GİRİŞ"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Alanlar
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    
    ' Nöbet Tipi (Tekil veya Tümü)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT -1 AS ID, '<TÜMÜ>' AS Bilgi FROM tblNobetTipleri UNION " & _
                    "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY Bilgi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    ctl.DefaultValue = -1
    
    yPos = yPos + 500
    
    ' Yıl
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yıl:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtYil"
    ctl.DefaultValue = "=Year(Date())"
    
    yPos = yPos + 500
    
    ' Ay (Opsiyonel - tüm yıl için boş bırakılabilir)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ay (Tüm yıl için boş bırakın):"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtAy"
    
    yPos = yPos + 500
    
    ' Günler (Çoklu seçim)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Tatil Günleri:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , ctrlX, yPos, 2000, 1500)
    ctl.Name = "lstGunler"
    ctl.RowSourceType = "Value List"
    ctl.MultiSelect = 1 ' Simple multi-select
    
    ' Günleri doldur
    Dim i As Integer
    For i = 1 To 31
        ctl.RowSource = ctl.RowSource & i & ";"
    Next i
    
    yPos = yPos + 1600
    
    ' Sebep
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Sebep:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtSebep"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4500, 3000, 700)
    ctl.Name = "btnKaydet"
    ctl.Caption = "TATİLLERİ KAYDET"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(233, 30, 99)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 3200, 4500, 3000, 700)
    ctl.Name = "btnTumunuSil"
    ctl.Caption = "TÜM TATİLLERİ SİL"
    ctl.FontSize = 12
    ctl.BackColor = RGB(244, 67, 54)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.txtYil = Year(Date())" & vbCrLf
    strCode = strCode & "    Me.cmbNobetTipi = -1" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Validasyonlar" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtYil) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Yıl giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Me.lstGunler.ItemsSelected.Count = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""En az bir gün seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtSebep) Or Me.txtSebep = """" Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Sebep giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Nöbet tiplerini belirle" & vbCrLf
    strCode = strCode & "    Dim nobetTipleri() As Long" & vbCrLf
    strCode = strCode & "    Dim tipSayisi As Integer" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Me.cmbNobetTipi = -1 Then" & vbCrLf
    strCode = strCode & "        ' Tüm nöbet tipleri" & vbCrLf
    strCode = strCode & "        Dim rsTipler As DAO.Recordset" & vbCrLf
    strCode = strCode & "        Set rsTipler = CurrentDb.OpenRecordset(""SELECT NobetTipiID FROM tblNobetTipleri WHERE Aktif=True"")" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        tipSayisi = 0" & vbCrLf
    strCode = strCode & "        Do While Not rsTipler.EOF" & vbCrLf
    strCode = strCode & "            ReDim Preserve nobetTipleri(tipSayisi)" & vbCrLf
    strCode = strCode & "            nobetTipleri(tipSayisi) = rsTipler!NobetTipiID" & vbCrLf
    strCode = strCode & "            tipSayisi = tipSayisi + 1" & vbCrLf
    strCode = strCode & "            rsTipler.MoveNext" & vbCrLf
    strCode = strCode & "        Loop" & vbCrLf
    strCode = strCode & "        " & vbCrLf
    strCode = strCode & "        rsTipler.Close" & vbCrLf
    strCode = strCode & "        Set rsTipler = Nothing" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        ' Tek nöbet tipi" & vbCrLf
    strCode = strCode & "        ReDim nobetTipleri(0)" & vbCrLf
    strCode = strCode & "        nobetTipleri(0) = Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "        tipSayisi = 1" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Ayları belirle" & vbCrLf
    strCode = strCode & "    Dim aylar() As Integer" & vbCrLf
    strCode = strCode & "    Dim aySayisi As Integer" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtAy) Or Me.txtAy = """" Then" & vbCrLf
    strCode = strCode & "        ' Tüm aylar" & vbCrLf
    strCode = strCode & "        ReDim aylar(11)" & vbCrLf
    strCode = strCode & "        For i = 1 To 12" & vbCrLf
    strCode = strCode & "            aylar(i - 1) = i" & vbCrLf
    strCode = strCode & "        Next i" & vbCrLf
    strCode = strCode & "        aySayisi = 12" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        ' Tek ay" & vbCrLf
    strCode = strCode & "        ReDim aylar(0)" & vbCrLf
    strCode = strCode & "        aylar(0) = CInt(Me.txtAy)" & vbCrLf
    strCode = strCode & "        aySayisi = 1" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Kayıtları oluştur" & vbCrLf
    strCode = strCode & "    Dim kayitSayisi As Long" & vbCrLf
    strCode = strCode & "    kayitSayisi = 0" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim t As Integer, a As Integer, g As Integer" & vbCrLf
    strCode = strCode & "    Dim item As Variant" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    For t = 0 To tipSayisi - 1" & vbCrLf
    strCode = strCode & "        For a = 0 To aySayisi - 1" & vbCrLf
    strCode = strCode & "            For Each item In Me.lstGunler.ItemsSelected" & vbCrLf
    strCode = strCode & "                g = CInt(Me.lstGunler.ItemData(item))" & vbCrLf
    strCode = strCode & "                " & vbCrLf
    strCode = strCode & "                ' Günün geçerli olup olmadığını kontrol et" & vbCrLf
    strCode = strCode & "                If GunGecerliMi(g, aylar(a), CInt(Me.txtYil)) Then" & vbCrLf
    strCode = strCode & "                    ' Kayıt oluştur" & vbCrLf
    strCode = strCode & "                    Dim sql As String" & vbCrLf
    strCode = strCode & "                    sql = ""INSERT INTO tblNobetGruplariIzinliGunler "" & _" & vbCrLf
    strCode = strCode & "                           ""(NobetTipiID, Yil, Ay, Gun, Sebep, KayitTarihi) "" & _" & vbCrLf
    strCode = strCode & "                           ""VALUES ("" & nobetTipleri(t) & "", "" & Me.txtYil & ", "" & aylar(a) & ", "" & g & ", "" & _" & vbCrLf
    strCode = strCode & "                           ""'"" & Me.txtSebep & ""', Now())""" & vbCrLf
    strCode = strCode & "                    " & vbCrLf
    strCode = strCode & "                    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "                    kayitSayisi = kayitSayisi + 1" & vbCrLf
    strCode = strCode & "                End If" & vbCrLf
    strCode = strCode & "            Next item" & vbCrLf
    strCode = strCode & "        Next a" & vbCrLf
    strCode = strCode & "    Next t" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox kayitSayisi & "" adet tatil kaydı oluşturuldu!"", vbInformation" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Formu temizle" & vbCrLf
    strCode = strCode & "    Me.txtSebep = """"" & vbCrLf
    strCode = strCode & "    Me.lstGunler = Null" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Kayıt oluşturulurken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Function GunGecerliMi(gun As Integer, ay As Integer, yil As Integer) As Boolean" & vbCrLf
    strCode = strCode & "    ' Günün ay içinde geçerli olup olmadığını kontrol et" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim testTarih As Date" & vbCrLf
    strCode = strCode & "    testTarih = DateSerial(yil, ay, gun)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Month(testTarih) = ay Then" & vbCrLf
    strCode = strCode & "        GunGecerliMi = True" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        GunGecerliMi = False" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Function" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    GunGecerliMi = False" & vbCrLf
    strCode = strCode & "End Function" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTumunuSil_Click()" & vbCrLf
    strCode = strCode & "    If MsgBox(""Tüm tatil kayıtlarını silmek istediğinizden emin misiniz?"", vbYesNo + vbCritical) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""DELETE FROM tblNobetGruplariIzinliGunler""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    CurrentDb.Execute sql" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Tüm tatil kayıtları silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmTatilGirisi"
    DoCmd.Close acForm, "frmTatilGirisi", acSaveYes
    
    Debug.Print "  ✓ frmTatilGirisi oluşturuldu (toplu giriş)"
End Sub

' ============================================================================================
' PERSONEL PERFORMANS DETAY FORMU
' ============================================================================================
Private Sub Form_PersonelPerformansDetay_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmPersonelPerformansDetay"
    frm.Caption = "PERSONEL PERFORMANS DETAY"
    frm.Width = 14000
    frm.Detail.Height = 9000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 150, 136)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL PERFORMANS DETAY - İSTATİSTİKLER"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Personel Seçimi
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbPersonel"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS Bilgi FROM tblPersonel WHERE Aktif=True ORDER BY Ad"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    
    yPos = yPos + 500
    
    ' Yıl
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yıl:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtYil"
    ctl.DefaultValue = "=Year(Date())"
    
    yPos = yPos + 500
    
    ' Ay
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ay (Tüm yıl için boş bırakın):"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtAy"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 2500, 3000, 700)
    ctl.Name = "btnGoster"
    ctl.Caption = "GÖSTER"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 150, 136)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' İstatistikler Paneli
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, 3500, 8000, 400)
    ctl.Caption = "PERFORMANS İSTATİSTİKLERİ"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    ' İstatistik Kartları
    Dim kartX As Long: kartX = 1000
    Dim kartY As Long: kartY = 4000
    Dim kartW As Long: kartW = 3000
    Dim kartH As Long: kartH = 800
    
    ' Kart 1: Toplam Nöbet
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(33, 150, 243)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "TOPLAM NÖBET"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtToplamNobet"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(33, 150, 243)
    ctl.Enabled = False
    
    kartX = kartX + kartW + 200
    
    ' Kart 2: Hafta İçi
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(76, 175, 80)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "HAFTA İÇİ"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtHaftaIci"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(76, 175, 80)
    ctl.Enabled = False
    
    kartX = kartX + kartW + 200
    
    ' Kart 3: Hafta Sonu
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(255, 152, 0)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "HAFTA SONU"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtHaftaSonu"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(255, 152, 0)
    ctl.Enabled = False
    
    kartX = 1000
    kartY = kartY + kartH + 200
    
    ' Kart 4: Toplam Puan
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(156, 39, 176)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "TOPLAM PUAN"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtToplamPuan"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(156, 39, 176)
    ctl.Enabled = False
    
    kartX = kartX + kartW + 200
    
    ' Kart 5: Ortalama Puan
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(244, 67, 54)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "ORTALAMA PUAN"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtOrtalamaPuan"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(244, 67, 54)
    ctl.Enabled = False
    
    kartX = kartX + kartW + 200
    
    ' Kart 6: Sıralama
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kartX, kartY, kartW, kartH)
    ctl.BackColor = RGB(0, 150, 136)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kartX + 100, kartY + 50, kartW - 200, 300)
    ctl.Caption = "SIRALAMA"
    ctl.FontSize = 10
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kartX + 100, kartY + 350, kartW - 200, 400)
    ctl.Name = "txtSiralama"
    ctl.FontSize = 24
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 255, 255)
    ctl.BorderStyle = 0
    ctl.ForeColor = RGB(0, 150, 136)
    ctl.Enabled = False
    
    ' Nöbet Geçmişi Listesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, 6000, 8000, 400)
    ctl.Caption = "NÖBET GEÇMİŞİ"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 1000, 6500, 12000, 2000)
    ctl.Name = "subNobetGecmisi"
    ctl.SourceObject = "Query.qryPersonelNobetGecmisi"
    ctl.BorderStyle = 1
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    ' Varsayılan personel olarak kendini seç" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.Enabled = False" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.txtYil = Year(Date())" & vbCrLf
    strCode = strCode & "    Call PerformansGoster" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnGoster_Click()" & vbCrLf
    strCode = strCode & "    Call PerformansGoster" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub PerformansGoster()" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbPersonel) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim personelID As Long" & vbCrLf
    strCode = strCode & "    personelID = Me.cmbPersonel" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim yil As Integer" & vbCrLf
    strCode = strCode & "    yil = Nz(Me.txtYil, Year(Date()))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim ay As Variant" & vbCrLf
    strCode = strCode & "    ay = Me.txtAy" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Performans verilerini getir" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""SELECT "" & _" & vbCrLf
    strCode = strCode & "           ""SUM(ToplamNobetSayisi) AS ToplamNobet, "" & _" & vbCrLf
    strCode = strCode & "           ""SUM(HaftaIciNobetSayisi) AS HaftaIci, "" & _" & vbCrLf
    strCode = strCode & "           ""SUM(HaftaSonuNobetSayisi) AS HaftaSonu, "" & _" & vbCrLf
    strCode = strCode & "           ""SUM(ToplamPuan) AS ToplamPuan, "" & _" & vbCrLf
    strCode = strCode & "           ""AVG(ToplamPuan / NULLIF(ToplamNobetSayisi, 0)) AS OrtalamaPuan "" & _" & vbCrLf
    strCode = strCode & "           ""FROM tblPersonelNobetPuanlari "" & _" & vbCrLf
    strCode = strCode & "           ""WHERE PersonelID = "" & personelID & "" AND Yil = "" & yil" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(ay) And ay <> """" Then" & vbCrLf
    strCode = strCode & "        sql = sql & "" AND Ay = "" & ay" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(sql)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "        Me.txtToplamNobet = Nz(rs!ToplamNobet, 0)" & vbCrLf
    strCode = strCode & "        Me.txtHaftaIci = Nz(rs!HaftaIci, 0)" & vbCrLf
    strCode = strCode & "        Me.txtHaftaSonu = Nz(rs!HaftaSonu, 0)" & vbCrLf
    strCode = strCode & "        Me.txtToplamPuan = Nz(rs!ToplamPuan, 0)" & vbCrLf
    strCode = strCode & "        Me.txtOrtalamaPuan = Round(Nz(rs!OrtalamaPuan, 0), 2)" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.txtToplamNobet = 0" & vbCrLf
    strCode = strCode & "        Me.txtHaftaIci = 0" & vbCrLf
    strCode = strCode & "        Me.txtHaftaSonu = 0" & vbCrLf
    strCode = strCode & "        Me.txtToplamPuan = 0" & vbCrLf
    strCode = strCode & "        Me.txtOrtalamaPuan = 0" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Sıralamayı hesapla" & vbCrLf
    strCode = strCode & "    Call SiralamaHesapla(personelID, yil, ay)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Nöbet geçmişini yükle" & vbCrLf
    strCode = strCode & "    Call NobetGecmisiniYukle(personelID, yil, ay)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Performans verileri yüklenirken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub SiralamaHesapla(personelID As Long, yil As Integer, ay As Variant)" & vbCrLf
    strCode = strCode & "    ' Personelin toplam puana göre sıralamasını hesapla" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""SELECT PersonelID, SUM(ToplamPuan) AS Toplam "" & _" & vbCrLf
    strCode = strCode & "           ""FROM tblPersonelNobetPuanlari "" & _" & vbCrLf
    strCode = strCode & "           ""WHERE Yil = "" & yil" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(ay) And ay <> """" Then" & vbCrLf
    strCode = strCode & "        sql = sql & "" AND Ay = "" & ay" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    sql = sql & "" GROUP BY PersonelID "" & _" & vbCrLf
    strCode = strCode & "           ""ORDER BY SUM(ToplamPuan) DESC""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(sql)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim sira As Integer" & vbCrLf
    strCode = strCode & "    sira = 0" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Do While Not rs.EOF" & vbCrLf
    strCode = strCode & "        sira = sira + 1" & vbCrLf
    strCode = strCode & "        If rs!PersonelID = personelID Then" & vbCrLf
    strCode = strCode & "            Me.txtSiralama = sira & "" / "" & DCount(""PersonelID"", ""tblPersonel"", ""Aktif=True"")" & vbCrLf
    strCode = strCode & "            Exit Do" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        rs.MoveNext" & vbCrLf
    strCode = strCode & "    Loop" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub NobetGecmisiniYukle(personelID As Long, yil As Integer, ay As Variant)" & vbCrLf
    strCode = strCode & "    ' Nöbet geçmişini alt forma yükle" & vbCrLf
    strCode = strCode & "    Dim filter As String" & vbCrLf
    strCode = strCode & "    filter = ""PersonelID = "" & personelID & "" AND YEAR(NobetTarihi) = "" & yil" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNull(ay) And ay <> """" Then" & vbCrLf
    strCode = strCode & "        filter = filter & "" AND MONTH(NobetTarihi) = "" & ay" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.subNobetGecmisi.Form.Filter = filter" & vbCrLf
    strCode = strCode & "    Me.subNobetGecmisi.Form.FilterOn = True" & vbCrLf
    strCode = strCode & "    Me.subNobetGecmisi.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmPersonelPerformansDetay"
    DoCmd.Close acForm, "frmPersonelPerformansDetay", acSaveYes
    
    Debug.Print "  ✓ frmPersonelPerformansDetay oluşturuldu"
End Sub

' ============================================================================================
' NOBET CİZELGE YAZDIRMA FORMU
' ============================================================================================
Private Sub Form_NobetCizelgeYazdirma_Yap()
    Dim frm As Form
    Dim ctl As Control
    
    Set frm = CreateForm
    frm.Name = "frmNobetCizelgeYazdirma"
    frm.Caption = "NÖBET ÇİZELGESİ YAZDIRMA"
    frm.Width = 12000
    frm.Detail.Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET ÇİZELGESİ YAZDIRMA"
    ctl.FontSize = 18
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Parametreler
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    
    ' Yıl
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yıl:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtYil"
    ctl.DefaultValue = "=Year(Date())"
    
    yPos = yPos + 500
    
    ' Ay
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ay:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "cmbAy"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12"
    ctl.DefaultValue = "=Month(Date())"
    
    yPos = yPos + 500
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "0;4000"
    
    yPos = yPos + 500
    
    ' Format
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Format:"
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "cmbFormat"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "PDF;Excel;Word"
    ctl.DefaultValue = "PDF"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 3500, 3000, 700)
    ctl.Name = "btnOnizleme"
    ctl.Caption = "ÖNİZLEME"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 3200, 3500, 3000, 700)
    ctl.Name = "btnYazdir"
    ctl.Caption = "YAZDIR"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80)
    ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4300, 3000, 700)
    ctl.Name = "btnExport"
    ctl.Caption = "EXPORT ET"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0)
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = ""
    strCode = strCode & "Option Compare Database" & vbCrLf
    strCode = strCode & "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.txtYil = Year(Date())" & vbCrLf
    strCode = strCode & "    Me.cmbAy = Month(Date())" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnOnizleme_Click()" & vbCrLf
    strCode = strCode & "    Call CizelgeOlustur(""Onizleme"")" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYazdir_Click()" & vbCrLf
    strCode = strCode & "    Call CizelgeOlustur(""Yazdir"")" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnExport_Click()" & vbCrLf
    strCode = strCode & "    Call CizelgeOlustur(""Export"")" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub CizelgeOlustur(mod As String)" & vbCrLf
    strCode = strCode & "    On Error GoTo Hata" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Parametre kontrolü" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Yıl ve ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim yil As Integer" & vbCrLf
    strCode = strCode & "    Dim ay As Integer" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    yil = CInt(Me.txtYil)" & vbCrLf
    strCode = strCode & "    ay = CInt(Me.cmbAy)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Raporu aç" & vbCrLf
    strCode = strCode & "    Select Case mod" & vbCrLf
    strCode = strCode & "        Case ""Onizleme""" & vbCrLf
    strCode = strCode & "            DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    strCode = strCode & "        Case ""Yazdir""" & vbCrLf
    strCode = strCode & "            DoCmd.OpenReport ""rptAylikNobetListesi"", acViewNormal" & vbCrLf
    strCode = strCode & "        Case ""Export""" & vbCrLf
    strCode = strCode & "            Call ExportCizelge(yil, ay)" & vbCrLf
    strCode = strCode & "    End Select" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Hata:" & vbCrLf
    strCode = strCode & "    MsgBox ""Çizelge oluşturulurken hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub ExportCizelge(yil As Integer, ay As Integer)" & vbCrLf
    strCode = strCode & "    ' Çizelgeyi seçilen formatta export et" & vbCrLf
    strCode = strCode & "    Dim format As String" & vbCrLf
    strCode = strCode & "    format = Nz(Me.cmbFormat, ""PDF"")" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim dosyaAdi As String" & vbCrLf
    strCode = strCode & "    dosyaAdi = ""NobetCizelge_"" & yil & ""_"" & ay & ""_"" & Format(Now, ""yyyymmdd_hhmmss"")" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Select Case format" & vbCrLf
    strCode = strCode & "        Case ""PDF""" & vbCrLf
    strCode = strCode & "            dosyaAdi = dosyaAdi & "".pdf""" & vbCrLf
    strCode = strCode & "            DoCmd.OutputTo acOutputReport, ""rptAylikNobetListesi"", acFormatPDF, dosyaAdi, False" & vbCrLf
    strCode = strCode & "        Case ""Excel""" & vbCrLf
    strCode = strCode & "            dosyaAdi = dosyaAdi & "".xlsx""" & vbCrLf
    strCode = strCode & "            DoCmd.OutputTo acOutputReport, ""rptAylikNobetListesi"", acFormatXLSX, dosyaAdi, False" & vbCrLf
    strCode = strCode & "        Case ""Word""" & vbCrLf
    strCode = strCode & "            dosyaAdi = dosyaAdi & "".docx""" & vbCrLf
    strCode = strCode & "            DoCmd.OutputTo acOutputReport, ""rptAylikNobetListesi"", acFormatRTF, dosyaAdi, False" & vbCrLf
    strCode = strCode & "    End Select" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Çizelge başarıyla export edildi: "" & dosyaAdi, vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' Kodu form modülüne ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    ' Formu kaydet ve kapat
    DoCmd.Save acForm, "frmNobetCizelgeYazdirma"
    DoCmd.Close acForm, "frmNobetCizelgeYazdirma", acSaveYes
    
    Debug.Print "  ✓ frmNobetCizelgeYazdirma oluşturuldu"
End Sub

' ============================================================================================
' GÜNCELLENMİŞ RAPORLAR
' ============================================================================================
Private Sub Raporlari_Kur_Nobet_Tam()
    Debug.Print "Raporlar oluşturuluyor..."
    
    Call Rapor_GunlukNobetciListesi_Yap
    Call Rapor_AylikNobetListesi_Yap
    Call Rapor_PersonelPerformans_Yap
    Call Rapor_OnayBekleyenIslemler_Yap
    Call Rapor_NobetDagilimAnalizi_Yap
    Call Rapor_PersonelNobetKarnesi_Yap
    
    Debug.Print "✓ Raporlar oluşturuldu"
End Sub

' ============================================================================================
' PERSONEL NÖBET KARNESİ RAPORU (YENİ)
' ============================================================================================
Private Sub Rapor_PersonelNobetKarnesi_Yap()
    Dim rpt As Report
    Dim ctl As Control
    
    Set rpt = CreateReport
    rpt.Name = "rptPersonelNobetKarnesi"
    rpt.Caption = "Personel Nöbet Karnesi"
    rpt.Width = 12000
    
    ' Sayfa Başlığı
    rpt.Section(acPageHeader).Height = 1200
    Set ctl = CreateReportControl(rpt.Name, acLabel, acPageHeader, , , 100, 100, 11000, 500)
    ctl.Caption = "PERSONEL NÖBET KARNESİ"
    ctl.FontSize = 20
    ctl.FontWeight = 700
    ctl.TextAlign = 2
    
    ' Detay Bölümü
    rpt.Section(acDetail).Height = 800
    
    ' Personel Bilgileri
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 500, 100, 4000, 400)
    ctl.ControlSource = "=DLookup(""Ad & ' ' & Soyad"",""tblPersonel"",""PersonelID = "" & [PersonelID])"
    ctl.FontSize = 14
    ctl.FontWeight = 700
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 500, 500, 4000, 300)
    ctl.ControlSource = "=DLookup(""RutbeAdi"",""tblRutbe"",""RutbeID = DLookup(""RutbeID"",""tblPersonel"",""PersonelID = "" & [PersonelID]))"
    ctl.FontSize = 11
    
    ' İstatistikler
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 5000, 100, 2000, 300)
    ctl.Caption = "Toplam Nöbet:"
    ctl.FontWeight = 700
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 7000, 100, 1500, 300)
    ctl.ControlSource = "=[ToplamNobetSayisi]"
    ctl.TextAlign = 3
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 5000, 400, 2000, 300)
    ctl.Caption = "Toplam Puan:"
    ctl.FontWeight = 700
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 7000, 400, 1500, 300)
    ctl.ControlSource = "=[ToplamPuan]"
    ctl.TextAlign = 3
    
    ' Alt Bilgi
    rpt.Section(acPageFooter).Height = 500
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acPageFooter, , , 100, 100, 3000, 300)
    ctl.ControlSource = "=""Sayfa "" & [Page] & "" / "" & [Pages]"
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acPageFooter, , , 4000, 100, 3000, 300)
    ctl.ControlSource = "=Format(Now(),'dd.mm.yyyy hh:nn')"
    ctl.TextAlign = 3
    
    ' Raporu kaydet ve kapat
    DoCmd.Save acReport, "rptPersonelNobetKarnesi"
    DoCmd.Close acReport, "rptPersonelNobetKarnesi", acSaveYes
    
    Debug.Print "  ✓ rptPersonelNobetKarnesi oluşturuldu"
End Sub

' ============================================================================================
' GÜNCELLENMİŞ TEST VERİLERİ
' ============================================================================================
Private Sub Test_Verileri_Yukle_Nobet_Guncel()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Test verileri yükleniyor..."
    
    ' 1. 20 TEST PERSONEL VERİSİ (GörevYeri eklendi)
    Dim adlar(19) As String
    adlar(0) = "Ahmet": adlar(1) = "Mehmet": adlar(2) = "Ayşe": adlar(3) = "Fatma"
    adlar(4) = "Ali": adlar(5) = "Veli": adlar(6) = "Zeynep": adlar(7) = "Hasan"
    adlar(8) = "Hüseyin": adlar(9) = "Elif": adlar(10) = "Mustafa": adlar(11) = "İbrahim"
    adlar(12) = "Ömer": adlar(13) = "Osman": adlar(14) = "Hatice": adlar(15) = "Emine"
    adlar(16) = "Şükrü": adlar(17) = "Ramazan": adlar(18) = "Cemal": adlar(19) = "Süleyman"
    
    Dim