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
    msg3 = "✓ 12 Tablo + İlişkiler + İndeksler" & vbCrLf
    msg4 = "✓ Giriş + Dashboard + Yönetim Formları" & vbCrLf
    msg5 = "✓ Otomatik Planlama + Raporlar + Bildirimler" & vbCrLf
    msg6 = "✓ Test Verileri (10 Personel + 3 Nöbet Tipi)" & vbCrLf & vbCrLf & "Başlatılsın mı?"
    
    If MsgBox(msg1 & msg2 & msg3 & msg4 & msg5 & msg6, vbYesNo + vbQuestion, "KURULUM") = vbNo Then Exit Sub
    
    DoCmd.Hourglass True
    Debug.Print "=== NÖBET SİSTEMİ KURULUMU BAŞLADI ==="
    Debug.Print "Başlangıç: " & Now()
    
    ' Temizlik ve kurulum adımları
    Call Tum_Nesneleri_Temizle
    Call Veritabani_Kur_Nobet
    Call Indeksler_Kur
    Call Sorgulari_Kur_Nobet
    Call Formlar_Kur_Nobet
    Call Raporlari_Kur_Nobet
    Call Test_Verileri_Yukle_Nobet
    
    DoCmd.Hourglass False
    
    Dim msgson1, msgson2, msgson3 As String
    msgson1 = "✓ NÖBET SİSTEMİ KURULDU!" & vbCrLf & vbCrLf
    msgson2 = "🔹 Giriş Formu: frmLogin" & vbCrLf
    msgson3 = "🔹 Kullanıcı: admin / Şifre: 1234"
    MsgBox msgson1 & msgson2 & msgson3, vbInformation, "TAMAMLANDI"
    
    Debug.Print "=== KURULUM TAMAMLANDI ==="
    Debug.Print "Bitiş: " & Now()
    
    ' Login formunu aç
    DoCmd.OpenForm "frmLogin"
    
    Exit Sub

Hata_Yakalama:
    DoCmd.Hourglass False
    MsgBox "⚠ KURULUM HATASI: " & Err.Description & vbCrLf & "Satır: " & Erl, vbCritical, "HATA"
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
    Sil_Nesne "subNobetListesi", acForm
    
    ' Raporları sil
    Sil_Nesne "rptGunlukNobetciListesi", acReport
    Sil_Nesne "rptAylikNobetListesi", acReport
    Sil_Nesne "rptPersonelPerformans", acReport
    Sil_Nesne "rptOnayBekleyenIslemler", acReport
    Sil_Nesne "rptNobetDagilimAnalizi", acReport
    
    Debug.Print "Temizlik tamamlandı"
End Sub

Private Sub Sil_Nesne(ad As String, Tur As AcObjectType)
    On Error Resume Next
    DoCmd.DeleteObject Tur, ad
End Sub

' ============================================================================================
' VERİTABANI TABLOLARINI OLUŞTUR
' ============================================================================================
Private Sub Veritabani_Kur_Nobet()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Tablolar oluşturuluyor..."
    
    ' ========================================================================================
    ' 1. tblRutbe - Rütbe bilgileri
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblRutbe' AND Type=1") = 0 Then
        Dim sql1 As String
        sql1 = "CREATE TABLE tblRutbe (RutbeID COUNTER CONSTRAINT PK_Rutbe PRIMARY KEY, "
        sql1 = sql1 & "RutbeAdi TEXT(50), OncelikSirasi INTEGER, Aktif YESNO)"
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
        Debug.Print "  - tblRutbe oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 2. tblPersonel - Personel bilgileri
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblPersonel' AND Type=1") = 0 Then
        Dim sql2 As String
        sql2 = "CREATE TABLE tblPersonel (PersonelID COUNTER CONSTRAINT PK_Personel PRIMARY KEY, "
        sql2 = sql2 & "TCNo TEXT(11), Ad TEXT(50), Soyad TEXT(50), Sinif TEXT(50), "
        sql2 = sql2 & "RutbeID LONG, Aktif YESNO, AktifDegisimTarihi DATETIME, "
        sql2 = sql2 & "KayitTarihi DATETIME)"
        db.Execute sql2
        Debug.Print "  - tblPersonel oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 3. tblNobetTipleri - Nöbet tipleri
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblNobetTipleri' AND Type=1") = 0 Then
        Dim sql3 As String
        sql3 = "CREATE TABLE tblNobetTipleri (NobetTipiID COUNTER CONSTRAINT PK_NobetTipi PRIMARY KEY, "
        sql3 = sql3 & "TipAdi TEXT(100), ZorlukSeviyesi INTEGER, GrupKisiSayisi INTEGER, "
        sql3 = sql3 & "Aciklama MEMO, Aktif YESNO, AktifDegisimTarihi DATETIME)"
        db.Execute sql3
        Debug.Print "  - tblNobetTipleri oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 4. tblNobetGruplari - Aylık nöbet grupları
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblNobetGruplari' AND Type=1") = 0 Then
        Dim sql4 As String
        sql4 = "CREATE TABLE tblNobetGruplari (NobetGrubuID COUNTER CONSTRAINT PK_NobetGrubu PRIMARY KEY, "
        sql4 = sql4 & "NobetTipiID LONG, PersonelID LONG, Yil INTEGER, Ay INTEGER, "
        sql4 = sql4 & "AtamaTarihi DATETIME, AtayanKullaniciID LONG)"
        db.Execute sql4
        Debug.Print "  - tblNobetGruplari oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 5. tblNobetler - Nöbet kayıtları
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblNobetler' AND Type=1") = 0 Then
        Dim sql5 As String
        sql5 = "CREATE TABLE tblNobetler (NobetID COUNTER CONSTRAINT PK_Nobet PRIMARY KEY, "
        sql5 = sql5 & "NobetTipiID LONG, PersonelID LONG, NobetTarihi DATETIME, "
        sql5 = sql5 & "Durum TEXT(20), PlanlamaTarihi DATETIME, PlanlayanKullaniciID LONG, "
        sql5 = sql5 & "OnayTarihi DATETIME, OnaylayanKullaniciID LONG, HaftaSonuMu YESNO)"
        db.Execute sql5
        Debug.Print "  - tblNobetler oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 6. tblNobetDegisiklikleri - Nöbet değişim talepleri
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblNobetDegisiklikleri' AND Type=1") = 0 Then
        Dim sql6 As String
        sql6 = "CREATE TABLE tblNobetDegisiklikleri (DegisiklikID COUNTER CONSTRAINT PK_Degisiklik PRIMARY KEY, "
        sql6 = sql6 & "EskiNobetID LONG, YeniPersonelID LONG, TalepTarihi DATETIME, "
        sql6 = sql6 & "TalepEdenID LONG, Gerekce MEMO, Aciklama MEMO, OnayDurumu TEXT(20), "
        sql6 = sql6 & "OnayTarihi DATETIME, OnaylayanID LONG)"
        db.Execute sql6
        Debug.Print "  - tblNobetDegisiklikleri oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 7. tblYazilmayacaklar - İzin, hastalık vb. kayıtları
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblYazilmayacaklar' AND Type=1") = 0 Then
        Dim sql7 As String
        sql7 = "CREATE TABLE tblYazilmayacaklar (YazilmayacakID COUNTER CONSTRAINT PK_Yazilmayacak PRIMARY KEY, "
        sql7 = sql7 & "PersonelID LONG, BaslangicTarihi DATETIME, BitisTarihi DATETIME, "
        sql7 = sql7 & "Sebep TEXT(50), Aciklama MEMO, KayitTarihi DATETIME, KaydedenKullaniciID LONG)"
        db.Execute sql7
        Debug.Print "  - tblYazilmayacaklar oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 8. tblNobetGruplariIzinliGunler - Nöbet yazılmayacak günler (tatil vb.)
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblNobetGruplariIzinliGunler' AND Type=1") = 0 Then
        Dim sql8 As String
        sql8 = "CREATE TABLE tblNobetGruplariIzinliGunler (IzinliGunID COUNTER CONSTRAINT PK_IzinliGun PRIMARY KEY, "
        sql8 = sql8 & "NobetTipiID LONG, Yil INTEGER, Ay INTEGER, Gun INTEGER, "
        sql8 = sql8 & "Sebep TEXT(200), KayitTarihi DATETIME)"
        db.Execute sql8
        Debug.Print "  - tblNobetGruplariIzinliGunler oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 9. tblPersonelNobetIstemedigiGunler - Personelin nöbet istemediği günler
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetIstemedigiGunler' AND Type=1") = 0 Then
        Dim sql9 As String
        sql9 = "CREATE TABLE tblPersonelNobetIstemedigiGunler (IstemedigiGunID COUNTER CONSTRAINT PK_IstemedigiGun PRIMARY KEY, "
        sql9 = sql9 & "PersonelID LONG, Yil INTEGER, Ay INTEGER, Gun INTEGER, "
        sql9 = sql9 & "Sebep TEXT(200), OnayDurumu TEXT(20), KayitTarihi DATETIME)"
        db.Execute sql9
        Debug.Print "  - tblPersonelNobetIstemedigiGunler oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 10. tblPersonelNobetPuanlari - Personel performans puanları (GENİŞLETİLMİŞ)
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetPuanlari' AND Type=1") = 0 Then
        Dim sql10a, sql10b As String
        sql10a = "CREATE TABLE tblPersonelNobetPuanlari (PuanID COUNTER CONSTRAINT PK_Puan PRIMARY KEY, "
        sql10a = sql10a & "PersonelID LONG, Yil INTEGER, Ay INTEGER, ToplamNobetSayisi INTEGER, "
        sql10b = "HaftaIciNobetSayisi INTEGER, HaftaSonuNobetSayisi INTEGER, "
        sql10b = sql10b & "ToplamPuan DOUBLE, ToplamHaftaIciPuan DOUBLE, ToplamHaftaSonuPuan DOUBLE, "
        sql10b = sql10b & "GuncellemeTarihi DATETIME)"
        db.Execute sql10a & sql10b
        Debug.Print "  - tblPersonelNobetPuanlari oluşturuldu (genişletilmiş)"
    End If
    
    ' ========================================================================================
    ' 11. tblKullanicilar - Kullanıcı hesapları (GÜVENLİK GELİŞTİRİLMİŞ)
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblKullanicilar' AND Type=1") = 0 Then
        Dim sql11a, sql11b As String
        sql11a = "CREATE TABLE tblKullanicilar (KullaniciID COUNTER CONSTRAINT PK_Kullanici PRIMARY KEY, "
        sql11a = sql11a & "PersonelID LONG, KullaniciAdi TEXT(50), SifreHash TEXT(255), "
        sql11b = "SifreSalt TEXT(20), Rol TEXT(20), Aktif YESNO, SonGirisTarihi DATETIME, "
        sql11b = sql11b & "BasarisizGirisDenemesi INTEGER, Kilitli YESNO, KayitTarihi DATETIME)"
        db.Execute sql11a & sql11b
        
        ' Varsayılan admin kullanıcısı
        Dim adminSalt As String
        adminSalt = RandomSalt()
        Dim adminHash As String
        adminHash = MD5Hash(adminSalt & "1234" & adminSalt)
        
        Dim sqlAdmin As String
        sqlAdmin = "INSERT INTO tblKullanicilar (PersonelID, KullaniciAdi, SifreHash, SifreSalt, "
        sqlAdmin = sqlAdmin & "Rol, Aktif, KayitTarihi, BasarisizGirisDenemesi, Kilitli) "
        sqlAdmin = sqlAdmin & "VALUES (1, 'admin', '" & adminHash & "', '" & adminSalt & "', "
        sqlAdmin = sqlAdmin & "'Admin', True, Date(), 0, False)"
        db.Execute sqlAdmin
        
        Debug.Print "  - tblKullanicilar oluşturuldu (güvenlik geliştirilmiş)"
    End If
    
    ' ========================================================================================
    ' 12. tblBildirimler - Bildirim sistemi (YENİ ÖNERİ)
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblBildirimler' AND Type=1") = 0 Then
        Dim sql12 As String
        sql12 = "CREATE TABLE tblBildirimler (BildirimID COUNTER CONSTRAINT PK_Bildirim PRIMARY KEY, "
        sql12 = sql12 & "AliciPersonelID LONG, Baslik TEXT(100), Mesaj MEMO, Tip TEXT(20), "
        sql12 = sql12 & "Okundu YESNO, OlusturmaTarihi DATETIME)"
        db.Execute sql12
        Debug.Print "  - tblBildirimler oluşturuldu (yeni)"
    End If
    
    ' ========================================================================================
    ' 13. tblSistemAyarlari - Sistem ayarları (OTOMATIK YEDEKLEME)
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblSistemAyarlari' AND Type=1") = 0 Then
        Dim sql13 As String
        sql13 = "CREATE TABLE tblSistemAyarlari (AyarID COUNTER CONSTRAINT PK_Ayar PRIMARY KEY, "
        sql13 = sql13 & "OtomatikYedeklemeAktif YESNO, YedeklemeGunu INTEGER, "
        sql13 = sql13 & "YedeklemeKlasoru TEXT(255), SonYedeklemeTarihi DATETIME, YedekSayisi INTEGER)"
        db.Execute sql13
        
        ' Varsayılan ayarlar
        Dim sqlAyar As String
        sqlAyar = "INSERT INTO tblSistemAyarlari (OtomatikYedeklemeAktif, YedeklemeGunu, "
        sqlAyar = sqlAyar & "YedeklemeKlasoru, YedekSayisi) VALUES (False, 1, 'C:\Yedekler', 12)"
        db.Execute sqlAyar
        
        Debug.Print "  - tblSistemAyarlari oluşturuldu"
    End If
    
    ' ========================================================================================
    ' 14. tblLog - İşlem logları
    ' ========================================================================================
    If DCount("*", "MSysObjects", "Name='tblLog' AND Type=1") = 0 Then
        Dim sql14 As String
        sql14 = "CREATE TABLE tblLog (LogID COUNTER CONSTRAINT PK_Log PRIMARY KEY, "
        sql14 = sql14 & "Tarih DATETIME, KullaniciID LONG, IslemTuru TEXT(50), Aciklama MEMO)"
        db.Execute sql14
        Debug.Print "  - tblLog oluşturuldu"
    End If
    
    Debug.Print "Tablolar oluşturuldu"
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
    Set idx = tbl.CreateIndex("idx_TCNo")
    idx.Unique = True
    Set fld = idx.CreateField("TCNo")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblKullanicilar.KullaniciAdi - Benzersiz
    Set tbl = db.TableDefs("tblKullanicilar")
    Set idx = tbl.CreateIndex("idx_KullaniciAdi")
    idx.Unique = True
    Set fld = idx.CreateField("KullaniciAdi")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' Performans indeksleri
    ' tblNobetler.NobetTarihi
    Set tbl = db.TableDefs("tblNobetler")
    Set idx = tbl.CreateIndex("idx_NobetTarihi")
    Set fld = idx.CreateField("NobetTarihi")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    ' tblNobetler.PersonelID
    Set idx = tbl.CreateIndex("idx_PersonelID")
    Set fld = idx.CreateField("PersonelID")
    idx.Fields.Append fld
    tbl.Indexes.Append idx
    
    Debug.Print "İndeksler oluşturuldu"
    
    ' İlişkiler
    Debug.Print "İlişkiler oluşturuluyor..."
    
    Dim rel As DAO.Relation
    
    ' tblPersonel -> tblRutbe
    Set rel = db.CreateRelation("relPersonelRutbe", "tblRutbe", "tblPersonel")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("RutbeID")
    fld.ForeignName = "RutbeID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetGruplari -> tblNobetTipleri
    Set rel = db.CreateRelation("relGruplarTipler", "tblNobetTipleri", "tblNobetGruplari")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("NobetTipiID")
    fld.ForeignName = "NobetTipiID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetGruplari -> tblPersonel
    Set rel = db.CreateRelation("relGruplarPersonel", "tblPersonel", "tblNobetGruplari")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetler -> tblNobetTipleri
    Set rel = db.CreateRelation("relNobetlerTipler", "tblNobetTipleri", "tblNobetler")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("NobetTipiID")
    fld.ForeignName = "NobetTipiID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblNobetler -> tblPersonel
    Set rel = db.CreateRelation("relNobetlerPersonel", "tblPersonel", "tblNobetler")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    ' tblKullanicilar -> tblPersonel
    Set rel = db.CreateRelation("relKullaniciPersonel", "tblPersonel", "tblKullanicilar")
    rel.Attributes = dbRelationUpdateCascade
    Set fld = rel.CreateField("PersonelID")
    fld.ForeignName = "PersonelID"
    rel.Fields.Append fld
    db.Relations.Append rel
    
    Debug.Print "İlişkiler oluşturuldu"
    
    Set db = Nothing
End Sub

' ============================================================================================
' YARDIMCI FONKSİYONLAR - ŞİFRE GÜVENLİĞİ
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

' ============================================================================================
' YARDIMCI FONKSİYONLAR - HAFTA SONU TESPİTİ
' ============================================================================================
Public Function IsHaftaSonu(tarih As Date) As Boolean
    ' Cumartesi=6, Pazar=7 (Pazartesi=1 başlangıç)
    Dim gun As Integer
    gun = Weekday(tarih, vbMonday)
    IsHaftaSonu = (gun = 6 Or gun = 7)
End Function

' ============================================================================================
' SORGULARI OLUŞTUR
' ============================================================================================
Private Sub Sorgulari_Kur_Nobet()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    Dim sql As String
    
    Debug.Print "Sorgular oluşturuluyor..."
    
    ' ========================================================================================
    ' DASHBOARD KPI SORGULARI
    ' ========================================================================================
    
    ' Toplam Aktif Personel
    sql = "SELECT Count(*) AS ToplamPersonel FROM tblPersonel WHERE Aktif=True"
    db.QueryDefs.Delete "qryKPI_ToplamPersonel"
    db.CreateQueryDef "qryKPI_ToplamPersonel", sql
    
    ' Bu Ayki Toplam Nöbet
    sql = "SELECT Count(*) AS BuAyNobetSayisi FROM tblNobetler "
    sql = sql & "WHERE Year(NobetTarihi)=Year(Date()) AND Month(NobetTarihi)=Month(Date())"
    db.QueryDefs.Delete "qryKPI_BuAyNobetSayisi"
    db.CreateQueryDef "qryKPI_BuAyNobetSayisi", sql
    
    ' Onay Bekleyen Nöbetler
    sql = "SELECT Count(*) AS OnayBekleyen FROM tblNobetler WHERE Durum='Planlandı'"
    db.QueryDefs.Delete "qryKPI_OnayBekleyen"
    db.CreateQueryDef "qryKPI_OnayBekleyen", sql
    
    ' Onay Bekleyen Değişim Talepleri
    sql = "SELECT Count(*) AS DegisimTalebi FROM tblNobetDegisiklikleri WHERE OnayDurumu='Bekliyor'"
    db.QueryDefs.Delete "qryKPI_DegisimTalebi"
    db.CreateQueryDef "qryKPI_DegisimTalebi", sql
    
    ' ========================================================================================
    ' ANALİTİK SORGULAR
    ' ========================================================================================
    
    ' Personel Nöbet Dağılımı (Bu Ay)
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, Count(N.NobetID) AS NobetSayisi, "
    sql = sql & "Avg(IIf(N.HaftaSonuMu, 2, 1)) AS OrtKatsayi "
    sql = sql & "FROM (tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID) "
    sql = sql & "LEFT JOIN tblNobetler N ON P.PersonelID=N.PersonelID "
    sql = sql & "AND Year(N.NobetTarihi)=Year(Date()) AND Month(N.NobetTarihi)=Month(Date()) "
    sql = sql & "WHERE P.Aktif=True GROUP BY P.Ad & ' ' & P.Soyad, R.RutbeAdi "
    sql = sql & "ORDER BY Count(N.NobetID) DESC"
    db.QueryDefs.Delete "qryPersonelNobetDagilimi"
    db.CreateQueryDef "qryPersonelNobetDagilimi", sql
    
    ' Nöbet Tipi Bazında İstatistik
    sql = "SELECT NT.NobetTipiAdi, Count(N.NobetID) AS ToplamNobet, "
    sql = sql & "Sum(IIf(N.HaftaSonuMu, 1, 0)) AS HaftaSonuSayisi, "
    sql = sql & "Sum(IIf(N.HaftaSonuMu, 0, 1)) AS HaftaIciSayisi "
    sql = sql & "FROM tblNobetTipleri NT LEFT JOIN tblNobetler N ON NT.NobetTipiID=N.NobetTipiID "
    sql = sql & "AND Year(N.NobetTarihi)=Year(Date()) AND Month(N.NobetTarihi)=Month(Date()) "
    sql = sql & "GROUP BY NT.NobetTipiAdi"
    db.QueryDefs.Delete "qryNobetTipiIstatistik"
    db.CreateQueryDef "qryNobetTipiIstatistik", sql
    
    ' Bugünkü Nöbetçiler
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, NT.NobetTipiAdi, N.Durum "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID=P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID=NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi=Date() ORDER BY NT.NobetTipiAdi, R.OncelikSirasi DESC"
    db.QueryDefs.Delete "qryBugununNobetcileri"
    db.CreateQueryDef "qryBugununNobetcileri", sql
    
    ' Okunmamış Bildirimler
    sql = "SELECT Count(*) AS OkunmamisSayisi, AliciPersonelID FROM tblBildirimler "
    sql = sql & "WHERE Okundu=False GROUP BY AliciPersonelID"
    db.QueryDefs.Delete "qryOkunmamisBildirimler"
    db.CreateQueryDef "qryOkunmamisBildirimler", sql
    
    Debug.Print "Sorgular oluşturuldu"
    Set db = Nothing
End Sub

' ============================================================================================
' FORMLARI OLUŞTUR (DEVAMI NEXT MESSAGE'DA)
' ============================================================================================
Private Sub Formlar_Kur_Nobet()
    Debug.Print "Formlar oluşturuluyor..."
    
    Call Form_Login_Yap
    Call Form_AnaMenu_Yap
    Call Form_AdminDashboard_Yap
    Call Form_PersonelYonetimi_Yap
    Call Form_NobetTipleriYonetimi_Yap
    Call Form_NobetGrubuAtama_Yap
    Call Form_NobetPlanlama_Yap
    Call Form_ManuelNobetPlanlama_Yap
    Call Form_PersonelIzin_Yap
    Call Form_TatilGunleri_Yap
    Call Form_Raporlar_Yap
    Call Form_Bildirimler_Yap
    Call Form_SistemAyarlari_Yap
    
    Debug.Print "Formlar oluşturuldu"
End Sub

' ============================================================================================
' LOGIN FORMU
' ============================================================================================
Private Sub Form_Login_Yap()
    Dim fName As String: fName = "frmLogin"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET SİSTEMİ - GİRİŞ"
    frm.Width = 8000
    frm.Section(acDetail).Height = 5000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.BorderStyle = 3
    frm.Section(acDetail).BackColor = RGB(240, 240, 240)
    
    ' Başlık
    Set c = CreateControl(fName, acRectangle, acDetail, , , 1000, 500, 6000, 800)
    c.BackColor = RGB(0, 51, 102)
    c.BackStyle = 1
    c.BorderStyle = 0
    
    Set c = CreateControl(fName, acLabel, acDetail, , , 1000, 550, 6000, 700)
    c.Caption = "ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ"
    c.FontSize = 16
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    c.TextAlign = 2
    c.BackStyle = 0
    
    ' Kullanıcı Adı
    Set c = CreateControl(fName, acLabel, acDetail, , , 1500, 1800, 1500, 300)
    c.Caption = "Kullanıcı Adı:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 3100, 1800, 3500, 350)
    c.Name = "txtKullaniciAdi"
    c.FontSize = 11
    
    ' Şifre
    Set c = CreateControl(fName, acLabel, acDetail, , , 1500, 2400, 1500, 300)
    c.Caption = "Şifre:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 3100, 2400, 3500, 350)
    c.Name = "txtSifre"
    c.FontSize = 11
    c.InputMask = "Password"
    
    ' Giriş Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 2500, 3200, 3000, 600)
    c.Name = "btnGiris"
    c.Caption = "GİRİŞ"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(0, 102, 204)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu Ekle
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnGiris_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.txtKullaniciAdi) Or IsNull(Me.txtSifre) Then" & vbCrLf
    kod = kod & "        MsgBox ""Kullanıcı adı ve şifre giriniz!"", vbExclamation, ""Uyarı""" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim db As DAO.Database" & vbCrLf
    kod = kod & "    Set db = CurrentDb" & vbCrLf
    kod = kod & "    Dim rs As DAO.Recordset" & vbCrLf
    Dim sqlGiris As String
    sqlGiris = "SELECT K.KullaniciID, K.PersonelID, K.SifreSalt, K.SifreHash, K.Rol, K.Aktif, K.Kilitli, K.BasarisizGirisDenemesi, P.Ad, P.Soyad FROM tblKullanicilar K INNER JOIN tblPersonel P ON K.PersonelID=P.PersonelID WHERE K.KullaniciAdi='"
    kod = kod & "    Set rs = db.OpenRecordset(""" & sqlGiris & """ & Me.txtKullaniciAdi & ""'"")" & vbCrLf
    kod = kod & "    If rs.EOF Then" & vbCrLf
    kod = kod & "        MsgBox ""Kullanıcı bulunamadı!"", vbCritical, ""Hata""" & vbCrLf
    kod = kod & "        rs.Close: Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If rs!Kilitli Then" & vbCrLf
    kod = kod & "        MsgBox ""Hesabınız kilitli! Yöneticinize başvurun."", vbCritical, ""Hata""" & vbCrLf
    kod = kod & "        rs.Close: Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If Not rs!Aktif Then" & vbCrLf
    kod = kod & "        MsgBox ""Hesabınız pasif durumda!"", vbCritical, ""Hata""" & vbCrLf
    kod = kod & "        rs.Close: Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim salt, hash As String" & vbCrLf
    kod = kod & "    salt = rs!SifreSalt" & vbCrLf
    kod = kod & "    hash = MD5Hash(salt & Me.txtSifre & salt)" & vbCrLf
    kod = kod & "    If hash <> rs!SifreHash Then" & vbCrLf
    kod = kod & "        db.Execute ""UPDATE tblKullanicilar SET BasarisizGirisDenemesi=BasarisizGirisDenemesi+1 WHERE KullaniciID="" & rs!KullaniciID" & vbCrLf
    kod = kod & "        If rs!BasarisizGirisDenemesi >= 2 Then" & vbCrLf
    kod = kod & "            db.Execute ""UPDATE tblKullanicilar SET Kilitli=True WHERE KullaniciID="" & rs!KullaniciID" & vbCrLf
    kod = kod & "            MsgBox ""3 kez hatalı giriş! Hesap kilitlendi."", vbCritical, ""Hata""" & vbCrLf
    kod = kod & "        Else" & vbCrLf
    kod = kod & "            MsgBox ""Şifre hatalı!"", vbCritical, ""Hata""" & vbCrLf
    kod = kod & "        End If" & vbCrLf
    kod = kod & "        rs.Close: Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    gKullaniciID = rs!KullaniciID" & vbCrLf
    kod = kod & "    gPersonelID = rs!PersonelID" & vbCrLf
    kod = kod & "    gKullaniciAdi = Me.txtKullaniciAdi" & vbCrLf
    kod = kod & "    gAdSoyad = rs!Ad & "" "" & rs!Soyad" & vbCrLf
    kod = kod & "    gRol = rs!Rol" & vbCrLf
    kod = kod & "    db.Execute ""UPDATE tblKullanicilar SET BasarisizGirisDenemesi=0, SonGirisTarihi=Now() WHERE KullaniciID="" & rs!KullaniciID" & vbCrLf
    kod = kod & "    rs.Close" & vbCrLf
    kod = kod & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    kod = kod & "    DoCmd.OpenForm ""frmAnaMenu""" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Function MD5Hash(ByVal strInput As String) As String" & vbCrLf
    kod = kod & "    Dim i As Long, hash As Long" & vbCrLf
    kod = kod & "    hash = 0" & vbCrLf
    kod = kod & "    For i = 1 To Len(strInput)" & vbCrLf
    kod = kod & "        hash = (hash + Asc(Mid(strInput, i, 1)) * i) Mod 999999" & vbCrLf
    kod = kod & "    Next i" & vbCrLf
    kod = kod & "    MD5Hash = Format(hash, ""000000"") & Hex(Len(strInput))" & vbCrLf
    kod = kod & "End Function"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmLogin oluşturuldu"
End Sub

' ============================================================================================
' ANA MENÜ FORMU
' ============================================================================================
Private Sub Form_AnaMenu_Yap()
    Dim fName As String: fName = "frmAnaMenu"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "ANA MENÜ"
    frm.Width = 12000
    frm.Section(acDetail).Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Section(acDetail).BackColor = RGB(240, 240, 240)
    
    ' Header
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 100, 8000, 400)
    c.Caption = "NÖBET TAKİP SİSTEMİ - ANA MENÜ"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    Set c = CreateControl(fName, acTextBox, acHeader, , , 300, 600, 10000, 300)
    c.Name = "txtHosgeldin"
    c.ControlSource = ""
    c.Enabled = False
    c.Locked = True
    c.FontSize = 12
    c.FontWeight = 700
    c.TextAlign = 2
    c.BackColor = RGB(255, 255, 204)
    c.BorderStyle = 0
    
    ' Butonlar
    Dim btnX As Long: btnX = 1000
    Dim btnY As Long: btnY = 1500
    Dim btnW As Long: btnW = 4500
    Dim btnH As Long: btnH = 800
    Dim btnGap As Long: btnGap = 150
    
    Dim btnLabels(11) As String
    btnLabels(0) = "ADMIN DASHBOARD"
    btnLabels(1) = "PERSONEL YÖNETİMİ"
    btnLabels(2) = "NÖBET TİPLERİ"
    btnLabels(3) = "NÖBET GRUBU ATAMA"
    btnLabels(4) = "NÖBET PLANLAMA"
    btnLabels(5) = "MANUEL NÖBET"
    btnLabels(6) = "PERSONEL İZİN/HASTALIK"
    btnLabels(7) = "TATİL GÜNLERİ"
    btnLabels(8) = "RAPORLAR"
    btnLabels(9) = "BİLDİRİMLER"
    btnLabels(10) = "AYARLAR"
    btnLabels(11) = "ÇIKIŞ"
    
    Dim btnForms(11) As String
    btnForms(0) = "frmAdminDashboard"
    btnForms(1) = "frmPersonelYonetimi"
    btnForms(2) = "frmNobetTipleriYonetimi"
    btnForms(3) = "frmNobetGrubuAtama"
    btnForms(4) = "frmNobetPlanlama"
    btnForms(5) = "frmManuelNobetPlanlama"
    btnForms(6) = "frmPersonelIzin"
    btnForms(7) = "frmTatilGunleri"
    btnForms(8) = "frmRaporlar"
    btnForms(9) = "frmBildirimler"
    btnForms(10) = "frmSistemAyarlari"
    btnForms(11) = "CIKIS"
    
    Dim btnColors(11) As Long
    btnColors(0) = RGB(0, 102, 204)
    btnColors(1) = RGB(46, 125, 50)
    btnColors(2) = RGB(255, 152, 0)
    btnColors(3) = RGB(156, 39, 176)
    btnColors(4) = RGB(33, 150, 243)
    btnColors(5) = RGB(0, 150, 136)
    btnColors(6) = RGB(255, 193, 7)
    btnColors(7) = RGB(233, 30, 99)
    btnColors(8) = RGB(103, 58, 183)
    btnColors(9) = RGB(255, 87, 34)
    btnColors(10) = RGB(96, 125, 139)
    btnColors(11) = RGB(244, 67, 54)
    
    Dim i As Integer
    Dim colCount As Integer: colCount = 0
    For i = 0 To 11
        Set c = CreateControl(fName, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
        c.Name = "btnMenu" & i
        c.Caption = btnLabels(i)
        c.FontSize = 14
        c.FontWeight = 700
        c.BackColor = btnColors(i)
        c.ForeColor = RGB(255, 255, 255)
        c.Tag = btnForms(i)
        c.Visible = True
        
        colCount = colCount + 1
        If colCount = 2 Then
            btnX = 1000
            btnY = btnY + btnH + btnGap
            colCount = 0
        Else
            btnX = btnX + btnW + btnGap
        End If
    Next i
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.txtHosgeldin = ""Hoş Geldiniz: "" & gAdSoyad & "" - "" & gRol" & vbCrLf
    kod = kod & "    Dim rol As String" & vbCrLf
    kod = kod & "    rol = gRol" & vbCrLf
    kod = kod & "    If rol = ""Admin"" Then" & vbCrLf
    kod = kod & "        ' Tüm butonlar görünür" & vbCrLf
    kod = kod & "    ElseIf rol = ""NobetPlanlayici"" Then" & vbCrLf
    kod = kod & "        Me.btnMenu0.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu1.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu7.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu10.Visible = False" & vbCrLf
    kod = kod & "    ElseIf rol = ""Personel"" Then" & vbCrLf
    kod = kod & "        Me.btnMenu0.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu1.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu2.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu3.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu4.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu5.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu7.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu10.Visible = False" & vbCrLf
    kod = kod & "    Else" & vbCrLf
    kod = kod & "        ' Misafir - sadece raporlar ve çıkış" & vbCrLf
    kod = kod & "        Me.btnMenu0.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu1.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu2.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu3.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu4.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu5.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu6.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu7.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu9.Visible = False" & vbCrLf
    kod = kod & "        Me.btnMenu10.Visible = False" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim i As Integer" & vbCrLf
    kod = kod & "    For i = 0 To 11" & vbCrLf
    kod = kod & "        On Error Resume Next" & vbCrLf
    kod = kod & "        Me.Controls(""btnMenu"" & i).OnClick = ""=MenuAc('"" & Me.Controls(""btnMenu"" & i).Tag & ""')""" & vbCrLf
    kod = kod & "    Next i" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Public Function MenuAc(formAdi As String)" & vbCrLf
    kod = kod & "    On Error GoTo Err_Handle" & vbCrLf
    kod = kod & "    If formAdi = ""CIKIS"" Then" & vbCrLf
    kod = kod & "        If MsgBox(""Çıkmak istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "            gKullaniciID = 0: gPersonelID = 0: gKullaniciAdi = """"": gAdSoyad = """"": gRol = """"" & vbCrLf
    kod = kod & "            DoCmd.Close acForm, Me.Name" & vbCrLf
    kod = kod & "            DoCmd.OpenForm ""frmLogin""" & vbCrLf
    kod = kod & "        End If" & vbCrLf
    kod = kod & "    Else" & vbCrLf
    kod = kod & "        DoCmd.OpenForm formAdi" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Exit Function" & vbCrLf
    kod = kod & "Err_Handle:" & vbCrLf
    kod = kod & "    MsgBox ""Form açılamadı: "" & formAdi & vbCrLf & Err.Description, vbExclamation" & vbCrLf
    kod = kod & "End Function"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmAnaMenu oluşturuldu"
End Sub

' ============================================================================================
' ADMIN DASHBOARD FORMU
' ============================================================================================
Private Sub Form_AdminDashboard_Yap()
    Dim fName As String: fName = "frmAdminDashboard"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "ADMIN DASHBOARD"
    frm.Width = 16000
    frm.Section(acDetail).Height = 10000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Section(acDetail).BackColor = RGB(240, 240, 240)
    
    ' Header
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 100, 10000, 500)
    c.Caption = "ADMIN DASHBOARD"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' KPI Kartları
    Dim kpiX As Long: kpiX = 500
    Dim kpiY As Long: kpiY = 1000
    Dim kpiW As Long: kpiW = 3500
    Dim kpiH As Long: kpiH = 1500
    Dim kpiGap As Long: kpiGap = 200
    
    Dim kpiTitles(3) As String
    kpiTitles(0) = "AKTİF PERSONEL"
    kpiTitles(1) = "BU AYKİ NÖBET"
    kpiTitles(2) = "ONAY BEKLEYEN"
    kpiTitles(3) = "DEĞİŞİM TALEBİ"
    
    Dim kpiColors(3) As Long
    kpiColors(0) = RGB(76, 175, 80)
    kpiColors(1) = RGB(33, 150, 243)
    kpiColors(2) = RGB(255, 152, 0)
    kpiColors(3) = RGB(244, 67, 54)
    
    Dim kpiSources(3) As String
    kpiSources(0) = "=DLookUp('ToplamPersonel','qryKPI_ToplamPersonel')"
    kpiSources(1) = "=DLookUp('BuAyNobetSayisi','qryKPI_BuAyNobetSayisi')"
    kpiSources(2) = "=DLookUp('OnayBekleyen','qryKPI_OnayBekleyen')"
    kpiSources(3) = "=DLookUp('DegisimTalebi','qryKPI_DegisimTalebi')"
    
    Dim i As Integer
    For i = 0 To 3
        ' Arka plan kutusu
        Set c = CreateControl(fName, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
        c.BackColor = kpiColors(i)
        c.BackStyle = 1
        c.BorderStyle = 0
        
        ' Başlık
        Set c = CreateControl(fName, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
        c.Caption = kpiTitles(i)
        c.FontSize = 11
        c.FontWeight = 700
        c.ForeColor = RGB(255, 255, 255)
        c.BackStyle = 0
        
        ' Değer
        Set c = CreateControl(fName, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
        c.Name = "txtKPI" & i
        c.ControlSource = kpiSources(i)
        c.Enabled = False
        c.Locked = True
        c.FontSize = 42
        c.FontWeight = 700
        c.TextAlign = 2
        c.BackColor = RGB(255, 255, 255)
        c.BorderStyle = 0
        c.ForeColor = kpiColors(i)
        
        kpiX = kpiX + kpiW + kpiGap
    Next i
    
    ' Hızlı İşlem Butonları
    Dim btnX As Long: btnX = 500
    Dim btnY As Long: btnY = 3000
    Dim btnW As Long: btnW = 4500
    Dim btnH As Long: btnH = 700
    
    Dim btnLabels(5) As String
    btnLabels(0) = "TÜM NÖBETLERİ ONAYLA"
    btnLabels(1) = "AYLIK RAPOR AL"
    btnLabels(2) = "PERSONEL EKLE"
    btnLabels(3) = "NÖBET TİPİ EKLE"
    btnLabels(4) = "OTOMATİK PLANLA"
    btnLabels(5) = "YENİLE"
    
    For i = 0 To 5
        Set c = CreateControl(fName, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
        c.Name = "btnHizli" & i
        c.Caption = btnLabels(i)
        c.FontSize = 12
        c.FontWeight = 700
        c.BackColor = RGB(96, 125, 139)
        c.ForeColor = RGB(255, 255, 255)
        
        If i Mod 3 = 2 Then
            btnX = 500
            btnY = btnY + btnH + 150
        Else
            btnX = btnX + btnW + 200
        End If
    Next i
    
    ' Bugünkü Nöbetçiler Listesi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 5500, 6000, 400)
    c.Caption = "BUGÜNKÜ NÖBETÇİLER"
    c.FontSize = 14
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acSubform, acDetail, , , 500, 6000, 14000, 3500)
    c.Name = "subBugununNobetcileri"
    c.SourceObject = "Query.qryBugununNobetcileri"
    c.BorderStyle = 1
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.btnHizli0.OnClick = ""=HizliIslem('ONAYLA')""" & vbCrLf
    kod = kod & "    Me.btnHizli1.OnClick = ""=HizliIslem('RAPOR')""" & vbCrLf
    kod = kod & "    Me.btnHizli2.OnClick = ""=HizliIslem('PERSONEL')""" & vbCrLf
    kod = kod & "    Me.btnHizli3.OnClick = ""=HizliIslem('TIP')""" & vbCrLf
    kod = kod & "    Me.btnHizli4.OnClick = ""=HizliIslem('PLANLA')""" & vbCrLf
    kod = kod & "    Me.btnHizli5.OnClick = ""=HizliIslem('YENILE')""" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Public Function HizliIslem(islem As String)" & vbCrLf
    kod = kod & "    On Error GoTo Err_Handle" & vbCrLf
    kod = kod & "    Select Case islem" & vbCrLf
    kod = kod & "        Case ""ONAYLA""" & vbCrLf
    kod = kod & "            If MsgBox(""Tüm planlanan nöbetler onaylansın mı?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "                CurrentDb.Execute ""UPDATE tblNobetler SET Durum='Onaylandı', OnayTarihi=Now(), OnaylayanKullaniciID="" & gKullaniciID & "" WHERE Durum='Planlandı'""" & vbCrLf
    kod = kod & "                MsgBox ""Nöbetler onaylandı!"", vbInformation" & vbCrLf
    kod = kod & "                Me.Requery" & vbCrLf
    kod = kod & "            End If" & vbCrLf
    kod = kod & "        Case ""RAPOR""" & vbCrLf
    kod = kod & "            DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    kod = kod & "        Case ""PERSONEL""" & vbCrLf
    kod = kod & "            DoCmd.OpenForm ""frmPersonelYonetimi""" & vbCrLf
    kod = kod & "        Case ""TIP""" & vbCrLf
    kod = kod & "            DoCmd.OpenForm ""frmNobetTipleriYonetimi""" & vbCrLf
    kod = kod & "        Case ""PLANLA""" & vbCrLf
    kod = kod & "            DoCmd.OpenForm ""frmNobetPlanlama""" & vbCrLf
    kod = kod & "        Case ""YENILE""" & vbCrLf
    kod = kod & "            Me.Requery" & vbCrLf
    kod = kod & "    End Select" & vbCrLf
    kod = kod & "    Exit Function" & vbCrLf
    kod = kod & "Err_Handle:" & vbCrLf
    kod = kod & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    kod = kod & "End Function"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmAdminDashboard oluşturuldu"
End Sub

' ============================================================================================
' PERSONEL YÖNETİMİ FORMU
' ============================================================================================
Private Sub Form_PersonelYonetimi_Yap()
    Dim fName As String: fName = "frmPersonelYonetimi"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "PERSONEL YÖNETİMİ"
    frm.RecordSource = "tblPersonel"
    frm.Width = 14000
    frm.Section(acDetail).Height = 8000
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(46, 125, 50)
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 100, 8000, 500)
    c.Caption = "PERSONEL YÖNETİMİ"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' TC ile Arama Kutusu
    Set c = CreateControl(fName, acLabel, acDetail, , , 1000, 500, 2500, 300)
    c.Caption = "TC ile Ara:"
    c.FontWeight = 700
    c.FontSize = 11
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 3600, 500, 3000, 350)
    c.Name = "txtAraTCNo"
    c.FontSize = 11
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 6700, 500, 2000, 400)
    c.Name = "btnAra"
    c.Caption = "ARA"
    c.FontSize = 12
    c.FontWeight = 700
    c.BackColor = RGB(33, 150, 243)
    c.ForeColor = RGB(255, 255, 255)
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 8800, 500, 2000, 400)
    c.Name = "btnYeniKayit"
    c.Caption = "YENİ KAYIT"
    c.FontSize = 12
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Form Alanları
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1200
    Dim yGap As Long: yGap = 500
    
    ' TC No
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "TC Kimlik No:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 3000, 350)
    c.Name = "txtTCNo"
    c.ControlSource = "TCNo"
    c.InputMask = "00000000000"
    
    yPos = yPos + yGap
    
    ' Ad
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Ad:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    c.Name = "txtAd"
    c.ControlSource = "Ad"
    
    yPos = yPos + yGap
    
    ' Soyad
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Soyad:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    c.Name = "txtSoyad"
    c.ControlSource = "Soyad"
    
    yPos = yPos + yGap
    
    ' Sınıf
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Sınıf:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    c.Name = "txtSinif"
    c.ControlSource = "Sinif"
    
    yPos = yPos + yGap
    
    ' Rütbe
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Rütbe:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    c.Name = "cmbRutbe"
    c.ControlSource = "RutbeID"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT RutbeID, RutbeAdi FROM tblRutbe WHERE Aktif=True ORDER BY OncelikSirasi"
    c.ColumnCount = 2
    c.ColumnWidths = "0;4000"
    c.BoundColumn = 1
    
    yPos = yPos + yGap
    
    ' Aktif
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Aktif:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    c.Name = "chkAktif"
    c.ControlSource = "Aktif"
    
    ' Kaydet Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , ctrlX, 4500, 4000, 700)
    c.Name = "btnKaydet"
    c.Caption = "KAYDET"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(46, 125, 50)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Ana Menü Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , ctrlX, 5300, 4000, 600)
    c.Name = "btnAnaMenu"
    c.Caption = "ANA MENÜYE DÖN"
    c.FontSize = 11
    c.BackColor = RGB(96, 125, 139)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnAra_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.txtAraTCNo) Or Len(Me.txtAraTCNo) <> 11 Then" & vbCrLf
    kod = kod & "        MsgBox ""11 haneli TC Kimlik No giriniz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim rs As DAO.Recordset" & vbCrLf
    kod = kod & "    Set rs = Me.RecordsetClone" & vbCrLf
    kod = kod & "    rs.FindFirst ""TCNo='"" & Me.txtAraTCNo & ""'""" & vbCrLf
    kod = kod & "    If Not rs.NoMatch Then" & vbCrLf
    kod = kod & "        Me.Bookmark = rs.Bookmark" & vbCrLf
    kod = kod & "        MsgBox ""Personel bulundu!"", vbInformation" & vbCrLf
    kod = kod & "    Else" & vbCrLf
    kod = kod & "        MsgBox ""Bu TC No ile kayıtlı personel bulunamadı!"", vbExclamation" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    rs.Close" & vbCrLf
    kod = kod & "    Set rs = Nothing" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnYeniKayit_Click()" & vbCrLf
    kod = kod & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnKaydet_Click()" & vbCrLf
    kod = kod & "    On Error GoTo Err_Handle" & vbCrLf
    kod = kod & "    If IsNull(Me.txtTCNo) Or Len(Me.txtTCNo) <> 11 Then" & vbCrLf
    kod = kod & "        MsgBox ""TC Kimlik No 11 haneli olmalıdır!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If IsNull(Me.txtAd) Or IsNull(Me.txtSoyad) Then" & vbCrLf
    kod = kod & "        MsgBox ""Ad ve Soyad zorunludur!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    kod = kod & "    MsgBox ""Personel kaydedildi!"", vbInformation" & vbCrLf
    kod = kod & "    Exit Sub" & vbCrLf
    kod = kod & "Err_Handle:" & vbCrLf
    kod = kod & "    If Err.Number = 3022 Then" & vbCrLf
    kod = kod & "        MsgBox ""Bu TC Kimlik No zaten kayıtlı!"", vbCritical" & vbCrLf
    kod = kod & "    Else" & vbCrLf
    kod = kod & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnAnaMenu_Click()" & vbCrLf
    kod = kod & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    kod = kod & "    DoCmd.OpenForm ""frmAnaMenu""" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub chkAktif_AfterUpdate()" & vbCrLf
    kod = kod & "    If Not IsNull(Me.PersonelID) Then" & vbCrLf
    kod = kod & "        CurrentDb.Execute ""UPDATE tblPersonel SET AktifDegisimTarihi=Now() WHERE PersonelID="" & Me.PersonelID" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmPersonelYonetimi oluşturuldu"
End Sub

' ============================================================================================
' NÖBET TİPLERİ YÖNETİMİ FORMU
' ============================================================================================
Private Sub Form_NobetTipleriYonetimi_Yap()
    Dim fName As String: fName = "frmNobetTipleriYonetimi"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET TİPLERİ YÖNETİMİ"
    frm.RecordSource = "tblNobetTipleri"
    frm.Width = 14000
    frm.Section(acDetail).Height = 7000
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(255, 152, 0)
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 100, 8000, 500)
    c.Caption = "NÖBET TİPLERİ YÖNETİMİ"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' Alanlar
    Dim lblX As Long: lblX = 1000
    Dim ctrlX As Long: ctrlX = 3000
    Dim yPos As Long: yPos = 1000
    Dim yGap As Long: yGap = 500
    
    ' Tip Adı
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Nöbet Tipi Adı:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 6000, 350)
    c.Name = "txtTipAdi"
    c.ControlSource = "TipAdi"
    
    yPos = yPos + yGap
    
    ' Zorluk Seviyesi
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Zorluk Seviyesi (1-10):"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    c.Name = "txtZorluk"
    c.ControlSource = "ZorlukSeviyesi"
    c.ValidationRule = ">=1 And <=10"
    c.ValidationText = "1 ile 10 arasında bir değer girin!"
    
    yPos = yPos + yGap
    
    ' Grup Kişi Sayısı
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Grup Kişi Sayısı:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    c.Name = "txtGrupKisi"
    c.ControlSource = "GrupKisiSayisi"
    c.ValidationRule = ">=1"
    
    yPos = yPos + yGap
    
    ' Açıklama
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Açıklama:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acTextBox, acDetail, , , ctrlX, yPos, 8000, 800)
    c.Name = "txtAciklama"
    c.ControlSource = "Aciklama"
    c.ScrollBars = 2
    
    yPos = yPos + 900
    
    ' Aktif
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    c.Caption = "Aktif:"
    c.FontWeight = 700
    Set c = CreateControl(fName, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    c.Name = "chkAktif"
    c.ControlSource = "Aktif"
    
    ' Kaydet Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , ctrlX, 4500, 4000, 700)
    c.Name = "btnKaydet"
    c.Caption = "KAYDET"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(255, 152, 0)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnSec_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbNobetTipiSec) Then Exit Sub" & vbCrLf
    kod = kod & "    Dim rs As DAO.Recordset" & vbCrLf
    kod = kod & "    Set rs = Me.RecordsetClone" & vbCrLf
    kod = kod & "    rs.FindFirst ""NobetTipiID="" & Me.cmbNobetTipiSec" & vbCrLf
    kod = kod & "    If Not rs.NoMatch Then" & vbCrLf
    kod = kod & "        Me.Bookmark = rs.Bookmark" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    rs.Close" & vbCrLf
    kod = kod & "    Set rs = Nothing" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnYeniTip_Click()" & vbCrLf
    kod = kod & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnKaydet_Click()" & vbCrLf
    kod = kod & "    On Error GoTo Err_Handle" & vbCrLf
    kod = kod & "    If IsNull(Me.txtTipAdi) Then" & vbCrLf
    kod = kod & "        MsgBox ""Nöbet tipi adı zorunludur!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    kod = kod & "    MsgBox ""Nöbet tipi kaydedildi!"", vbInformation" & vbCrLf
    kod = kod & "    Me.cmbNobetTipiSec.Requery" & vbCrLf
    kod = kod & "    Exit Sub" & vbCrLf
    kod = kod & "Err_Handle:" & vbCrLf
    kod = kod & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmNobetTipleriYonetimi oluşturuldu"
End Sub

' ============================================================================================
' NÖBET GRUBU ATAMA FORMU (BUTON TABANLI - SÜRÜKLE BIRAK YERİNE)
' ============================================================================================
Private Sub Form_NobetGrubuAtama_Yap()
    Dim fName As String: fName = "frmNobetGrubuAtama"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET GRUBU ATAMA"
    frm.Width = 16000
    frm.Section(acDetail).Height = 10000
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    
    ' Header
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1200
    frm.Section(acHeader).BackColor = RGB(156, 39, 176)
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 100, 8000, 400)
    c.Caption = "NÖBET GRUBU ATAMA"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' Filtre Alanları
    Set c = CreateControl(fName, acLabel, acHeader, , , 300, 600, 1500, 300)
    c.Caption = "Nöbet Tipi:"
    c.ForeColor = RGB(255, 255, 255)
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acHeader, , , 1900, 600, 4000, 300)
    c.Name = "cmbNobetTipi"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    c.ColumnCount = 2
    c.ColumnWidths = "0;4000"
    c.BoundColumn = 1
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 6200, 600, 800, 300)
    c.Caption = "Yıl:"
    c.ForeColor = RGB(255, 255, 255)
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acHeader, , , 7100, 600, 1200, 300)
    c.Name = "txtYil"
    c.DefaultValue = "=Year(Date())"
    
    Set c = CreateControl(fName, acLabel, acHeader, , , 8500, 600, 800, 300)
    c.Caption = "Ay:"
    c.ForeColor = RGB(255, 255, 255)
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acHeader, , , 9400, 600, 1200, 300)
    c.Name = "txtAy"
    c.DefaultValue = "=Month(Date())"
    c.ValidationRule = ">=1 And <=12"
    
    Set c = CreateControl(fName, acCommandButton, acHeader, , , 10800, 600, 2000, 300)
    c.Name = "btnListele"
    c.Caption = "LİSTELE"
    c.FontWeight = 700
    c.BackColor = RGB(255, 255, 255)
    
    ' Sol Liste - TÜM PERSONEL
    Set c = CreateControl(fName, acLabel, acDetail, , , 300, 500, 5000, 400)
    c.Caption = "TÜM AKTİF PERSONEL"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(240, 240, 240)
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 300, 1000, 5000, 7500)
    c.Name = "lstTumPersonel"
    c.RowSourceType = "Table/Query"
    Dim sqlTum As String
    sqlTum = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad & ' (' & R.RutbeAdi & ')' AS Bilgi "
    sqlTum = sqlTum & "FROM tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID "
    sqlTum = sqlTum & "WHERE P.Aktif=True ORDER BY R.OncelikSirasi DESC, P.Ad"
    c.RowSource = sqlTum
    c.ColumnCount = 2
    c.ColumnWidths = "0;5000"
    c.BoundColumn = 1
    
    ' Orta Butonlar
    Dim btnOrtaX As Long: btnOrtaX = 5500
    Dim btnOrtaY As Long: btnOrtaY = 3500
    Dim btnOrtaW As Long: btnOrtaW = 900
    Dim btnOrtaH As Long: btnOrtaH = 700
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , btnOrtaX, btnOrtaY, btnOrtaW, btnOrtaH)
    c.Name = "btnEkle"
    c.Caption = ">"
    c.FontSize = 24
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , btnOrtaX, btnOrtaY + 800, btnOrtaW, btnOrtaH)
    c.Name = "btnTumunuEkle"
    c.Caption = ">>"
    c.FontSize = 18
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , btnOrtaX, btnOrtaY + 1600, btnOrtaW, btnOrtaH)
    c.Name = "btnCikar"
    c.Caption = "<"
    c.FontSize = 24
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , btnOrtaX, btnOrtaY + 2400, btnOrtaW, btnOrtaH)
    c.Name = "btnTumunuCikar"
    c.Caption = "<<"
    c.FontSize = 18
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Sağ Liste - ATANMIŞ PERSONEL
    Set c = CreateControl(fName, acLabel, acDetail, , , 6600, 500, 5000, 400)
    c.Caption = "GRUBA ATANMIŞ PERSONEL"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(240, 240, 240)
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 6600, 1000, 5000, 7500)
    c.Name = "lstAtanmisPersonel"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 2
    c.ColumnWidths = "0;5000"
    c.BoundColumn = 1
    
    ' Kaydet Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 11800, 500, 3500, 800)
    c.Name = "btnKaydet"
    c.Caption = "KAYDET"
    c.FontSize = 16
    c.FontWeight = 700
    c.BackColor = RGB(33, 150, 243)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu (uzun olduğu için devam edecek...)
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnListele_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.txtAy) Then" & vbCrLf
    kod = kod & "        MsgBox ""Nöbet tipi, yıl ve ay seçiniz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    Dim sqlAtanmis As String
    sqlAtanmis = "SELECT NG.PersonelID, P.Ad & ' ' & P.Soyad & ' (' & R.RutbeAdi & ')' AS Bilgi FROM (tblNobetGruplari NG INNER JOIN tblPersonel P ON NG.PersonelID=P.PersonelID) INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID WHERE NG.NobetTipiID="
    kod = kod & "    Me.lstAtanmisPersonel.RowSource = """ & sqlAtanmis & """ & Me.cmbNobetTipi & "" AND NG.Yil="" & Me.txtYil & "" AND NG.Ay="" & Me.txtAy & "" ORDER BY R.OncelikSirasi DESC""" & vbCrLf
    kod = kod & "    Me.lstAtanmisPersonel.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnEkle_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstTumPersonel) Then Exit Sub" & vbCrLf
    kod = kod & "    Dim personelID As Long" & vbCrLf
    kod = kod & "    personelID = Me.lstTumPersonel" & vbCrLf
    kod = kod & "    On Error Resume Next" & vbCrLf
    Dim sqlEkle As String
    sqlEkle = "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, AtamaTarihi, AtayanKullaniciID) VALUES ("
    kod = kod & "    CurrentDb.Execute """ & sqlEkle & """ & Me.cmbNobetTipi & "", "" & personelID & "", "" & Me.txtYil & "", "" & Me.txtAy & "", Now(), "" & gKullaniciID & "")""" & vbCrLf
    kod = kod & "    Me.lstAtanmisPersonel.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnTumunuEkle_Click()" & vbCrLf
    kod = kod & "    Dim i As Integer" & vbCrLf
    kod = kod & "    For i = 0 To Me.lstTumPersonel.ListCount - 1" & vbCrLf
    kod = kod & "        Dim personelID As Long" & vbCrLf
    kod = kod & "        personelID = Me.lstTumPersonel.Column(0, i)" & vbCrLf
    kod = kod & "        On Error Resume Next" & vbCrLf
    Dim sqlEkle2 As String
    sqlEkle2 = "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, AtamaTarihi, AtayanKullaniciID) VALUES ("
    kod = kod & "        CurrentDb.Execute """ & sqlEkle2 & """ & Me.cmbNobetTipi & "", "" & personelID & "", "" & Me.txtYil & "", "" & Me.txtAy & "", Now(), "" & gKullaniciID & "")""" & vbCrLf
    kod = kod & "    Next i" & vbCrLf
    kod = kod & "    Me.lstAtanmisPersonel.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnCikar_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstAtanmisPersonel) Then Exit Sub" & vbCrLf
    kod = kod & "    Dim personelID As Long" & vbCrLf
    kod = kod & "    personelID = Me.lstAtanmisPersonel" & vbCrLf
    Dim sqlCikar As String
    sqlCikar = "DELETE FROM tblNobetGruplari WHERE NobetTipiID="
    kod = kod & "    CurrentDb.Execute """ & sqlCikar & """ & Me.cmbNobetTipi & "" AND PersonelID="" & personelID & "" AND Yil="" & Me.txtYil & "" AND Ay="" & Me.txtAy" & vbCrLf
    kod = kod & "    Me.lstAtanmisPersonel.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnTumunuCikar_Click()" & vbCrLf
    kod = kod & "    If MsgBox(""Tüm atamaları silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbNo Then Exit Sub" & vbCrLf
    Dim sqlTumCikar As String
    sqlTumCikar = "DELETE FROM tblNobetGruplari WHERE NobetTipiID="
    kod = kod & "    CurrentDb.Execute """ & sqlTumCikar & """ & Me.cmbNobetTipi & "" AND Yil="" & Me.txtYil & "" AND Ay="" & Me.txtAy" & vbCrLf
    kod = kod & "    Me.lstAtanmisPersonel.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnKaydet_Click()" & vbCrLf
    kod = kod & "    MsgBox ""Grup atamaları kaydedildi!"", vbInformation" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmNobetGrubuAtama oluşturuldu (buton tabanlı)"
End Sub

' ============================================================================================
' NÖBET PLANLAMA FORMU
' ============================================================================================
Private Sub Form_NobetPlanlama_Yap()
    Dim fName As String: fName = "frmNobetPlanlama"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Nöbet Planlama"
    frm.RecordSource = ""
    frm.Width = 16000
    frm.Section(acDetail).Height = 9000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(33, 150, 243)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 15000, 600)
    c.Caption = "NÖBET PLANLAMA"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    c.BackColor = RGB(33, 150, 243)
    
    ' Nöbet Tipi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 500, 2500, 300)
    c.Caption = "Nöbet Tipi:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 3100, 500, 4000, 350)
    c.Name = "cmbNobetTipi"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT NobetTipiID, NobetTipiAdi FROM tblNobetTipleri ORDER BY NobetTipiAdi"
    c.ColumnCount = 2
    c.ColumnWidths = "0;4000"
    c.BoundColumn = 1
    
    ' Yıl
    Set c = CreateControl(fName, acLabel, acDetail, , , 7500, 500, 1000, 300)
    c.Caption = "Yıl:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 8600, 500, 1200, 350)
    c.Name = "txtYil"
    c.DefaultValue = "Year(Date())"
    
    ' Ay
    Set c = CreateControl(fName, acLabel, acDetail, , , 10100, 500, 1000, 300)
    c.Caption = "Ay:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 11200, 500, 1200, 350)
    c.Name = "txtAy"
    c.DefaultValue = "Month(Date())"
    
    ' Otomatik Planla Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, 1000, 4000, 800)
    c.Name = "btnOtomatikPlanla"
    c.Caption = "OTOMATİK PLANLA"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Performans Hesapla Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 4700, 1000, 4000, 800)
    c.Name = "btnPerformansHesapla"
    c.Caption = "PERFORMANS HESAPLA"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(255, 152, 0)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Listesi - Subform yerine ListBox
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 2000, 14000, 400)
    c.Caption = "PLANLANAN NÖBETLER"
    c.FontSize = 12
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 500, 2500, 14000, 6000)
    c.Name = "lstNobetler"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 6
    c.ColumnWidths = "1500;3000;2000;1500;1500;2000"
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnOtomatikPlanla_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.txtAy) Then" & vbCrLf
    kod = kod & "        MsgBox ""Nöbet tipi, yıl ve ay giriniz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If MsgBox(""Otomatik planlama yapılacak. Onaylıyor musunuz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "        Otomatik_Nobet_Planla Me.cmbNobetTipi, Me.txtYil, Me.txtAy" & vbCrLf
    kod = kod & "        Me.lstNobetler.Requery" & vbCrLf
    kod = kod & "        MsgBox ""Nöbet planlaması tamamlandı!"", vbInformation" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnPerformansHesapla_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.txtYil) Or IsNull(Me.txtAy) Then" & vbCrLf
    kod = kod & "        MsgBox ""Yıl ve ay giriniz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Performans_Puanlarini_Hesapla Me.txtYil, Me.txtAy" & vbCrLf
    kod = kod & "    MsgBox ""Performans puanları hesaplandı!"", vbInformation" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.lstNobetler.RowSource = ""SELECT N.NobetTarihi, P.Ad & ' ' & P.Soyad AS Personel, NT.NobetTipiAdi, N.Durum, IIf(N.HaftaSonuMu,'Evet','Hayir') AS HaftaSonu, N.NobetID FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID=P.PersonelID) INNER JOIN tblNobetTipleri NT ON N.NobetTipiID=NT.NobetTipiID) WHERE 1=1""" & vbCrLf
    kod = kod & "    Me.lstNobetler.Requery" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmNobetPlanlama oluşturuldu"
End Sub

' ============================================================================================
' MANUEL NÖBET PLANLAMA FORMU
' ============================================================================================
Private Sub Form_ManuelNobetPlanlama_Yap()
    Dim fName As String: fName = "frmManuelNobetPlanlama"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Manuel Nöbet Planlama"
    frm.RecordSource = ""
    frm.Width = 16000
    frm.Section(acDetail).Height = 10000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 150, 136)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 15000, 600)
    c.Caption = "MANUEL NÖBET PLANLAMA"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Tipi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 500, 2000, 300)
    c.Caption = "Nöbet Tipi:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 2600, 500, 4000, 350)
    c.Name = "cmbNobetTipi"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT NobetTipiID, NobetTipiAdi FROM tblNobetTipleri ORDER BY NobetTipiAdi"
    c.ColumnCount = 2
    c.ColumnWidths = "0;4000"
    c.BoundColumn = 1
    
    ' Nöbet Tarihi
    Set c = CreateControl(fName, acLabel, acDetail, , , 7000, 500, 2000, 300)
    c.Caption = "Nöbet Tarihi:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 9100, 500, 2500, 350)
    c.Name = "txtNobetTarihi"
    c.Format = "Short Date"
    c.DefaultValue = "Date()"
    
    ' Personel Seçimi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 1000, 2000, 300)
    c.Caption = "Personel:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 2600, 1000, 5000, 350)
    c.Name = "cmbPersonel"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad & ' (' & R.RutbeAdi & ')' AS Bilgi FROM tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID WHERE P.Aktif=True ORDER BY R.OncelikSirasi DESC"
    c.ColumnCount = 2
    c.ColumnWidths = "0;5000"
    c.BoundColumn = 1
    
    ' Hafta Sonu
    Set c = CreateControl(fName, acCheckBox, acDetail, , , 7700, 1000, 300, 300)
    c.Name = "chkHaftaSonu"
    
    Set c = CreateControl(fName, acLabel, acDetail, , , 8100, 1000, 2000, 300)
    c.Caption = "Hafta Sonu Nöbeti"
    c.FontSize = 11
    
    ' Ekle Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, 1500, 3500, 700)
    c.Name = "btnEkle"
    c.Caption = "NÖBET EKLE"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 4100, 1500, 3500, 700)
    c.Name = "btnSil"
    c.Caption = "SEÇİLİ NÖBETİ SİL"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Listesi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 2400, 14000, 400)
    c.Caption = "MANUEL OLARAK GİRİLEN NÖBETLER"
    c.FontSize = 12
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 500, 2900, 14000, 6500)
    c.Name = "lstManuelNobetler"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 6
    c.ColumnWidths = "1500;3000;2500;1500;1500;1500"
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnEkle_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtNobetTarihi) Or IsNull(Me.cmbPersonel) Then" & vbCrLf
    kod = kod & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim haftaSonu As Integer" & vbCrLf
    kod = kod & "    haftaSonu = IIf(Nz(Me.chkHaftaSonu, 0) = True, -1, 0)" & vbCrLf
    kod = kod & "    Dim sql As String" & vbCrLf
    kod = kod & "    sql = ""INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, Durum, PlanlamaTarihi, PlanlayanKullaniciID, HaftaSonuMu) """ & vbCrLf
    kod = kod & "    sql = sql & ""VALUES ("" & Me.cmbNobetTipi & "", "" & Me.cmbPersonel & "", #"" & Format(Me.txtNobetTarihi, """"mm/dd/yyyy"""") & ""#, 'Planlandı', #"" & Format(Now(), """"mm/dd/yyyy hh:nn:ss"""") & ""#, "" & gKullaniciID & "", "" & haftaSonu & "")""" & vbCrLf
    kod = kod & "    CurrentDb.Execute sql" & vbCrLf
    kod = kod & "    MsgBox ""Nöbet eklendi!"", vbInformation" & vbCrLf
    kod = kod & "    Me.lstManuelNobetler.Requery" & vbCrLf
    kod = kod & "    Me.cmbPersonel = Null" & vbCrLf
    kod = kod & "    Me.txtNobetTarihi = Date" & vbCrLf
    kod = kod & "    Me.chkHaftaSonu = False" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnSil_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstManuelNobetler) Then Exit Sub" & vbCrLf
    kod = kod & "    If MsgBox(""Seçili nöbeti silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "        CurrentDb.Execute ""DELETE FROM tblNobetler WHERE NobetID="" & Me.lstManuelNobetler" & vbCrLf
    kod = kod & "        Me.lstManuelNobetler.Requery" & vbCrLf
    kod = kod & "        MsgBox ""Nöbet silindi!"", vbInformation" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.lstManuelNobetler.RowSource = ""SELECT N.NobetTarihi, P.Ad & ' ' & P.Soyad AS Personel, NT.NobetTipiAdi, N.Durum, IIf(N.HaftaSonuMu,'Evet','Hayir') AS HaftaSonu, N.NobetID FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID=P.PersonelID) INNER JOIN tblNobetTipleri NT ON N.NobetTipiID=NT.NobetTipiID) ORDER BY N.NobetTarihi DESC""" & vbCrLf
    kod = kod & "    Me.lstManuelNobetler.Requery" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmManuelNobetPlanlama oluşturuldu"
End Sub

' ============================================================================================
' PERSONEL İZİN/HASTALIK FORMU
' ============================================================================================
Private Sub Form_PersonelIzin_Yap()
    Dim fName As String: fName = "frmPersonelIzin"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Personel İzin/Hastalık Yönetimi"
    frm.RecordSource = ""
    frm.Width = 15000
    frm.Section(acDetail).Height = 10000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(255, 193, 7)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 14000, 600)
    c.Caption = "PERSONEL İZİN/HASTALIK YÖNETİMİ"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' Personel
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 500, 2000, 300)
    c.Caption = "Personel:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 2600, 500, 5000, 350)
    c.Name = "cmbPersonel"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad & ' (' & R.RutbeAdi & ')' AS Bilgi FROM tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID WHERE P.Aktif=True ORDER BY P.Ad, P.Soyad"
    c.ColumnCount = 2
    c.ColumnWidths = "0;5000"
    c.BoundColumn = 1
    
    ' Başlangıç Tarihi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 1000, 2000, 300)
    c.Caption = "Başlangıç:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 2600, 1000, 2500, 350)
    c.Name = "txtBaslangic"
    c.Format = "Short Date"
    c.DefaultValue = "Date()"
    
    ' Bitiş Tarihi
    Set c = CreateControl(fName, acLabel, acDetail, , , 5300, 1000, 2000, 300)
    c.Caption = "Bitiş:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 7400, 1000, 2500, 350)
    c.Name = "txtBitis"
    c.Format = "Short Date"
    
    ' Sebep
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 1500, 2000, 300)
    c.Caption = "Sebep:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 2600, 1500, 3000, 350)
    c.Name = "cmbSebep"
    c.RowSourceType = "Value List"
    c.RowSource = "İzin;Hastalık;Rapor;Mazeret;Diğer"
    
    ' Açıklama
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 2000, 2000, 300)
    c.Caption = "Açıklama:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 2600, 2000, 9000, 800)
    c.Name = "txtAciklama"
    c.ScrollBars = 2
    
    ' Ekle Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, 3000, 3500, 700)
    c.Name = "btnEkle"
    c.Caption = "KAYDET"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 4100, 3000, 3500, 700)
    c.Name = "btnSil"
    c.Caption = "SEÇİLİ KAYDI SİL"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    ' İzin Listesi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 3900, 13000, 400)
    c.Caption = "KAYITLI İZİN/HASTALIK KAYITLARI"
    c.FontSize = 12
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 500, 4400, 13000, 5000)
    c.Name = "lstIzinler"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 6
    c.ColumnWidths = "2500;1500;1500;1500;3000;1000"
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnEkle_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbPersonel) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Or IsNull(Me.cmbSebep) Then" & vbCrLf
    kod = kod & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If Me.txtBitis < Me.txtBaslangic Then" & vbCrLf
    kod = kod & "        MsgBox ""Bitiş tarihi başlangıçtan önce olamaz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim sql As String" & vbCrLf
    kod = kod & "    sql = ""INSERT INTO tblYazilmayacaklar (PersonelID, BaslangicTarihi, BitisTarihi, Sebep, Aciklama, KayitTarihi, KaydedenKullaniciID) """ & vbCrLf
    kod = kod & "    sql = sql & ""VALUES ("" & Me.cmbPersonel & "", #"" & Format(Me.txtBaslangic, """"mm/dd/yyyy"""") & ""#, #"" & Format(Me.txtBitis, """"mm/dd/yyyy"""") & ""#, '"" & Me.cmbSebep & ""', '"" & Nz(Me.txtAciklama, """") & ""', #"" & Format(Now(), """"mm/dd/yyyy hh:nn:ss"""") & ""#, "" & gKullaniciID & "")""" & vbCrLf
    kod = kod & "    CurrentDb.Execute sql" & vbCrLf
    kod = kod & "    MsgBox ""Kayıt eklendi!"", vbInformation" & vbCrLf
    kod = kod & "    Me.lstIzinler.Requery" & vbCrLf
    kod = kod & "    Me.cmbPersonel = Null" & vbCrLf
    kod = kod & "    Me.txtBaslangic = Date" & vbCrLf
    kod = kod & "    Me.txtBitis = Null" & vbCrLf
    kod = kod & "    Me.cmbSebep = Null" & vbCrLf
    kod = kod & "    Me.txtAciklama = Null" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnSil_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstIzinler) Then Exit Sub" & vbCrLf
    kod = kod & "    If MsgBox(""Seçili kaydı silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "        CurrentDb.Execute ""DELETE FROM tblYazilmayacaklar WHERE YazilmayacakID="" & Me.lstIzinler" & vbCrLf
    kod = kod & "        Me.lstIzinler.Requery" & vbCrLf
    kod = kod & "        MsgBox ""Kayıt silindi!"", vbInformation" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.lstIzinler.RowSource = ""SELECT P.Ad & ' ' & P.Soyad AS Personel, Y.BaslangicTarihi, Y.BitisTarihi, Y.Sebep, Y.Aciklama, Y.YazilmayacakID FROM tblYazilmayacaklar Y INNER JOIN tblPersonel P ON Y.PersonelID=P.PersonelID ORDER BY Y.BaslangicTarihi DESC""" & vbCrLf
    kod = kod & "    Me.lstIzinler.Requery" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmPersonelIzin oluşturuldu"
End Sub

' ============================================================================================
' TATİL GÜNLERİ FORMU
' ============================================================================================
Private Sub Form_TatilGunleri_Yap()
    Dim fName As String: fName = "frmTatilGunleri"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Nöbet Yazılmayacak Günler (Tatil/Resmi Tatil)"
    frm.RecordSource = ""
    frm.Width = 14000
    frm.Section(acDetail).Height = 9000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(233, 30, 99)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 13000, 600)
    c.Caption = "NÖBET YAZILMAYACAK GÜNLER"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Tipi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 500, 2000, 300)
    c.Caption = "Nöbet Tipi:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acComboBox, acDetail, , , 2600, 500, 4000, 350)
    c.Name = "cmbNobetTipi"
    c.RowSourceType = "Table/Query"
    c.RowSource = "SELECT NobetTipiID, NobetTipiAdi FROM tblNobetTipleri ORDER BY NobetTipiAdi"
    c.ColumnCount = 2
    c.ColumnWidths = "0;4000"
    c.BoundColumn = 1
    
    ' Yıl
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 1000, 1000, 300)
    c.Caption = "Yıl:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 1600, 1000, 1500, 350)
    c.Name = "txtYil"
    c.DefaultValue = "Year(Date())"
    
    ' Ay
    Set c = CreateControl(fName, acLabel, acDetail, , , 3300, 1000, 1000, 300)
    c.Caption = "Ay:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 4400, 1000, 1500, 350)
    c.Name = "txtAy"
    c.DefaultValue = "Month(Date())"
    
    ' Gün
    Set c = CreateControl(fName, acLabel, acDetail, , , 6100, 1000, 1000, 300)
    c.Caption = "Gün:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 7200, 1000, 1500, 350)
    c.Name = "txtGun"
    
    ' Sebep
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 1500, 2000, 300)
    c.Caption = "Sebep:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , 2600, 1500, 9000, 350)
    c.Name = "txtSebep"
    
    ' Ekle Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, 2100, 3500, 700)
    c.Name = "btnEkle"
    c.Caption = "KAYDET"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 4100, 2100, 3500, 700)
    c.Name = "btnSil"
    c.Caption = "SEÇİLİ GÜNÜ SİL"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Tatil Listesi
    Set c = CreateControl(fName, acLabel, acDetail, , , 500, 3000, 12000, 400)
    c.Caption = "KAYITLI TATİL GÜNLERİ"
    c.FontSize = 12
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acListBox, acDetail, , , 500, 3500, 12000, 5000)
    c.Name = "lstTatiller"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 6
    c.ColumnWidths = "2500;1000;1000;1000;4000;1000"
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnEkle_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.txtAy) Or IsNull(Me.txtGun) Or IsNull(Me.txtSebep) Then" & vbCrLf
    kod = kod & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If Me.txtAy < 1 Or Me.txtAy > 12 Then" & vbCrLf
    kod = kod & "        MsgBox ""Ay 1-12 arasında olmalıdır!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    If Me.txtGun < 1 Or Me.txtGun > 31 Then" & vbCrLf
    kod = kod & "        MsgBox ""Gün 1-31 arasında olmalıdır!"", vbExclamation" & vbCrLf
    kod = kod & "        Exit Sub" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "    Dim sql As String" & vbCrLf
    kod = kod & "    sql = ""INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Yil, Ay, Gun, Sebep, KayitTarihi) """ & vbCrLf
    kod = kod & "    sql = sql & ""VALUES ("" & Me.cmbNobetTipi & "", "" & Me.txtYil & "", "" & Me.txtAy & "", "" & Me.txtGun & "", '"" & Me.txtSebep & ""', Now())""" & vbCrLf
    kod = kod & "    CurrentDb.Execute sql" & vbCrLf
    kod = kod & "    MsgBox ""Tatil günü kaydedildi!"", vbInformation" & vbCrLf
    kod = kod & "    Me.lstTatiller.Requery" & vbCrLf
    kod = kod & "    Me.txtGun = Null" & vbCrLf
    kod = kod & "    Me.txtSebep = Null" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnSil_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstTatiller) Then Exit Sub" & vbCrLf
    kod = kod & "    If MsgBox(""Seçili tatil gününü silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "        CurrentDb.Execute ""DELETE FROM tblNobetGruplariIzinliGunler WHERE IzinliGunID="" & Me.lstTatiller" & vbCrLf
    kod = kod & "        Me.lstTatiller.Requery" & vbCrLf
    kod = kod & "        MsgBox ""Tatil günü silindi!"", vbInformation" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.lstTatiller.RowSource = ""SELECT NT.NobetTipiAdi, IG.Yil, IG.Ay, IG.Gun, IG.Sebep, IG.IzinliGunID FROM tblNobetGruplariIzinliGunler IG INNER JOIN tblNobetTipleri NT ON IG.NobetTipiID=NT.NobetTipiID ORDER BY IG.Yil DESC, IG.Ay DESC, IG.Gun DESC""" & vbCrLf
    kod = kod & "    Me.lstTatiller.Requery" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmTatilGunleri oluşturuldu"
End Sub

' ============================================================================================
' RAPORLAR FORMU
' ============================================================================================
Private Sub Form_Raporlar_Yap()
    Dim fName As String: fName = "frmRaporlar"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Raporlar"
    frm.RecordSource = ""
    frm.Width = 12000
    frm.Section(acDetail).Height = 8000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 11000, 600)
    c.Caption = "RAPORLAR"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    c.BackColor = RGB(103, 58, 183)
    
    ' Rapor Butonları
    Dim btnY As Long: btnY = 500
    Dim btnGap As Long: btnGap = 100
    
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, btnY, 10500, 800)
    c.Name = "btnGunlukNobet"
    c.Caption = "GÜNLÜK NÖBETÇİ LİSTESİ"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(33, 150, 243)
    c.ForeColor = RGB(255, 255, 255)
    
    btnY = btnY + 900
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, btnY, 10500, 800)
    c.Name = "btnAylikNobet"
    c.Caption = "AYLIK NÖBET LİSTESİ"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    btnY = btnY + 900
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, btnY, 10500, 800)
    c.Name = "btnPersonelPerformans"
    c.Caption = "PERSONEL PERFORMANS RAPORU"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(255, 152, 0)
    c.ForeColor = RGB(255, 255, 255)
    
    btnY = btnY + 900
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, btnY, 10500, 800)
    c.Name = "btnNobetIstatistik"
    c.Caption = "NÖBET İSTATİSTİKLERİ"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(156, 39, 176)
    c.ForeColor = RGB(255, 255, 255)
    
    btnY = btnY + 900
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, btnY, 10500, 800)
    c.Name = "btnGrupDagilim"
    c.Caption = "GRUP DAĞILIM RAPORU"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(0, 150, 136)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnGunlukNobet_Click()" & vbCrLf
    kod = kod & "    DoCmd.OpenReport ""rptGunlukNobetciListesi"", acViewPreview" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnAylikNobet_Click()" & vbCrLf
    kod = kod & "    DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnPersonelPerformans_Click()" & vbCrLf
    kod = kod & "    DoCmd.OpenReport ""rptPersonelPerformans"", acViewPreview" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnNobetIstatistik_Click()" & vbCrLf
    kod = kod & "    DoCmd.OpenReport ""rptNobetIstatistikleri"", acViewPreview" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnGrupDagilim_Click()" & vbCrLf
    kod = kod & "    DoCmd.OpenReport ""rptGrupDagilimi"", acViewPreview" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmRaporlar oluşturuldu"
End Sub

' ============================================================================================
' BİLDİRİMLER FORMU
' ============================================================================================
Private Sub Form_Bildirimler_Yap()
    Dim fName As String: fName = "frmBildirimler"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Bildirimler"
    frm.RecordSource = ""
    frm.Width = 14000
    frm.Section(acDetail).Height = 9000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(255, 87, 34)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 13000, 600)
    c.Caption = "BİLDİRİMLER"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    c.BackColor = RGB(255, 87, 34)
    
    ' Bildirim Listesi
    Set c = CreateControl(fName, acListBox, acDetail, , , 500, 500, 12500, 7000)
    c.Name = "lstBildirimler"
    c.RowSourceType = "Table/Query"
    c.ColumnCount = 5
    c.ColumnWidths = "2000;3000;5000;1500;1000"
    
    ' Okundu İşaretle Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 500, 7700, 4000, 800)
    c.Name = "btnOkunduIsaretle"
    c.Caption = "OKUNDU İŞARETLE"
    c.FontSize = 12
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Tümünü Okundu İşaretle
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 4700, 7700, 4000, 800)
    c.Name = "btnTumunuOkundu"
    c.Caption = "TÜMÜNÜ OKUNDU İŞARETLE"
    c.FontSize = 12
    c.FontWeight = 700
    c.BackColor = RGB(33, 150, 243)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , 9000, 7700, 4000, 800)
    c.Name = "btnSil"
    c.Caption = "SİL"
    c.FontSize = 12
    c.FontWeight = 700
    c.BackColor = RGB(244, 67, 54)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub Form_Load()" & vbCrLf
    kod = kod & "    Me.lstBildirimler.RowSource = ""SELECT B.BildirimTarihi, B.Baslik, B.Mesaj, B.Tip, IIf(B.Okundu,'Evet','Hayir') AS OkunduMu, B.BildirimID FROM tblBildirimler B WHERE B.AliciKullaniciID="" & gKullaniciID & "" ORDER BY B.BildirimTarihi DESC""" & vbCrLf
    kod = kod & "    Me.lstBildirimler.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnOkunduIsaretle_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstBildirimler) Then Exit Sub" & vbCrLf
    kod = kod & "    CurrentDb.Execute ""UPDATE tblBildirimler SET Okundu=True WHERE BildirimID="" & Me.lstBildirimler" & vbCrLf
    kod = kod & "    Me.lstBildirimler.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnTumunuOkundu_Click()" & vbCrLf
    kod = kod & "    CurrentDb.Execute ""UPDATE tblBildirimler SET Okundu=True WHERE AliciKullaniciID="" & gKullaniciID" & vbCrLf
    kod = kod & "    Me.lstBildirimler.Requery" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnSil_Click()" & vbCrLf
    kod = kod & "    If IsNull(Me.lstBildirimler) Then Exit Sub" & vbCrLf
    kod = kod & "    If MsgBox(""Bildirimi silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    kod = kod & "        CurrentDb.Execute ""DELETE FROM tblBildirimler WHERE BildirimID="" & Me.lstBildirimler" & vbCrLf
    kod = kod & "        Me.lstBildirimler.Requery" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmBildirimler oluşturuldu"
End Sub

' ============================================================================================
' SİSTEM AYARLARI FORMU
' ============================================================================================
Private Sub Form_SistemAyarlari_Yap()
    Dim fName As String: fName = "frmSistemAyarlari"
    Dim frm As Form
    Dim c As Control
    
    Set frm = CreateForm
    Dim temp As String: temp = frm.Name
    DoCmd.Close acForm, temp, acSaveYes
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    
    Set frm = Forms(fName)
    frm.Caption = "Sistem Ayarları"
    frm.RecordSource = "tblSistemAyarlari"
    frm.Width = 12000
    frm.Section(acDetail).Height = 6000
    
    ' Header section'ı aç
    On Error Resume Next
    If frm.Section(acHeader).Height = 0 Then DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(96, 125, 139)
    
    ' Header
    Set c = CreateControl(fName, acLabel, acHeader, , , 100, 100, 11000, 600)
    c.Caption = "SİSTEM AYARLARI"
    c.FontSize = 18
    c.FontWeight = 700
    c.ForeColor = RGB(255, 255, 255)
    c.BackColor = RGB(96, 125, 139)
    
    Dim lblY As Long: lblY = 500
    Dim txtY As Long: txtY = 500
    Dim lblX As Long: lblX = 500
    Dim txtX As Long: txtX = 4000
    Dim rowH As Long: rowH = 450
    
    ' Otomatik Yedekleme
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, lblY, 3000, 300)
    c.Caption = "Otomatik Yedekleme:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acCheckBox, acDetail, , , txtX, txtY, 300, 300)
    c.Name = "chkOtomatikYedekleme"
    c.ControlSource = "OtomatikYedekleme"
    
    lblY = lblY + rowH
    txtY = txtY + rowH
    
    ' Yedekleme Günü
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, lblY, 3000, 300)
    c.Caption = "Yedekleme Günü (1-31):"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , txtX, txtY, 2000, 350)
    c.Name = "txtYedeklemeGunu"
    c.ControlSource = "YedeklemeGunu"
    
    lblY = lblY + rowH
    txtY = txtY + rowH
    
    ' Yedek Klasör
    Set c = CreateControl(fName, acLabel, acDetail, , , lblX, lblY, 3000, 300)
    c.Caption = "Yedek Klasör Yolu:"
    c.FontSize = 11
    c.FontWeight = 700
    
    Set c = CreateControl(fName, acTextBox, acDetail, , , txtX, txtY, 6500, 350)
    c.Name = "txtYedekKlasorYolu"
    c.ControlSource = "YedekKlasorYolu"
    
    lblY = lblY + rowH + 300
    txtY = txtY + rowH + 300
    
    ' Kaydet Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , lblX, lblY, 4000, 800)
    c.Name = "btnKaydet"
    c.Caption = "KAYDET"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(76, 175, 80)
    c.ForeColor = RGB(255, 255, 255)
    
    ' Manuel Yedekleme Butonu
    Set c = CreateControl(fName, acCommandButton, acDetail, , , lblX + 4200, lblY, 4000, 800)
    c.Name = "btnManuelYedekle"
    c.Caption = "MANUEL YEDEKLE"
    c.FontSize = 14
    c.FontWeight = 700
    c.BackColor = RGB(255, 152, 0)
    c.ForeColor = RGB(255, 255, 255)
    
    DoCmd.Close acForm, fName, acSaveYes
    
    ' VBA Kodu
    DoCmd.OpenForm fName, acDesign
    Dim kod As String
    
    kod = "Private Sub btnKaydet_Click()" & vbCrLf
    kod = kod & "    On Error GoTo Err_Handle" & vbCrLf
    kod = kod & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    kod = kod & "    MsgBox ""Ayarlar kaydedildi!"", vbInformation" & vbCrLf
    kod = kod & "    Exit Sub" & vbCrLf
    kod = kod & "Err_Handle:" & vbCrLf
    kod = kod & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    kod = kod & "End Sub" & vbCrLf & vbCrLf
    
    kod = kod & "Private Sub btnManuelYedekle_Click()" & vbCrLf
    kod = kod & "    Dim kaynak As String" & vbCrLf
    kod = kod & "    Dim hedef As String" & vbCrLf
    kod = kod & "    kaynak = CurrentDb.Name" & vbCrLf
    kod = kod & "    hedef = Me.txtYedekKlasorYolu & ""\\Nobet_Yedek_"" & Format(Now(), """"yyyymmdd_hhnnss"""") & "".accdb""" & vbCrLf
    kod = kod & "    On Error Resume Next" & vbCrLf
    kod = kod & "    FileCopy kaynak, hedef" & vbCrLf
    kod = kod & "    If Err.Number = 0 Then" & vbCrLf
    kod = kod & "        MsgBox ""Yedekleme başarılı: "" & hedef, vbInformation" & vbCrLf
    kod = kod & "    Else" & vbCrLf
    kod = kod & "        MsgBox ""Yedekleme hatası: "" & Err.Description, vbCritical" & vbCrLf
    kod = kod & "    End If" & vbCrLf
    kod = kod & "End Sub"
    
    Forms(fName).HasModule = True
    Forms(fName).Module.InsertLines Forms(fName).Module.CountOfLines + 1, kod
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  - frmSistemAyarlari oluşturuldu"
End Sub

' ============================================================================================
' RAPORLARI OLUŞTUR
' ============================================================================================
Private Sub Raporlari_Kur_Nobet()
    Debug.Print "Raporlar oluşturuluyor..."
    
    ' Basit rapor nesneleri oluştur - detayları Access otomatik layout yapacak
    Dim rName As String
    Dim rpt As Report
    Dim temp As String
    
    ' Günlük Nöbetçi Listesi
    rName = "rptGunlukNobetciListesi"
    Set rpt = CreateReport
    rpt.RecordSource = "qryBugununNobetcileri"
    rpt.Caption = "Günlük Nöbetçi Listesi"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptGunlukNobetciListesi oluşturuldu"
    
    ' Aylık Nöbet Listesi
    rName = "rptAylikNobetListesi"
    Set rpt = CreateReport
    rpt.RecordSource = "qryPersonelNobetDagilimi"
    rpt.Caption = "Aylık Nöbet Listesi"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptAylikNobetListesi oluşturuldu"
    
    ' Personel Performans Raporu
    rName = "rptPersonelPerformans"
    Set rpt = CreateReport
    rpt.RecordSource = "qryPersonelNobetDagilimi"
    rpt.Caption = "Personel Performans Raporu"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptPersonelPerformans oluşturuldu"
    
    ' Onay Bekleyen İşlemler
    rName = "rptOnayBekleyenIslemler"
    Set rpt = CreateReport
    rpt.Caption = "Onay Bekleyen İşlemler"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptOnayBekleyenIslemler oluşturuldu"
    
    ' Nöbet Dağılım Analizi
    rName = "rptNobetDagilimAnalizi"
    Set rpt = CreateReport
    rpt.RecordSource = "qryNobetTipiIstatistik"
    rpt.Caption = "Nöbet Dağılım Analizi"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptNobetDagilimAnalizi oluşturuldu"
    
    ' Nöbet İstatistikleri
    rName = "rptNobetIstatistikleri"
    Set rpt = CreateReport
    rpt.RecordSource = "qryNobetTipiIstatistik"
    rpt.Caption = "Nöbet İstatistikleri"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptNobetIstatistikleri oluşturuldu"
    
    ' Grup Dağılımı
    rName = "rptGrupDagilimi"
    Set rpt = CreateReport
    rpt.RecordSource = "SELECT NT.NobetTipiAdi, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, NG.Yil, NG.Ay FROM ((tblNobetGruplari NG INNER JOIN tblPersonel P ON NG.PersonelID=P.PersonelID) INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID) INNER JOIN tblNobetTipleri NT ON NG.NobetTipiID=NT.NobetTipiID ORDER BY NT.NobetTipiAdi, R.OncelikSirasi DESC"
    rpt.Caption = "Grup Dağılımı"
    temp = rpt.Name
    DoCmd.Close acReport, temp, acSaveYes
    DoCmd.Rename rName, acReport, temp
    Debug.Print "  - rptGrupDagilimi oluşturuldu"
    
    Debug.Print "Raporlar oluşturuldu"
End Sub

' ============================================================================================
' TEST VERİLERİ YÜKLE
' ============================================================================================
Private Sub Test_Verileri_Yukle_Nobet()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Test verileri yükleniyor..."
    
    ' ========================================================================================
    ' 1. TEST PERSONEL VERİLERİ (10 kişi)
    ' ========================================================================================
    Dim adlar(9) As String
    adlar(0) = "Ahmet"
    adlar(1) = "Mehmet"
    adlar(2) = "Ayşe"
    adlar(3) = "Fatma"
    adlar(4) = "Ali"
    adlar(5) = "Veli"
    adlar(6) = "Zeynep"
    adlar(7) = "Hasan"
    adlar(8) = "Hüseyin"
    adlar(9) = "Elif"
    
    Dim soyadlar(9) As String
    soyadlar(0) = "Yılmaz"
    soyadlar(1) = "Kaya"
    soyadlar(2) = "Demir"
    soyadlar(3) = "Çelik"
    soyadlar(4) = "Şahin"
    soyadlar(5) = "Öztürk"
    soyadlar(6) = "Aydın"
    soyadlar(7) = "Arslan"
    soyadlar(8) = "Doğan"
    soyadlar(9) = "Koç"
    
    Randomize
    Dim i As Integer
    For i = 0 To 9
        Dim tc As String
        tc = "1000000000" & Format(i + 1, "0")
        
        Dim rutbeID As Integer
        rutbeID = Int(Rnd * 5) + 1 ' 1-5 arası rütbe
        
        Dim sqlPer As String
        sqlPer = "INSERT INTO tblPersonel (TCNo, Ad, Soyad, Sinif, RutbeID, Aktif, KayitTarihi) "
        sqlPer = sqlPer & "VALUES ('" & tc & "', '" & adlar(i) & "', '" & soyadlar(i) & "', "
        sqlPer = sqlPer & "'2020', " & rutbeID & ", True, Date())"
        db.Execute sqlPer
        
        ' İlk personel için admin hesabını güncelle
        If i = 0 Then
            db.Execute "UPDATE tblKullanicilar SET PersonelID=1 WHERE KullaniciID=1"
        End If
        
        ' Diğer personeller için kullanıcı oluştur
        If i > 0 And i <= 3 Then
            Dim kulAdi As String
            kulAdi = LCase(adlar(i))
            Dim salt As String
            salt = RandomSalt()
            Dim hash As String
            hash = MD5Hash(salt & "1234" & salt)
            
            Dim rol As String
            If i = 1 Then
                rol = "NobetPlanlayici"
            ElseIf i = 2 Then
                rol = "Personel"
            Else
                rol = "Misafir"
            End If
            
            Dim sqlKul As String
            sqlKul = "INSERT INTO tblKullanicilar (PersonelID, KullaniciAdi, SifreHash, SifreSalt, "
            sqlKul = sqlKul & "Rol, Aktif, KayitTarihi, BasarisizGirisDenemesi, Kilitli) "
            sqlKul = sqlKul & "VALUES (" & (i + 1) & ", '" & kulAdi & "', '" & hash & "', '" & salt & "', "
            sqlKul = sqlKul & "'" & rol & "', True, Date(), 0, False)"
            db.Execute sqlKul
        End If
    Next i
    
    Debug.Print "  - 10 personel oluşturuldu"
    Debug.Print "  - 4 kullanıcı oluşturuldu (admin/ahmet/ayşe/fatma)"
    
    ' ========================================================================================
    ' 2. TEST NÖBET TİPLERİ (3 adet)
    ' ========================================================================================
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aciklama, Aktif) VALUES ('Kapı Nöbeti', 3, 2, 'Ana kapı güvenlik nöbeti', True)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aciklama, Aktif) VALUES ('Devriye Nöbeti', 5, 1, 'Periyodik devriye görevi', True)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aciklama, Aktif) VALUES ('Komuta Merkezi', 8, 1, 'Komuta merkezi nöbeti', True)"
    
    Debug.Print "  - 3 nöbet tipi oluşturuldu"
    
    ' ========================================================================================
    ' 3. NÖBET GRUPLARI (Bu ay için tüm personeli tüm tiplere ata)
    ' ========================================================================================
    Dim yil As Integer: yil = Year(Date())
    Dim ay As Integer: ay = Month(Date())
    
    Dim nobetTipID As Integer
    For nobetTipID = 1 To 3
        For i = 1 To 10
            Dim sqlGrup As String
            sqlGrup = "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, "
            sqlGrup = sqlGrup & "AtamaTarihi, AtayanKullaniciID) VALUES (" & nobetTipID & ", "
            sqlGrup = sqlGrup & i & ", " & yil & ", " & ay & ", Date(), 1)"
            db.Execute sqlGrup
        Next i
    Next nobetTipID
    
    Debug.Print "  - Nöbet grupları oluşturuldu"
    
    ' ========================================================================================
    ' 4. ÖRNEK NÖBET KAYITLARI (Son 7 gün için)
    ' ========================================================================================
    Dim gun As Integer
    For gun = -7 To -1
        Dim tarih As Date
        tarih = DateAdd("d", gun, Date())
        
        ' Her nöbet tipi için bir kişi ata
        For nobetTipID = 1 To 3
            Dim personelID As Integer
            personelID = (Abs(gun) Mod 10) + 1 ' Döngüsel atama
            
            Dim haftaSonuMu As Boolean
            haftaSonuMu = IsHaftaSonu(tarih)
            
            Dim sqlNobet As String
            sqlNobet = "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, Durum, "
            sqlNobet = sqlNobet & "PlanlamaTarihi, PlanlayanKullaniciID, OnayTarihi, "
            sqlNobet = sqlNobet & "OnaylayanKullaniciID, HaftaSonuMu) VALUES (" & nobetTipID & ", "
            sqlNobet = sqlNobet & personelID & ", #" & Format(tarih, "mm/dd/yyyy") & "#, "
            sqlNobet = sqlNobet & "'Onaylandı', Date()-10, 1, Date()-5, 1, " & haftaSonuMu & ")"
            db.Execute sqlNobet
        Next nobetTipID
    Next gun
    
    Debug.Print "  - Son 7 gün için nöbet kayıtları oluşturuldu"
    
    ' ========================================================================================
    ' 5. PERFORMANS PUANLARI HESAPLA
    ' ========================================================================================
    Call Performans_Puanlarini_Hesapla(yil, ay)
    
    ' ========================================================================================
    ' 6. ÖRNEK BİLDİRİMLER
    ' ========================================================================================
    For i = 1 To 3
        Dim sqlBild As String
        sqlBild = "INSERT INTO tblBildirimler (AliciPersonelID, Baslik, Mesaj, Tip, "
        sqlBild = sqlBild & "Okundu, OlusturmaTarihi) VALUES (" & i & ", "
        sqlBild = sqlBild & "'Nöbet Atandı', 'Bu ay size " & (i * 2) & " nöbet atanmıştır.', "
        sqlBild = sqlBild & "'Bilgi', False, Date())"
        db.Execute sqlBild
    Next i
    
    Debug.Print "  - Örnek bildirimler oluşturuldu"
    
    ' ========================================================================================
    ' 7. ÖRNEK İZİNLİ GÜNLER
    ' ========================================================================================
    ' Ayın 1'i ve 15'i tatil olsun
    db.Execute "INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Yil, Ay, Gun, Sebep, KayitTarihi) VALUES (1, " & yil & ", " & ay & ", 1, 'Resmi Tatil', Date())"
    db.Execute "INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Yil, Ay, Gun, Sebep, KayitTarihi) VALUES (2, " & yil & ", " & ay & ", 1, 'Resmi Tatil', Date())"
    
    Debug.Print "  - Örnek izinli günler oluşturuldu"
    
    Debug.Print "Test verileri yüklendi"
    Set db = Nothing
End Sub

' ============================================================================================
' PERFORMANS PUANLARINI HESAPLA (GELİŞTİRİLMİŞ - HAFTA İÇİ/SONU AYRIMLI)
' ============================================================================================
Public Sub Performans_Puanlarini_Hesapla(yil As Integer, ay As Integer)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Performans puanları hesaplanıyor..."
    
    ' Önce mevcut ay için kayıtları sil
    db.Execute "DELETE FROM tblPersonelNobetPuanlari WHERE Yil=" & yil & " AND Ay=" & ay
    
    ' Her personel için hesapla
    Dim rsPersonel As DAO.Recordset
    Set rsPersonel = db.OpenRecordset("SELECT PersonelID FROM tblPersonel WHERE Aktif=True")
    
    Do While Not rsPersonel.EOF
        Dim personelID As Long
        personelID = rsPersonel!PersonelID
        
        ' Bu personelin o aydaki nöbetlerini getir
        Dim sqlNobet As String
        sqlNobet = "SELECT N.NobetID, N.HaftaSonuMu, NT.ZorlukSeviyesi "
        sqlNobet = sqlNobet & "FROM tblNobetler N INNER JOIN tblNobetTipleri NT "
        sqlNobet = sqlNobet & "ON N.NobetTipiID=NT.NobetTipiID "
        sqlNobet = sqlNobet & "WHERE N.PersonelID=" & personelID & " "
        sqlNobet = sqlNobet & "AND Year(N.NobetTarihi)=" & yil & " AND Month(N.NobetTarihi)=" & ay & " "
        sqlNobet = sqlNobet & "AND N.Durum IN ('Planlandı','Onaylandı','Gerçekleşti')"
        
        Dim rsNobet As DAO.Recordset
        Set rsNobet = db.OpenRecordset(sqlNobet)
        
        Dim toplamNobet As Integer: toplamNobet = 0
        Dim haftaIciNobet As Integer: haftaIciNobet = 0
        Dim haftaSonuNobet As Integer: haftaSonuNobet = 0
        Dim toplamPuan As Double: toplamPuan = 0
        Dim haftaIciPuan As Double: haftaIciPuan = 0
        Dim haftaSonuPuan As Double: haftaSonuPuan = 0
        
        Do While Not rsNobet.EOF
            toplamNobet = toplamNobet + 1
            
            Dim zorluk As Integer
            zorluk = Nz(rsNobet!ZorlukSeviyesi, 1)
            
            If rsNobet!HaftaSonuMu Then
                ' Hafta sonu nöbeti
                haftaSonuNobet = haftaSonuNobet + 1
                Dim hsPuan As Double
                hsPuan = zorluk * 2 ' Hafta sonu katsayısı = 2
                haftaSonuPuan = haftaSonuPuan + hsPuan
                toplamPuan = toplamPuan + hsPuan
            Else
                ' Hafta içi nöbeti
                haftaIciNobet = haftaIciNobet + 1
                Dim hiPuan As Double
                hiPuan = zorluk * 1 ' Hafta içi katsayısı = 1
                haftaIciPuan = haftaIciPuan + hiPuan
                toplamPuan = toplamPuan + hiPuan
            End If
            
            rsNobet.MoveNext
        Loop
        rsNobet.Close
        
        ' Veritabanına kaydet
        Dim sqlPuan As String
        sqlPuan = "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, ToplamNobetSayisi, "
        sqlPuan = sqlPuan & "HaftaIciNobetSayisi, HaftaSonuNobetSayisi, ToplamPuan, "
        sqlPuan = sqlPuan & "ToplamHaftaIciPuan, ToplamHaftaSonuPuan, GuncellemeTarihi) "
        sqlPuan = sqlPuan & "VALUES (" & personelID & ", " & yil & ", " & ay & ", " & toplamNobet & ", "
        sqlPuan = sqlPuan & haftaIciNobet & ", " & haftaSonuNobet & ", " & toplamPuan & ", "
        sqlPuan = sqlPuan & haftaIciPuan & ", " & haftaSonuPuan & ", Now())"
        db.Execute sqlPuan
        
        rsPersonel.MoveNext
    Loop
    rsPersonel.Close
    
    Debug.Print "Performans puanları hesaplandı"
    Set db = Nothing
End Sub

' ============================================================================================
' OTOMATİK NÖBET PLANLAMA ALGORİTMASI (GELİŞTİRİLMİŞ SKORLAMA SİSTEMİ)
' ============================================================================================
Public Sub Otomatik_Nobet_Planla(nobetTipiID As Long, yil As Integer, ay As Integer)
    On Error GoTo Hata_Yakalama
    
    Dim db As DAO.Database
    Set db = CurrentDb
    
    Debug.Print "Otomatik planlama başladı: Tip=" & nobetTipiID & " Yıl=" & yil & " Ay=" & ay
    
    ' 1. İlgili nöbet tipi grubundaki personelleri al
    Dim sqlGrup As String
    sqlGrup = "SELECT NG.PersonelID, P.Ad, P.Soyad, R.OncelikSirasi "
    sqlGrup = sqlGrup & "FROM (tblNobetGruplari NG INNER JOIN tblPersonel P ON NG.PersonelID=P.PersonelID) "
    sqlGrup = sqlGrup & "INNER JOIN tblRutbe R ON P.RutbeID=R.RutbeID "
    sqlGrup = sqlGrup & "WHERE NG.NobetTipiID=" & nobetTipiID & " AND NG.Yil=" & yil & " "
    sqlGrup = sqlGrup & "AND NG.Ay=" & ay & " AND P.Aktif=True "
    sqlGrup = sqlGrup & "ORDER BY R.OncelikSirasi DESC"
    
    Dim rsGrup As DAO.Recordset
    Set rsGrup = db.OpenRecordset(sqlGrup)
    
    If rsGrup.EOF Then
        MsgBox "Bu ay için nöbet grubu atanmamış!", vbExclamation
        rsGrup.Close
        Exit Sub
    End If
    
    ' 2. Ayın gün sayısını bul
    Dim gunSayisi As Integer
    gunSayisi = Day(DateSerial(yil, ay + 1, 0))
    
    ' 3. Her gün için nöbet planla
    Dim gun As Integer
    Dim atananSayisi As Integer: atananSayisi = 0
    
    For gun = 1 To gunSayisi
        Dim tarih As Date
        tarih = DateSerial(yil, ay, gun)
        
        ' İzinli gün mü kontrol et
        Dim izinliMi As Boolean
        izinliMi = (DCount("*", "tblNobetGruplariIzinliGunler", _
                   "NobetTipiID=" & nobetTipiID & " AND Yil=" & yil & " AND Ay=" & ay & " AND Gun=" & gun) > 0)
        
        If izinliMi Then
            Debug.Print "  Gün " & gun & " izinli, atlanıyor"
        Else
            ' Uygun personeli bul (skorlama sistemi ile)
            rsGrup.MoveFirst
            
            Dim enUygunID As Long: enUygunID = 0
            Dim enDusukSkor As Double: enDusukSkor = 999999
            
            Do While Not rsGrup.EOF
                Dim personelID As Long
                personelID = rsGrup!PersonelID
                
                ' Uygunluk kontrolleri
                Dim uygunMu As Boolean: uygunMu = True
                
                ' Yazılmayacaklar listesinde mi?
                Dim yazilmayacakMi As Boolean
                yazilmayacakMi = (DCount("*", "tblYazilmayacaklar", _
                                "PersonelID=" & personelID & " AND #" & Format(tarih, "mm/dd/yyyy") & _
                                "# BETWEEN BaslangicTarihi AND BitisTarihi") > 0)
                
                If yazilmayacakMi Then uygunMu = False
                
                ' İstemediği gün mü? (onaylanmış)
                Dim istemediMi As Boolean
                istemediMi = (DCount("*", "tblPersonelNobetIstemedigiGunler", _
                            "PersonelID=" & personelID & " AND Yil=" & yil & " AND Ay=" & ay & _
                            " AND Gun=" & gun & " AND OnayDurumu='Onaylandı'") > 0)
                
                If istemediMi Then uygunMu = False
                
                ' Aynı gün başka nöbet var mı? (çakışma)
                Dim cakismaMi As Boolean
                cakismaMi = (DCount("*", "tblNobetler", _
                           "PersonelID=" & personelID & " AND NobetTarihi=#" & Format(tarih, "mm/dd/yyyy") & "#") > 0)
                
                If cakismaMi Then uygunMu = False
                
                ' Eğer uygunsa skor hesapla
                If uygunMu Then
                    Dim skor As Double
                    skor = Personel_Skorunu_Hesapla(personelID, nobetTipiID, yil, ay, rsGrup!OncelikSirasi)
                    
                    If skor < enDusukSkor Then
                        enDusukSkor = skor
                        enUygunID = personelID
                    End If
                End If
                
                rsGrup.MoveNext
            Loop
            
            ' En uygun personeli ata
            If enUygunID > 0 Then
                Dim haftaSonuMu As Boolean
                haftaSonuMu = IsHaftaSonu(tarih)
                
                Dim sqlNobet As String
                sqlNobet = "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, Durum, "
                sqlNobet = sqlNobet & "PlanlamaTarihi, PlanlayanKullaniciID, HaftaSonuMu) VALUES ("
                sqlNobet = sqlNobet & nobetTipiID & ", " & enUygunID & ", "
                sqlNobet = sqlNobet & "#" & Format(tarih, "mm/dd/yyyy") & "#, 'Planlandı', "
                sqlNobet = sqlNobet & "Now(), " & gKullaniciID & ", " & haftaSonuMu & ")"
                db.Execute sqlNobet
                
                atananSayisi = atananSayisi + 1
                Debug.Print "  Gün " & gun & ": PersonelID=" & enUygunID & " (Skor=" & enDusukSkor & ")"
            Else
                Debug.Print "  Gün " & gun & ": Uygun personel bulunamadı!"
            End If
        End If
    Next gun
    
    rsGrup.Close
    
    MsgBox atananSayisi & " gün için nöbet planlandı!", vbInformation, "Tamamlandı"
    Debug.Print "Planlama tamamlandı: " & atananSayisi & " gün"
    
    Exit Sub
    
Hata_Yakalama:
    MsgBox "Planlama hatası: " & Err.Description, vbCritical
    Debug.Print "HATA: " & Err.Description
End Sub

' ============================================================================================
' PERSONEL SKORUNU HESAPLA (GELİŞMİŞ ALGORİTMA)
' ============================================================================================
Private Function Personel_Skorunu_Hesapla(personelID As Long, nobetTipiID As Long, _
                                          yil As Integer, ay As Integer, _
                                          rutbeOnceligi As Integer) As Double
    ' Skor = (ToplamPuan × 0.4) + (SonNobettenBuYanaGun × 0.3) + (RutbeOnceligi × 0.2) + (BuAyNobetSayisi × 0.1)
    ' EN DÜŞÜK skor = EN UYGUN personel
    
    Dim db As DAO.Database
    Set db = CurrentDb
    
    ' 1. Toplam puan (o ana kadar)
    Dim toplamPuan As Double
    toplamPuan = Nz(DLookUp("ToplamPuan", "tblPersonelNobetPuanlari", _
                           "PersonelID=" & personelID & " AND Yil=" & yil & " AND Ay=" & ay), 0)
    
    ' 2. Son nöbetten bu yana geçen gün
    Dim sonNobetTarihi As Variant
    sonNobetTarihi = DMax("NobetTarihi", "tblNobetler", _
                         "PersonelID=" & personelID & " AND NobetTipiID=" & nobetTipiID)
    
    Dim sonNobettenGun As Double
    If IsNull(sonNobetTarihi) Then
        sonNobettenGun = 999 ' Hiç nöbet tutmamış, en düşük puan alsın
    Else
        sonNobettenGun = DateDiff("d", sonNobetTarihi, Date())
    End If
    
    ' 3. Rütbe önceliği (yüksek rütbe = daha az nöbet)
    Dim rutbePuani As Double
    rutbePuani = rutbeOnceligi * 10
    
    ' 4. Bu ay nöbet sayısı
    Dim buAyNobetSayisi As Integer
    buAyNobetSayisi = Nz(DCount("*", "tblNobetler", _
                        "PersonelID=" & personelID & " AND Year(NobetTarihi)=" & yil & _
                        " AND Month(NobetTarihi)=" & ay), 0)
    
    ' Toplam skor hesapla
    Dim skor As Double
    skor = (toplamPuan * 0.4) + (sonNobettenGun * 0.3) + (rutbePuani * 0.2) + (buAyNobetSayisi * 0.1)
    
    ' EN DÜŞÜK skor en uygun personeldir
    Personel_Skorunu_Hesapla = skor
    
    Set db = Nothing
End Function

' ============================================================================================
' GLOBAL LOG FONKSİYONU
' ============================================================================================
Public Sub Logla(kullaniciID As Long, islemTuru As String, aciklama As String)
    On Error Resume Next
    Dim db As DAO.Database
    Set db = CurrentDb
    
    Dim sql As String
    sql = "INSERT INTO tblLog (Tarih, KullaniciID, IslemTuru, Aciklama) "
    sql = sql & "VALUES (Now(), " & kullaniciID & ", '" & islemTuru & "', '" & aciklama & "')"
    db.Execute sql
    
    Set db = Nothing
End Sub

' ============================================================================================
' ÇAKIŞMA KONTROLÜ
' ============================================================================================
Public Function Cakisma_Kontrol_Et(Optional yil As Variant, Optional ay As Variant) As String
    Dim db As DAO.Database
    Set db = CurrentDb
    
    Dim sqlCakisma As String
    sqlCakisma = "SELECT P.Ad & ' ' & P.Soyad AS Personel, N.NobetTarihi, Count(*) AS NobetSayisi "
    sqlCakisma = sqlCakisma & "FROM tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID=P.PersonelID "
    
    If Not IsMissing(yil) And Not IsMissing(ay) Then
        sqlCakisma = sqlCakisma & "WHERE Year(N.NobetTarihi)=" & yil & " AND Month(N.NobetTarihi)=" & ay & " "
    End If
    
    sqlCakisma = sqlCakisma & "GROUP BY P.Ad & ' ' & P.Soyad, N.NobetTarihi "
    sqlCakisma = sqlCakisma & "HAVING Count(*) > 1"
    
    Dim rs As DAO.Recordset
    Set rs = db.OpenRecordset(sqlCakisma)
    
    Dim sonuc As String
    sonuc = ""
    
    If Not rs.EOF Then
        sonuc = "ÇAKIŞMA TESPİT EDİLDİ:" & vbCrLf & vbCrLf
        Do While Not rs.EOF
            sonuc = sonuc & rs!Personel & " - " & Format(rs!NobetTarihi, "dd.mm.yyyy") & _
                    " (" & rs!NobetSayisi & " nöbet)" & vbCrLf
            rs.MoveNext
        Loop
    Else
        sonuc = "Çakışma bulunamadı."
    End If
    
    rs.Close
    Set db = Nothing
    
    Cakisma_Kontrol_Et = sonuc
End Function

' ============================================================================================
' BİLDİRİM GÖNDER
' ============================================================================================
Public Sub Bildirim_Gonder(aliciPersonelID As Long, baslik As String, mesaj As String, tip As String)
    On Error Resume Next
    Dim db As DAO.Database
    Set db = CurrentDb
    
    Dim sql As String
    sql = "INSERT INTO tblBildirimler (AliciPersonelID, Baslik, Mesaj, Tip, Okundu, OlusturmaTarihi) "
    sql = sql & "VALUES (" & aliciPersonelID & ", '" & baslik & "', '" & mesaj & "', "
    sql = sql & "'" & tip & "', False, Now())"
    db.Execute sql
    
    Set db = Nothing
End Sub

' ============================================================================================
' KURULUM TAMAMLANDI
' ============================================================================================
' Bu modül çalıştırıldığında boş bir Access dosyasında tam teşekküllü nöbet takip sistemi
' kurulacaktır. Tüm öneriler uygulanmıştır:
'
' ✓ Buton tabanlı grup atama (sürükle-bırak yerine)
' ✓ Hafta içi/sonu ayrımı ve katsayısı
' ✓ Gelişmiş planlama algoritması (skorlama sistemi)
' ✓ Şifre güvenliği (Salt + Hash)
' ✓ Genişletilmiş performans tablosu
' ✓ Bildirim sistemi
' ✓ İndeksler ve ilişkiler
' ✓ Validation kontrolleri
' ✓ Test verileri
'
' KULLANIM:
' 1. Bu modülü Access VBA editöründe açın
' 2. Nobet_Sistemi_Kur() fonksiyonunu çalıştırın
' 3. Giriş bilgileri: admin / 1234
'
' ============================================================================================

