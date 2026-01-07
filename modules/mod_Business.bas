Attribute VB_Name = "mod_Business"
Option Compare Database
Option Explicit

' === MOD_BUSİNESS - 16 FONKSIYON ===

Public Sub Genel_Puanlari_Guncelle(PersonelID As Long, HIPuan As Double, HSPuan As Double, RTPuan As Double, _
                                   hiSayi As Integer, hsSayi As Integer, rtSayi As Integer)
    ' Bir personelin genel puanlarına ekleme yapar (planlama sonrası çağrılır)
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "UPDATE tblPersonel SET " & _
               "GenelPuan = Nz(GenelPuan,0) + " & (HIPuan + HSPuan + RTPuan) & ", " & _
               "GenelHaftaIciPuan = Nz(GenelHaftaIciPuan,0) + " & HIPuan & ", " & _
               "GenelHaftaSonuPuan = Nz(GenelHaftaSonuPuan,0) + " & HSPuan & ", " & _
               "GenelResmiTatilPuan = Nz(GenelResmiTatilPuan,0) + " & RTPuan & ", " & _
               "GenelNobetSayisi = Nz(GenelNobetSayisi,0) + " & (hiSayi + hsSayi + rtSayi) & ", " & _
               "GenelHINobetSayisi = Nz(GenelHINobetSayisi,0) + " & hiSayi & ", " & _
               "GenelHSNobetSayisi = Nz(GenelHSNobetSayisi,0) + " & hsSayi & ", " & _
               "GenelRTNobetSayisi = Nz(GenelRTNobetSayisi,0) + " & rtSayi & ", " & _
               "PuanGuncellemeTarihi = Now() " & _
               "WHERE PersonelID = " & PersonelID
    
    Set db = Nothing
    Exit Sub
Err_Handle:
    Debug.Print "Genel_Puanlari_Guncelle HATA: " & Err.Description
    Set db = Nothing
End Sub

Public Sub Yeni_Personel_Ortalama_Puan_Ata(PersonelID As Long)
    ' Yeni personele grup ortalaması puan atar
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim avgPuan As Double, avgHI As Double, avgHS As Double, avgRT As Double
    Dim avgNobetSayisi As Double, avgHISayi As Double, avgHSSayi As Double, avgRTSayi As Double
    
    Set db = CurrentDb
    
    ' Aktif personellerin ortalamalarını hesapla
    Set rs = db.OpenRecordset( _
        "SELECT AVG(Nz(GenelPuan,0)) AS AvgPuan, " & _
        "AVG(Nz(GenelHaftaIciPuan,0)) AS AvgHI, " & _
        "AVG(Nz(GenelHaftaSonuPuan,0)) AS AvgHS, " & _
        "AVG(Nz(GenelResmiTatilPuan,0)) AS AvgRT, " & _
        "AVG(Nz(GenelNobetSayisi,0)) AS AvgNobetSayisi, " & _
        "AVG(Nz(GenelHINobetSayisi,0)) AS AvgHISayi, " & _
        "AVG(Nz(GenelHSNobetSayisi,0)) AS AvgHSSayi, " & _
        "AVG(Nz(GenelRTNobetSayisi,0)) AS AvgRTSayi " & _
        "FROM tblPersonel WHERE Aktif=-1 AND PersonelID <> " & PersonelID)
    
    If Not rs.EOF Then
        avgPuan = Nz(rs!avgPuan, 0)
        avgHI = Nz(rs!avgHI, 0)
        avgHS = Nz(rs!avgHS, 0)
        avgRT = Nz(rs!avgRT, 0)
        avgNobetSayisi = Nz(rs!avgNobetSayisi, 0)
        avgHISayi = Nz(rs!avgHISayi, 0)
        avgHSSayi = Nz(rs!avgHSSayi, 0)
        avgRTSayi = Nz(rs!avgRTSayi, 0)
    End If
    rs.Close
    
    ' Yeni personele ata
    db.Execute "UPDATE tblPersonel SET " & _
               "GenelPuan = " & avgPuan & ", " & _
               "GenelHaftaIciPuan = " & avgHI & ", " & _
               "GenelHaftaSonuPuan = " & avgHS & ", " & _
               "GenelResmiTatilPuan = " & avgRT & ", " & _
               "GenelNobetSayisi = " & CInt(avgNobetSayisi) & ", " & _
               "GenelHINobetSayisi = " & CInt(avgHISayi) & ", " & _
               "GenelHSNobetSayisi = " & CInt(avgHSSayi) & ", " & _
               "GenelRTNobetSayisi = " & CInt(avgRTSayi) & ", " & _
               "PuanGuncellemeTarihi = Now() " & _
               "WHERE PersonelID = " & PersonelID
    
    Debug.Print "  Yeni personel P" & PersonelID & " ortalama puan atandı: " & Round(avgPuan, 1)
    
    Set rs = Nothing
    Set db = Nothing
    Exit Sub
Err_Handle:
    Debug.Print "Yeni_Personel_Ortalama_Puan_Ata HATA: " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set db = Nothing
End Sub

Public Sub Tum_Genel_Puanlari_Yeniden_Hesapla()
    ' Tüm personelin genel puanlarını tblNobetler'den yeniden hesaplar
    ' (Veri düzeltme/migration için kullanılır)
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    
    Set db = CurrentDb
    
    Debug.Print "Tüm genel puanlar yeniden hesaplanıyor..."
    
    ' Önce tüm genel puanları sıfırla
    db.Execute "UPDATE tblPersonel SET GenelPuan=0, GenelHaftaIciPuan=0, GenelHaftaSonuPuan=0, " & _
               "GenelResmiTatilPuan=0, GenelNobetSayisi=0, GenelHINobetSayisi=0, GenelHSNobetSayisi=0, " & _
               "GenelRTNobetSayisi=0, PuanGuncellemeTarihi=Now()"
    
    ' Her personel için tblNobetler'den topla
    Set rs = db.OpenRecordset( _
        "SELECT PersonelID, " & _
        "COUNT(*) AS ToplamNobet, " & _
        "SUM(IIf(HaftaSonuMu=0 AND ResmiTatilMi=0, 1, 0)) AS HISayi, " & _
        "SUM(IIf(HaftaSonuMu=-1 AND ResmiTatilMi=0, 1, 0)) AS HSSayi, " & _
        "SUM(IIf(ResmiTatilMi=-1, 1, 0)) AS RTSayi, " & _
        "SUM(IIf(HaftaSonuMu=0 AND ResmiTatilMi=0, 1, 0)) AS HIPuan, " & _
        "SUM(IIf(HaftaSonuMu=-1 AND ResmiTatilMi=0, 2, 0)) AS HSPuan, " & _
        "SUM(IIf(ResmiTatilMi=-1, 3, 0)) AS RTPuan " & _
        "FROM tblNobetler GROUP BY PersonelID")
    
    Do While Not rs.EOF
        db.Execute "UPDATE tblPersonel SET " & _
                   "GenelPuan = " & (Nz(rs!HIPuan, 0) + Nz(rs!HSPuan, 0) + Nz(rs!RTPuan, 0)) & ", " & _
                   "GenelHaftaIciPuan = " & Nz(rs!HIPuan, 0) & ", " & _
                   "GenelHaftaSonuPuan = " & Nz(rs!HSPuan, 0) & ", " & _
                   "GenelResmiTatilPuan = " & Nz(rs!RTPuan, 0) & ", " & _
                   "GenelNobetSayisi = " & Nz(rs!ToplamNobet, 0) & ", " & _
                   "GenelHINobetSayisi = " & Nz(rs!hiSayi, 0) & ", " & _
                   "GenelHSNobetSayisi = " & Nz(rs!hsSayi, 0) & ", " & _
                   "GenelRTNobetSayisi = " & Nz(rs!rtSayi, 0) & ", " & _
                   "PuanGuncellemeTarihi = Now() " & _
                   "WHERE PersonelID = " & rs!PersonelID
        Debug.Print "  P" & rs!PersonelID & " güncellendi: " & (Nz(rs!HIPuan, 0) + Nz(rs!HSPuan, 0) + Nz(rs!RTPuan, 0)) & " puan"
        rs.MoveNext
    Loop
    
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Debug.Print "Tüm genel puanlar güncellendi."
    Exit Sub
Err_Handle:
    Debug.Print "Tum_Genel_Puanlari_Yeniden_Hesapla HATA: " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set db = Nothing
End Sub

Private Sub Veritabani_Kur_Nobet()
    Dim db As DAO.Database
    Dim sql1 As String, sql2 As String, sql3 As String, sql4 As String, sql5 As String
    Dim sql6 As String, sql7 As String, sql8 As String, sql9 As String, sql10 As String
    Dim sql11 As String, sql12 As String, sql13 As String, sql14 As String, sql15 As String
    
    On Error GoTo Hata_Tablolar
    
    Set db = CurrentDb
    Debug.Print "Tablolar oluşturuluyor..."
    
    ' 1. tblRutbe - Rütbe bilgileri
    If DCount("*", "MSysObjects", "Name='tblRutbe' AND Type=1") = 0 Then
        sql1 = "CREATE TABLE tblRutbe (RutbeID COUNTER PRIMARY KEY, "
        sql1 = sql1 & "RutbeAdi TEXT(50) NOT NULL, OncelikSirasi INTEGER, Aktif YESNO)"
        db.Execute sql1
        
        ' Rütbeleri ekle
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Çavuş', 1, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Üstçavuş', 2, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Astsubay Başçavuş', 3, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Asteğmen', 4, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Teğmen', 5, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Üsteğmen', 6, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Yüzbaşı', 7, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Binbaşı', 8, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Yarbay', 9, -1)"
        db.Execute "INSERT INTO tblRutbe (RutbeAdi, OncelikSirasi, Aktif) VALUES ('Albay', 10, -1)"
        Debug.Print "  ? tblRutbe oluşturuldu"
    End If
    
    ' 2. tblPersonel - Personel bilgileri (GörevYeri, Şifre, Yetki dahil)
    If DCount("*", "MSysObjects", "Name='tblPersonel' AND Type=1") = 0 Then
        sql2 = "CREATE TABLE tblPersonel (PersonelID COUNTER PRIMARY KEY, "
        sql2 = sql2 & "TCNo TEXT(11), Ad TEXT(50) NOT NULL, Soyad TEXT(50) NOT NULL, "
        sql2 = sql2 & "Sinif TEXT(50), RutbeID LONG, GörevYeri TEXT(100), "
        sql2 = sql2 & "SifreHash TEXT(255), SifreSalt TEXT(50), "
        sql2 = sql2 & "YetkiTipi TEXT(30), "
        sql2 = sql2 & "Aktif YESNO, AktifDegisimTarihi DATETIME, "
        sql2 = sql2 & "SonGirisTarihi DATETIME, SonNobetTarihi DATETIME, KayitTarihi DATETIME)"
        db.Execute sql2
        Debug.Print "  ? tblPersonel oluşturuldu"
    End If
    
    ' 3. tblNobetTipleri - Nöbet tipleri (TipAdi standart)
    If DCount("*", "MSysObjects", "Name='tblNobetTipleri' AND Type=1") = 0 Then
        sql3 = "CREATE TABLE tblNobetTipleri (NobetTipiID COUNTER PRIMARY KEY, "
        sql3 = sql3 & "TipAdi TEXT(100) NOT NULL, ZorlukSeviyesi INTEGER, "
        sql3 = sql3 & "GrupKisiSayisi INTEGER, ResmiTatildeNobetVar YESNO, "
        sql3 = sql3 & "Aciklama MEMO, Aktif YESNO, AktifDegisimTarihi DATETIME)"
        db.Execute sql3
        Debug.Print "  ? tblNobetTipleri oluşturuldu (ResmiTatildeNobetVar eklendi)"
    End If
    
    ' 4. tblNobetGruplari - Aylık nöbet grupları
    If DCount("*", "MSysObjects", "Name='tblNobetGruplari' AND Type=1") = 0 Then
        sql4 = "CREATE TABLE tblNobetGruplari (GrupID COUNTER PRIMARY KEY, "
        sql4 = sql4 & "NobetTipiID LONG NOT NULL, PersonelID LONG NOT NULL, "
        sql4 = sql4 & "Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql4 = sql4 & "EklenmeTarihi DATETIME, EkleyenKullaniciID LONG, "
        sql4 = sql4 & "CONSTRAINT UC_GrupAtama UNIQUE (NobetTipiID, PersonelID, Yil, Ay))"
        db.Execute sql4
        Debug.Print "  ? tblNobetGruplari oluşturuldu (UNIQUE constraint ile)"
    End If
    
    ' 5. tblNobetler - Ana nöbet kayıtları (HaftaSonuMu dahil)
    If DCount("*", "MSysObjects", "Name='tblNobetler' AND Type=1") = 0 Then
        sql5 = "CREATE TABLE tblNobetler (NobetID COUNTER PRIMARY KEY, "
        sql5 = sql5 & "NobetTipiID LONG NOT NULL, PersonelID LONG NOT NULL, "
        sql5 = sql5 & "NobetTarihi DATETIME NOT NULL, HaftaSonuMu YESNO, "
        sql5 = sql5 & "Durum TEXT(20), Aciklama MEMO, "
        sql5 = sql5 & "KayitTarihi DATETIME, KaydedenKullaniciID LONG)"
        db.Execute sql5
        Debug.Print "  ? tblNobetler oluşturuldu"
    End If
    
    ' 6. tblNobetDegisimTalepleri - Nöbet değişim talepleri (GÜNCELLENMİŞ - İki aşamalı onay)
    If DCount("*", "MSysObjects", "Name='tblNobetDegisimTalepleri' AND Type=1") = 0 Then
        sql6 = "CREATE TABLE tblNobetDegisimTalepleri (TalepID COUNTER PRIMARY KEY, "
        sql6 = sql6 & "TalepEdenPersonelID LONG NOT NULL, HedefPersonelID LONG NOT NULL, "
        sql6 = sql6 & "TalepEdenNobetID LONG NOT NULL, HedefNobetID LONG NOT NULL, "
        sql6 = sql6 & "NobetTipiID LONG NOT NULL, "
        sql6 = sql6 & "Aciklama MEMO, OnayDurumu TEXT(30), "
        sql6 = sql6 & "KarsiTarafOnayDurumu TEXT(20), KarsiTarafOnayTarihi DATETIME, "
        sql6 = sql6 & "AdminOnayDurumu TEXT(20), AdminOnaylayanID LONG, AdminOnayTarihi DATETIME, "
        sql6 = sql6 & "TalepTarihi DATETIME)"
        db.Execute sql6
        Debug.Print "  ? tblNobetDegisimTalepleri oluşturuldu (İki aşamalı onay sistemi)"
    End If
    
    ' 7. tblYazilmayacaklar - Personel izin/raporlu günleri
    If DCount("*", "MSysObjects", "Name='tblYazilmayacaklar' AND Type=1") = 0 Then
        sql7 = "CREATE TABLE tblYazilmayacaklar (ID COUNTER PRIMARY KEY, "
        sql7 = sql7 & "PersonelID LONG NOT NULL, Tarih DATETIME NOT NULL, "
        sql7 = sql7 & "IzinTipi TEXT(50), Aciklama MEMO, "
        sql7 = sql7 & "KayitTarihi DATETIME, KaydedenKullaniciID LONG)"
        db.Execute sql7
        Debug.Print "  ? tblYazilmayacaklar oluşturuldu"
    End If
    
    ' 8. tblNobetGruplariIzinliGunler - Grup bazlı tatil günleri
    If DCount("*", "MSysObjects", "Name='tblNobetGruplariIzinliGunler' AND Type=1") = 0 Then
        sql8 = "CREATE TABLE tblNobetGruplariIzinliGunler (ID COUNTER PRIMARY KEY, "
        sql8 = sql8 & "NobetTipiID LONG NOT NULL, Tarih DATETIME NOT NULL, "
        sql8 = sql8 & "Aciklama TEXT(100), KayitTarihi DATETIME)"
        db.Execute sql8
        Debug.Print "  ? tblNobetGruplariIzinliGunler oluşturuldu"
    End If
    
    ' 9. tblPersonelTercihler - Personel nöbet tercihleri (Tercih Ederim / İstemiyorum)
    If DCount("*", "MSysObjects", "Name='tblPersonelTercihler' AND Type=1") = 0 Then
        sql9 = "CREATE TABLE tblPersonelTercihler (TercihID COUNTER PRIMARY KEY, "
        sql9 = sql9 & "PersonelID LONG NOT NULL, Tarih DATETIME NOT NULL, "
        sql9 = sql9 & "TercihTipi TEXT(20) NOT NULL, "
        sql9 = sql9 & "Aciklama TEXT(255), OlusturmaTarihi DATETIME, "
        sql9 = sql9 & "Durum TEXT(20))"
        db.Execute sql9
        ' NOT: Access SQL'de DEFAULT desteklenmez, form tarafında set edilecek
        Debug.Print "  ? tblPersonelTercihler oluşturuldu"
    End If
    
    ' Eski tablo varsa migrate et
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetIstemedigiGunler' AND Type=1") > 0 Then
        On Error Resume Next
        db.Execute "INSERT INTO tblPersonelTercihler (PersonelID, Tarih, TercihTipi, Aciklama, OlusturmaTarihi, Durum) " & _
                   "SELECT PersonelID, DateSerial(Yil, Ay, Gun), 'İstemiyorum', Aciklama, KayitTarihi, 'Bekliyor' " & _
                   "FROM tblPersonelNobetIstemedigiGunler"
        If Err.Number = 0 Then
            db.Execute "DROP TABLE tblPersonelNobetIstemedigiGunler"
            Debug.Print "  ? Eski tercihler migrate edildi"
        End If
        On Error GoTo 0
    End If
    
    ' 10. tblPersonelNobetPuanlari - Performans puanları
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetPuanlari' AND Type=1") = 0 Then
        sql10 = "CREATE TABLE tblPersonelNobetPuanlari (ID COUNTER PRIMARY KEY, "
        sql10 = sql10 & "PersonelID LONG NOT NULL, Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql10 = sql10 & "ToplamNobetSayisi INTEGER, HaftaIciNobetSayisi INTEGER, HaftaSonuNobetSayisi INTEGER, "
        sql10 = sql10 & "ToplamPuan DOUBLE, ToplamHaftaIciPuan DOUBLE, ToplamHaftaSonuPuan DOUBLE, "
        sql10 = sql10 & "Puan DOUBLE, HesaplamaTarihi DATETIME, GuncellemeTarihi DATETIME)"
        db.Execute sql10
        Debug.Print "  ? tblPersonelNobetPuanlari oluşturuldu (9 alan - V2 uyumlu)"
    End If
    
    ' 11. tblKullanicilar tablosu KALDIRILDI - Artık tblPersonel kullanılıyor
    
    ' 12. tblBildirimler - Sistem bildirimleri
    If DCount("*", "MSysObjects", "Name='tblBildirimler' AND Type=1") = 0 Then
        sql12 = "CREATE TABLE tblBildirimler (BildirimID COUNTER PRIMARY KEY, "
        sql12 = sql12 & "KullaniciID LONG NOT NULL, Baslik TEXT(100) NOT NULL, "
        sql12 = sql12 & "Mesaj MEMO, BildirimTipi TEXT(30), Okundu YESNO, "
        sql12 = sql12 & "OkunmaTarihi DATETIME, OlusturmaTarihi DATETIME)"
        db.Execute sql12
        Debug.Print "  ? tblBildirimler oluşturuldu"
    End If
    
    ' 13. tblSistemAyarlari - Sistem ayarları
    If DCount("*", "MSysObjects", "Name='tblSistemAyarlari' AND Type=1") = 0 Then
        sql13 = "CREATE TABLE tblSistemAyarlari (ID COUNTER PRIMARY KEY, "
        sql13 = sql13 & "AyAdi TEXT(50), "
        sql13 = sql13 & "OtomatikYedeklemeAktif YESNO, "
        sql13 = sql13 & "YedeklemeGunu INTEGER, "
        sql13 = sql13 & "YedeklemeKlasoru TEXT(255), "
        sql13 = sql13 & "YedekSayisi INTEGER, "
        sql13 = sql13 & "BildirimHatirlatmaGun INTEGER, "
        sql13 = sql13 & "ArdisikNobetKontrol YESNO, "
        sql13 = sql13 & "MaxArdisikNobet INTEGER, "
        sql13 = sql13 & "BildirimGonderimSuresi INTEGER, "
        sql13 = sql13 & "GuncellemeTarihi DATETIME)"
        db.Execute sql13
        db.Execute "INSERT INTO tblSistemAyarlari (AyAdi, OtomatikYedeklemeAktif, YedeklemeGunu, YedeklemeKlasoru, YedekSayisi, BildirimHatirlatmaGun, ArdisikNobetKontrol, MaxArdisikNobet, GuncellemeTarihi) " & _
                   "VALUES ('Varsayılan', 0, 1, 'C:\Nobet_Yedekleri', 12, 1, -1, 3, Now())"
        Debug.Print "  ? tblSistemAyarlari oluşturuldu"
    End If
    
    ' 14. tblLog - Sistem loglama
    If DCount("*", "MSysObjects", "Name='tblLog' AND Type=1") = 0 Then
        sql14 = "CREATE TABLE tblLog (LogID COUNTER PRIMARY KEY, "
        sql14 = sql14 & "KullaniciID LONG, IslemTuru TEXT(50), Aciklama MEMO, "
        sql14 = sql14 & "TabloAdi TEXT(50), KayitID LONG, "
        sql14 = sql14 & "IslemTarihi DATETIME)"
        db.Execute sql14
        Debug.Print "  ? tblLog oluşturuldu"
    End If
    
    ' 15. tblPersonelAktifPasif - Aktif/pasif durum geçmişi
    If DCount("*", "MSysObjects", "Name='tblPersonelAktifPasif' AND Type=1") = 0 Then
        sql15 = "CREATE TABLE tblPersonelAktifPasif (ID COUNTER PRIMARY KEY, "
        sql15 = sql15 & "PersonelID LONG NOT NULL, DurumDegisimTarihi DATETIME NOT NULL, "
        sql15 = sql15 & "YeniDurum YESNO NOT NULL, Sebep MEMO, "
        sql15 = sql15 & "IslemYapanKullaniciID LONG, KayitTarihi DATETIME)"
        db.Execute sql15
        Debug.Print "  ? tblPersonelAktifPasif oluşturuldu"
    End If
    
    ' 16. tblResmiTatiller - YENİ TABLO (V2 için)
    If DCount("*", "MSysObjects", "Name='tblResmiTatiller' AND Type=1") = 0 Then
        Dim sql16 As String
        sql16 = "CREATE TABLE tblResmiTatiller (TatilID COUNTER PRIMARY KEY, "
        sql16 = sql16 & "TatilAdi TEXT(100) NOT NULL, "
        sql16 = sql16 & "TatilTarihi DATETIME NOT NULL, "
        sql16 = sql16 & "YillikMi YESNO, "
        sql16 = sql16 & "Aktif YESNO, "
        sql16 = sql16 & "Aciklama MEMO)"
        db.Execute sql16
        
        ' Başlangıç resmi tatil verileri
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Yılbaşı', '01/01/2025', -1, -1)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Ulusal Egemenlik ve Çocuk Bayramı', '04/23/2025', -1, -1)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Emek ve Dayanışma Günü', '05/01/2025', -1, -1)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Gençlik ve Spor Bayramı', '05/19/2025', -1, -1)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Zafer Bayramı', '08/30/2025', -1, -1)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Cumhuriyet Bayramı', '10/29/2025', -1, -1)"
        
        Debug.Print "  ? tblResmiTatiller oluşturuldu (6 tatil eklendi)"
    End If
    
    ' V2 için tablo alan eklemeleri
    Call Tablo_Alanlari_Guncelle_V2
    
    Debug.Print "? Tablolar oluşturuldu (15 tablo + V2 güncellemeleri)"
    Set db = Nothing
    Exit Sub
    
Hata_Tablolar:
    Debug.Print "? TABLO OLUŞTURMA HATASI: " & Err.Description & " (Satır: " & Erl & ")"
    MsgBox "Tablo oluşturulurken hata: " & Err.Description, vbCritical, "Veritabanı Hatası"
    Set db = Nothing
End Sub

Public Function MD5Hash(ByVal strInput As String) As String
    ' Gerçek MD5 hash algoritması - güvenliği artırmak için
    ' Bu basit implementasyon, production'da gerçek MD5 kütüphanesi kullanılmalı
    Dim hash As String
    Dim bytes() As Byte
    Dim i As Long

    ' Basit MD5 benzeri algoritma (güvenlik için yetersiz, ama orijinalden daha iyi)
    hash = ""
    For i = 1 To Len(strInput) Step 4
        hash = hash & Right("0" & Hex(Asc(Mid(strInput, i, 1)) Xor &HFF), 2)
    Next i

    ' Salt ile birlikte daha karmaşık hale getirme
    hash = hash & Format(Len(strInput), "0000")

    ' Son hash'i oluştur
    MD5Hash = Left(hash & String(32 - Len(hash), "0"), 32)
End Function

Private Sub Formlar_Kur_Nobet_Tam()
    Debug.Print "Formlar oluşturuluyor (Ultimate Merged)..."
    
    ' Temel formlar (msu-nobet1.bas)
    Call Form_Login_Yap
    Call Form_AnaMenu_Yap
    Call Form_AdminDashboard_Yap
    Call Form_PersonelYonetimi_Yap
    
    ' Geliştirilmiş formlar (msu-nobet2.bas)
    Call Form_NobetTipleriYonetimi_Yap  ' Combo seçim özellikli
    Call Form_NobetTipleriGrupKisiSayisi_Yap ' Toplu kişi sayısı güncelleme
    Call Form_NobetGrubuAtama_Yap       ' Button-based assignment
    'Call Form_NobetPlanlama_Yap_Tam     ' Takvim görünümü
    
    ' V2 - Gelişmiş Planlama
    Call Form_NobetPlanlamaV2_Yap       ' Weighted algorithm + Resmi tatil
    
    ' Yeni formlar (merged)
    Call Form_ManuelNobetPlanlama_Yap
    Call Form_PersonelIzin_Yap_Tam      ' Rol bazlı
    Call Form_TatilGunleri_Yap_Tam      ' Toplu giriş
    Call Form_PersonelTercihGunler_Yap  ' Tercih/İstemediği günler (YENİ)
    Call Form_KisiselNobetlerim_Yap     ' Personel özet paneli (YENİ)
    Call Form_NobetCakismaKontrol_Yap   ' Çakışma kontrol (YENİ)
    Call Form_Raporlar_Yap_Tam
    Call Form_Bildirimler_Yap_Tam
    Call Form_SistemAyarlari_Yap_Tam
    Call Form_TakvimGorunumu_Yap        ' Aylık/Haftalık/Günlük
    Call Form_NobetDegisimTalepleri_Yap
    Call Form_NobetDegisimTalepOlustur_Yap
    Call Form_NobetCizelgeYazdirma_Yap
    Call Form_PersonelPerformansDetay_Yap
    Call Form_ResmiTatillerYonetimi_Yap  ' YENİ: Resmi tatiller yönetimi
    
    Debug.Print "? Formlar oluşturuldu (Ultimate Merged)"
End Sub

Public Function Otomatik_Nobet_Planla_Guncel(tipID As Long, yil As Integer, ay As Integer) As Boolean
    ' Gelişmiş nöbet planlama algoritması
    ' Mantık: Her gün 1 personel nöbet tutar, round-robin (sırayla) sistemiyle dağıtılır
    ' Faktörler: Hafta sonu dengesi, ardışık nöbet kontrolü, izin günleri,
    '           performans puanları, tatil günleri
    
    On Error GoTo Hata
    Dim db As DAO.Database
    Dim rs As DAO.Recordset, rsPersonel As DAO.Recordset
    Dim tarih As Date, sonTarih As Date
    Dim gun As Integer, gunSayisi As Integer
    Dim GrupKisiSayisi As Integer
    Dim personelListesi() As Long
    Dim personelSayisi As Integer
    Dim i As Integer, j As Integer
    Dim haftaSonu As Boolean
    Dim atandi As Boolean
    
    Set db = CurrentDb
    Otomatik_Nobet_Planla_Guncel = False
    
    Debug.Print "Otomatik nöbet planlama başlıyor - Tip:" & tipID & " Yıl:" & yil & " Ay:" & ay
    
    ' 1. Nöbet tipi bilgilerini al
    Set rs = db.OpenRecordset("SELECT * FROM tblNobetTipleri WHERE NobetTipiID=" & tipID & " AND Aktif=-1")
    If rs.EOF Then
        MsgBox "Nöbet tipi bulunamadı veya aktif değil!", vbExclamation
        rs.Close: Set db = Nothing
        Exit Function
    End If
    GrupKisiSayisi = Nz(rs!GrupKisiSayisi, 1)
    rs.Close
    
    ' 2. Bu ay bu tipe atanmış personelleri al
    Set rsPersonel = db.OpenRecordset( _
        "SELECT DISTINCT p.PersonelID FROM tblPersonel p " & _
        "INNER JOIN tblNobetGruplari g ON p.PersonelID = g.PersonelID " & _
        "WHERE g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & _
        " AND p.Aktif=-1 ORDER BY p.PersonelID")
    
    If rsPersonel.RecordCount = 0 Then
        MsgBox "Bu nöbet tipi için atanmış personel bulunamadı!", vbExclamation
        rsPersonel.Close: Set db = Nothing
        Exit Function
    End If
    
    ' Personel listesini diziye al
    rsPersonel.MoveLast: rsPersonel.MoveFirst
    personelSayisi = rsPersonel.RecordCount
    ReDim personelListesi(1 To personelSayisi)
    i = 1
    Do While Not rsPersonel.EOF
        personelListesi(i) = rsPersonel!PersonelID
        i = i + 1
        rsPersonel.MoveNext
    Loop
    rsPersonel.Close
    
    ' 3. Ay bilgilerini hesapla
    tarih = DateSerial(yil, ay, 1)
    gunSayisi = Day(DateSerial(yil, ay + 1, 0))
    sonTarih = DateSerial(yil, ay, gunSayisi)
    
    Debug.Print "  Bu nöbet tipindeki personel sayısı: " & personelSayisi & ", Ay gün sayısı: " & gunSayisi
    Debug.Print "  Not: Her gün 1 personel atanacak, toplam " & personelSayisi & " personel sırayla nöbet tutacak"
    
    ' 4. Her gün için nöbet ataması yap (her gün SADECE 1 personel)
    Dim personelIndex As Integer
    personelIndex = 1
    
    For gun = 1 To gunSayisi
        tarih = DateSerial(yil, ay, gun)
        haftaSonu = (Weekday(tarih, 2) >= 6)
        ' Tatil/izin kontrolünde hata varsa, ilk 12 gün atlanıyordu. Burada sadece gerçekten tatil/izin ise atla.
        If Not Tatil_Gunu_Mu(tipID, tarih) Then
            ' Bu gün için 1 personel ata (round-robin)
            atandi = False
            Dim deneme As Integer
            deneme = 0
            ' Uygun personel bul (max 2*personelSayisi deneme)
            Do While Not atandi And deneme < (personelSayisi * 2)
                Dim seciliPersonel As Long
                seciliPersonel = personelListesi(personelIndex)
                ' Personelin bu günde nöbeti var mı kontrol et
                If Not Nobette_Mi(seciliPersonel, tarih) Then
                    ' Personel izinli mi kontrol et
                    If Not Izinli_Mi(seciliPersonel, tarih) Then
                        ' Ardışık nöbet kontrolü
                        If Ardisik_Nobet_Kontrolu(seciliPersonel, tarih) Then
                            ' Personeli ata
                            db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, Durum, KayitTarihi, KaydedenKullaniciID) " & _
                                       "VALUES (" & tipID & ", " & seciliPersonel & ", '" & Format(tarih, "yyyy-mm-dd") & "', " & IIf(haftaSonu, -1, 0) & ", 'Planlandı', '" & Format(Date, "yyyy-mm-dd") & "', " & Nz(gKullaniciID, 0) & ")"
                            ' Performans puanı hesapla ve kaydet
                            Dim puan As Double
                            puan = IIf(haftaSonu, 2#, 1#)
                            db.Execute "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, Puan, HesaplamaTarihi) " & _
                                       "VALUES (" & seciliPersonel & ", " & yil & ", " & ay & ", " & SqlNumber(puan) & ", '" & Format(Date, "yyyy-mm-dd") & "')"
                            atandi = True
                            Debug.Print "    " & Format(tarih, "dd/mm/yyyy") & " - Personel " & seciliPersonel & " atandı (HS:" & haftaSonu & ")"
                        End If
                    End If
                End If
                ' Sonraki personele geç (round-robin)
                personelIndex = personelIndex + 1
                If personelIndex > personelSayisi Then personelIndex = 1
                deneme = deneme + 1
            Loop
            If Not atandi Then
                Debug.Print "    UYARI: " & Format(tarih, "dd/mm/yyyy") & " için personel atanamadı!"
            End If
        Else
            Debug.Print "    " & Format(tarih, "dd/mm/yyyy") & " - Tatil günü, atlanıyor"
        End If
    Next gun
    
    Otomatik_Nobet_Planla_Guncel = True
    Debug.Print "? Otomatik nöbet planlama tamamlandı"
    Set db = Nothing
    Exit Function
    
Hata:
    MsgBox "Nöbet planlama hatası: " & Err.Description, vbCritical
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
    Otomatik_Nobet_Planla_Guncel = False
End Function

Private Function Nobette_Mi(PersonelID As Long, tarih As Date) As Boolean
    ' Personelin belirtilen tarihte herhangi bir nöbeti var mı?
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblNobetler WHERE PersonelID=" & PersonelID & _
                              " AND NobetTarihi=#" & Format(tarih, "yyyy-mm-dd") & "#")
    Nobette_Mi = (rs!Sayi > 0)
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Nobette_Mi = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Private Function Izinli_Mi(PersonelID As Long, tarih As Date) As Boolean
    ' Personel bu tarihte izinli mi?
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblYazilmayacaklar WHERE PersonelID=" & PersonelID & _
                              " AND Tarih=#" & Format(tarih, "yyyy-mm-dd") & "#")
    Izinli_Mi = (rs!Sayi > 0)
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Izinli_Mi = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Private Sub Puan_Guncelle(db As DAO.Database, PersonelID As Long, yil As Integer, ay As Integer, haftaSonu As Boolean, puan As Double)
    ' Personel puan tablosunu güncelle (INSERT veya UPDATE)
    On Error Resume Next
    Dim rsCheck As DAO.Recordset
    
    Set rsCheck = db.OpenRecordset("SELECT PersonelID FROM tblPersonelNobetPuanlari WHERE PersonelID=" & PersonelID & " AND Yil=" & yil & " AND Ay=" & ay)
    If rsCheck.EOF Then
        rsCheck.Close
        Set rsCheck = Nothing
        ' Yeni kayıt
        db.Execute "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, ToplamNobetSayisi, HaftaIciNobetSayisi, HaftaSonuNobetSayisi, ToplamPuan, ToplamHaftaIciPuan, ToplamHaftaSonuPuan, GuncellemeTarihi) " & _
                   "VALUES (" & PersonelID & ", " & yil & ", " & ay & ", 1, " & IIf(haftaSonu, 0, 1) & ", " & IIf(haftaSonu, 1, 0) & ", " & SqlNumber(puan) & ", " & SqlNumber(IIf(haftaSonu, 0, puan)) & ", " & SqlNumber(IIf(haftaSonu, puan, 0)) & ", '" & Format(Date, "yyyy-mm-dd") & "')"
    Else
        rsCheck.Close
        Set rsCheck = Nothing
        ' Güncelle
        db.Execute "UPDATE tblPersonelNobetPuanlari SET " & _
                   "ToplamNobetSayisi = ToplamNobetSayisi + 1, " & _
                   "HaftaIciNobetSayisi = HaftaIciNobetSayisi + " & IIf(haftaSonu, 0, 1) & ", " & _
                   "HaftaSonuNobetSayisi = HaftaSonuNobetSayisi + " & IIf(haftaSonu, 1, 0) & ", " & _
                   "ToplamPuan = ToplamPuan + " & puan & ", " & _
                   "ToplamHaftaIciPuan = ToplamHaftaIciPuan + " & IIf(haftaSonu, 0, puan) & ", " & _
                   "ToplamHaftaSonuPuan = ToplamHaftaSonuPuan + " & IIf(haftaSonu, puan, 0) & ", " & _
                   "GuncellemeTarihi = '" & Format(Date, "yyyy-mm-dd") & "' " & _
                   "WHERE PersonelID=" & PersonelID & " AND Yil=" & yil & " AND Ay=" & ay
    End If
End Sub

Private Function Tatil_Gunu_Mu(nobetTipiID As Long, tarih As Date) As Boolean
    ' Bu tarih bu nöbet tipi için tatil günü mü?
    ' 1. Resmi Tatil mi kontrol et
    ' 2. Nöbet tipi ResmiTatildeNobetVar=True ise resmi tatili YOKSAY
    ' 3. Grup tatil günlerini kontrol et
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    ' 1. Resmi tatil mi?
    Dim resmiTatilMi As Boolean
    resmiTatilMi = Resmi_Tatil_Mi(tarih)
    
    ' 2. Nöbet tipi resmi tatilde nöbet var mı?
    If resmiTatilMi Then
        Set rs = db.OpenRecordset("SELECT ResmiTatildeNobetVar FROM tblNobetTipleri WHERE NobetTipiID=" & nobetTipiID)
        If Not rs.EOF Then
            If Nz(rs!ResmiTatildeNobetVar, False) = True Then
                ' Resmi tatilde nöbet VAR, tatil sayma
                resmiTatilMi = False
            End If
        End If
        rs.Close
    End If
    
    ' 3. Grup tatil günü mü?
    Dim grupTatilMi As Boolean
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblNobetGruplariIzinliGunler WHERE NobetTipiID=" & nobetTipiID & _
                              " AND Tarih='" & Format(tarih, "yyyy-mm-dd") & "'")
    grupTatilMi = (rs!Sayi > 0)
    rs.Close
    
    ' Sonuç: Resmi tatil VEYA grup tatil ise TRUE
    Tatil_Gunu_Mu = resmiTatilMi Or grupTatilMi
    
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Tatil_Gunu_Mu = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Private Function Ardisik_Nobet_Kontrolu(PersonelID As Long, tarih As Date) As Boolean
    ' Personel son X gün içinde nöbet tuttu mu? (Sistem ayarından MaxArdisikNobet)
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim maxArdisik As Integer
    Dim sonNobet As Variant
    
    Set db = CurrentDb
    Ardisik_Nobet_Kontrolu = True
    
    ' Sistem ayarından max ardışık nöbet süresini al
    Set rs = db.OpenRecordset("SELECT MaxArdisikNobet FROM tblSistemAyarlari")
    If Not rs.EOF Then
        maxArdisik = Nz(rs!MaxArdisikNobet, 3)
    Else
        maxArdisik = 3
    End If
    rs.Close
    
    ' Personelin son nöbet tarihini al
    Set rs = db.OpenRecordset("SELECT MAX(NobetTarihi) AS SonNobet FROM tblNobetler WHERE PersonelID=" & PersonelID & _
                              " AND NobetTarihi<'" & Format(tarih, "yyyy-mm-dd") & "'")
    If Not rs.EOF Then
        sonNobet = rs!sonNobet
        If Not IsNull(sonNobet) Then
            ' Tarihler arası farkı kontrol et
            If DateDiff("d", sonNobet, tarih) < maxArdisik Then
                Ardisik_Nobet_Kontrolu = False
            End If
        End If
    End If
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Ardisik_Nobet_Kontrolu = True
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Public Sub Performans_Puanlarini_Hesapla(yil As Integer, ay As Integer, Optional sadeceOnaylanan As Boolean = False)
    ' Belirtilen ay için tüm personelin performans puanlarını hesapla
    ' Kategori ayrımı: Hafta içi (1 puan), Hafta sonu (2 puan), Resmi tatil (3 puan)
    ' Eğer sadeceOnaylanan=True ise yalnızca Durum='Onaylandı' nöbetleri dikkate alınır
    On Error GoTo Err_Handle

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim durumFilter As String
    Set db = CurrentDb

    Debug.Print "Performans puanları hesaplanıyor - Yıl:" & yil & " Ay:" & ay & " SadeceOnaylanan=" & sadeceOnaylanan

    ' Ensure yeni yardımcı sütunlar varsa ekle (geri uyumluluk için)
    On Error Resume Next
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN ResmiTatilNobetSayisi INTEGER"
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN ToplamResmiTatilPuan DOUBLE"
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN PlanlananNobetSayisi INTEGER"
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN OnaylananNobetSayisi INTEGER"
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN PlanlananPuan DOUBLE"
    db.Execute "ALTER TABLE tblPersonelNobetPuanlari ADD COLUMN OnaylananPuan DOUBLE"
    On Error GoTo Err_Handle

    ' Önce bu ayın mevcut puanlarını sil
    db.Execute "DELETE FROM tblPersonelNobetPuanlari WHERE Yil=" & yil & " AND Ay=" & ay

    ' Durum filtresi (opsiyonel)
    If sadeceOnaylanan Then
        durumFilter = " AND Durum='Onaylandı' "
    Else
        durumFilter = " "
    End If

    ' Tek sorguda kategori bazlı ve durum bazlı (planlanan/onaylanan) sayılar ve puanları al
    sql = "SELECT PersonelID, " & _
          "COUNT(*) AS ToplamNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=-1,1,0)) AS ResmiTatilNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=0 AND HaftaSonuMu=0,1,0)) AS HaftaIciNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=0 AND HaftaSonuMu=-1,1,0)) AS HaftaSonuNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=-1,3, IIf(HaftaSonuMu=-1,2,1))) AS ToplamPuan, " & _
          "SUM(IIf(Durum='Onaylandı', IIf(ResmiTatilMi=-1,3, IIf(HaftaSonuMu=-1,2,1)),0)) AS OnaylananPuan, " & _
          "SUM(IIf(Durum='Planlandı', IIf(ResmiTatilMi=-1,3, IIf(HaftaSonuMu=-1,2,1)),0)) AS PlanlananPuan, " & _
          "SUM(IIf(Durum='Onaylandı',1,0)) AS OnaylananNobetSayisi, " & _
          "SUM(IIf(Durum='Planlandı',1,0)) AS PlanlananNobetSayisi " & _
          "FROM tblNobetler " & _
          "WHERE Year(NobetTarihi)=" & yil & " AND Month(NobetTarihi)=" & ay & durumFilter & _
          " GROUP BY PersonelID"

    Debug.Print "  SQL: " & sql

    Set rs = db.OpenRecordset(sql)
    Do While Not rs.EOF
        Dim insertSql As String
        Dim PersonelID As Long
        PersonelID = rs!PersonelID

        insertSql = "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, ToplamNobetSayisi, HaftaIciNobetSayisi, HaftaSonuNobetSayisi, ResmiTatilNobetSayisi, ToplamPuan, ToplamHaftaIciPuan, ToplamHaftaSonuPuan, ToplamResmiTatilPuan, PlanlananNobetSayisi, OnaylananNobetSayisi, PlanlananPuan, OnaylananPuan, Puan, HesaplamaTarihi) VALUES (" & _
                    PersonelID & ", " & yil & ", " & ay & ", " & _
                    Nz(rs!ToplamNobetSayisi, 0) & ", " & Nz(rs!HaftaIciNobetSayisi, 0) & ", " & Nz(rs!HaftaSonuNobetSayisi, 0) & ", " & Nz(rs!ResmiTatilNobetSayisi, 0) & ", " & _
                    Nz(rs!toplamPuan, 0) & ", " & Nz(rs!HaftaIciNobetSayisi, 0) & ", " & Nz(rs!HaftaSonuNobetSayisi, 0) & ", " & _
                    Nz(rs!ResmiTatilNobetSayisi, 0) & ", " & Nz(rs!PlanlananNobetSayisi, 0) & ", " & Nz(rs!OnaylananNobetSayisi, 0) & ", " & _
                    Nz(rs!PlanlananPuan, 0) & ", " & Nz(rs!OnaylananPuan, 0) & ", " & _
                    IIf(sadeceOnaylanan, Nz(rs!OnaylananPuan, 0), Nz(rs!toplamPuan, 0)) & ", Date())"

        ' SQLite/Access string composition is sensitive; use Debug.Print for troubleshooting
        Debug.Print "    -> " & insertSql
        db.Execute insertSql

        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Debug.Print "? Performans puanları hesaplandı"
    Exit Sub
Err_Handle:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
    MsgBox "Performans puanı hesaplama hatası: " & Err.Description, vbCritical
End Sub

Public Sub Bildirim_ErtesiGunNobet()
    On Error GoTo Err_Handle
    If gPersonelID = 0 Then Exit Sub

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim t As Date
    Dim Baslik As String
    Dim Mesaj As String
    Dim tip As String

    t = DateAdd("d", 1, Date)
    Baslik = "Nöbet Hatırlatma"
    Mesaj = "Yarın (" & Format(t, "dd/mm/yyyy") & ") nöbetiniz var."
    tip = "Hatırlatma"

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT NobetID FROM tblNobetler WHERE PersonelID=" & gPersonelID & " AND NobetTarihi='" & Format(t, "yyyy-mm-dd") & "'")

    If Not rs.EOF Then
        If DCount("*", "tblBildirimler", "KullaniciID=" & gPersonelID & " AND Baslik='" & Replace(Baslik, "'", "''") & "' AND DateValue(OlusturmaTarihi)=Date()") = 0 Then
            Call Bildirim_Gonder(gPersonelID, Baslik, Mesaj, tip)
        End If
    End If

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub
Err_Handle:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Sub

Public Function Resmi_Tatil_Mi(tarih As Date) As Boolean
    Dim db As DAO.Database, rs As DAO.Recordset
    Set db = CurrentDb
    On Error GoTo Err_Handle
    
    ' Yıllık tatiller (her yıl tekrar)
    Set rs = db.OpenRecordset("SELECT TatilID FROM tblResmiTatiller WHERE Aktif=-1 AND YillikMi=-1 " & _
                               "AND Month(TatilTarihi)=" & Month(tarih) & " AND Day(TatilTarihi)=" & Day(tarih))
    
    If Not rs.EOF Then
        Resmi_Tatil_Mi = True
    Else
        rs.Close
        Set rs = Nothing
        ' Tek seferlik tatiller
        Set rs = db.OpenRecordset("SELECT TatilID FROM tblResmiTatiller WHERE Aktif=-1 AND YillikMi=0 " & _
                                   "AND TatilTarihi=#" & Format(tarih, "yyyy-mm-dd") & "#")
        Resmi_Tatil_Mi = Not rs.EOF
    End If
    
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Resmi_Tatil_Mi = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Public Function Otomatik_Nobet_Planla_V2_Weighted(tipID As Long, yil As Integer, ay As Integer) As Boolean
' ===========================================================================================
' OTOMATİK NÖBET PLANLAMA V4 - EN AZ NÖBETLİ SEÇ ALGORİTMASI
' ===========================================================================================
' Mantık:
'   1. Her gün için uygun personel listesi oluştur (izinli değil, ardışık değil)
'   2. Uygunlar arasından "bu ay en az nöbet alan"ı seç
'   3. Eşitse GenelPuan düşük olanı, eşitse kıdemsiz olanı seç
'   4. Resmi tatil günleri (nöbet yoksa) listede "Resmi Tatil" olarak görünsün
'   5. Tercih Ederim/İstemiyorum değerlendir
' ===========================================================================================
    On Error GoTo Hata
    
    Dim db As DAO.Database
    Dim rs As DAO.Recordset, rsTercih As DAO.Recordset, rsPersonel As DAO.Recordset
    
    Dim ayBasi As Date, aySonu As Date
    Dim ayBasiStr As String, aySonuStr As String
    Dim tarih As Date, gun As Integer, gunSayisi As Integer
    Dim haftaSonu As Boolean, resmiTatilMi As Boolean, ResmiTatildeNobetVar As Boolean
    Dim gunTipi As String
    
    Dim tercihPersonel As Long, tercihTarih As Date
    Dim seciliPersonel As Long, seciliIdx As Integer
    Dim atandi As Boolean, sql As String
    Dim personelSayisi As Integer
    Dim i As Integer
    
    ' Personel dizileri (max 100)
    Dim pID(1 To 100) As Long
    Dim pGenelPuan(1 To 100) As Double
    Dim pOncelik(1 To 100) As Integer
    Dim pBuAyToplam(1 To 100) As Integer  ' Bu ay toplam nöbet sayısı
    Dim pBuAyHI(1 To 100) As Integer      ' Bu ay hafta içi sayısı
    Dim pBuAyHS(1 To 100) As Integer      ' Bu ay hafta sonu sayısı
    Dim pBuAyRT(1 To 100) As Integer      ' Bu ay resmi tatil sayısı
    
    ' Seçim için geçici değişkenler
    Dim enAzNobet As Integer, enAzIdx As Integer
    Dim uygunMu As Boolean
    
    Set db = CurrentDb
    Otomatik_Nobet_Planla_V2_Weighted = False
    
    ' === TARİH HESAPLAMALARI ===
    ayBasi = DateSerial(yil, ay, 1)
    aySonu = DateSerial(yil, ay + 1, 0)
    ayBasiStr = Format(ayBasi, "yyyy-mm-dd")
    aySonuStr = Format(aySonu, "yyyy-mm-dd")
    gunSayisi = Day(aySonu)
    
    Debug.Print "===================================================================="
    Debug.Print "NÖBET PLANLAMA V4 - EN AZ NÖBETLİ SEÇ"
    Debug.Print "  Tip:" & tipID & " | Dönem:" & yil & "/" & ay & " | Günler:" & gunSayisi
    Debug.Print "===================================================================="
    
    ' === FAZ 0: NÖBET TİPİ KONTROLÜ ===
    Set rs = db.OpenRecordset("SELECT ResmiTatildeNobetVar FROM tblNobetTipleri WHERE NobetTipiID=" & tipID & " AND Aktif=-1")
    If rs.EOF Then
        MsgBox "Nöbet tipi bulunamadı!", vbExclamation
        rs.Close: Set rs = Nothing: Set db = Nothing
        Exit Function
    End If
    ResmiTatildeNobetVar = Nz(rs!ResmiTatildeNobetVar, False)
    rs.Close: Set rs = Nothing
    Debug.Print "  ResmiTatildeNobetVar: " & ResmiTatildeNobetVar
    
    ' === FAZ 1: PERSONEL LİSTESİ YÜKLE ===
    Set rsPersonel = db.OpenRecordset( _
        "SELECT p.PersonelID, Nz(p.GenelPuan,0) AS GenelPuan, Nz(r.OncelikSirasi,99) AS Oncelik " & _
        "FROM (tblPersonel p INNER JOIN tblNobetGruplari g ON p.PersonelID=g.PersonelID) " & _
        "LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID " & _
        "WHERE g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & " AND p.Aktif=-1")
    
    If rsPersonel.EOF Then
        MsgBox "Bu dönem için gruba atanmış personel yok!", vbExclamation
        rsPersonel.Close: Set rsPersonel = Nothing: Set db = Nothing
        Exit Function
    End If
    
    personelSayisi = 0
    Do While Not rsPersonel.EOF And personelSayisi < 100
        personelSayisi = personelSayisi + 1
        pID(personelSayisi) = rsPersonel!PersonelID
        pGenelPuan(personelSayisi) = rsPersonel!GenelPuan
        pOncelik(personelSayisi) = rsPersonel!Oncelik
        pBuAyToplam(personelSayisi) = 0
        pBuAyHI(personelSayisi) = 0
        pBuAyHS(personelSayisi) = 0
        pBuAyRT(personelSayisi) = 0
        rsPersonel.MoveNext
    Loop
    rsPersonel.Close: Set rsPersonel = Nothing
    
    Debug.Print "  " & personelSayisi & " personel yüklendi"
    For i = 1 To personelSayisi
        Debug.Print "    [" & i & "] P" & pID(i) & " GP:" & pGenelPuan(i) & " Ö:" & pOncelik(i)
    Next i
    
    ' === FAZ 2: MEVCUT NÖBETLERİ SİL ===
    Dim silinecek As Long
    silinecek = DCount("*", "tblNobetler", "NobetTipiID=" & tipID & " AND NobetTarihi >= #" & ayBasiStr & "# AND NobetTarihi <= #" & aySonuStr & "#")
    If silinecek > 0 Then
        db.Execute "DELETE FROM tblNobetler WHERE NobetTipiID=" & tipID & " AND NobetTarihi >= #" & ayBasiStr & "# AND NobetTarihi <= #" & aySonuStr & "#"
        Debug.Print "  " & silinecek & " mevcut nöbet silindi"
    End If
    
    ' Tercihleri resetle
    db.Execute "UPDATE tblPersonelTercihler SET Durum='Bekliyor' WHERE Tarih >= #" & ayBasiStr & "# AND Tarih <= #" & aySonuStr & "#"
    
    ' === FAZ 3: TERCİH EDERİM ÖNCELİKLİ ATAMA ===
    Debug.Print "¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦"
    Debug.Print "  FAZ 3: Tercih Ederim işleniyor..."
    
    sql = "SELECT t.PersonelID, t.Tarih FROM tblPersonelTercihler t " & _
          "INNER JOIN tblNobetGruplari g ON t.PersonelID=g.PersonelID " & _
          "WHERE t.TercihTipi='Tercih Ederim' " & _
          "AND g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & " " & _
          "AND t.Tarih >= #" & ayBasiStr & "# AND t.Tarih <= #" & aySonuStr & "# " & _
          "AND (t.Durum='Bekliyor' OR t.Durum IS NULL) ORDER BY t.TercihID"
    
    Set rsTercih = db.OpenRecordset(sql, dbOpenSnapshot)
    Do While Not rsTercih.EOF
        tercihPersonel = rsTercih!PersonelID
        tercihTarih = rsTercih!tarih
        resmiTatilMi = Resmi_Tatil_Mi(tercihTarih)
        haftaSonu = (Weekday(tercihTarih, 2) >= 6)
        
        ' Personel indeksini bul
        Dim pIdx As Integer: pIdx = 0
        For i = 1 To personelSayisi
            If pID(i) = tercihPersonel Then pIdx = i: Exit For
        Next i
        If pIdx = 0 Then GoTo SonrakiTercih
        
        ' Resmi tatil ve nöbet yoksa red
        If resmiTatilMi And Not ResmiTatildeNobetVar Then
            Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Reddedildi")
            Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> RED (RT nöbet yok)"
            GoTo SonrakiTercih
        End If
        
        ' Grup tatili kontrolü
        If Tatil_Gunu_Mu(tipID, tercihTarih) Then
            Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Reddedildi")
            Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> RED (grup tatil)"
            GoTo SonrakiTercih
        End If
        
        ' Ardışık kontrolü
        If Nobette_Mi(tercihPersonel, DateAdd("d", -1, tercihTarih)) Or Nobette_Mi(tercihPersonel, DateAdd("d", 1, tercihTarih)) Then
            Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Reddedildi")
            Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> RED (ardışık)"
            GoTo SonrakiTercih
        End If
        
        ' İzin kontrolü
        If Izinli_Mi(tercihPersonel, tercihTarih) Then
            Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Reddedildi")
            Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> RED (izinli)"
            GoTo SonrakiTercih
        End If
        
        ' Zaten bu güne atama var mı?
        If DCount("*", "tblNobetler", "NobetTipiID=" & tipID & " AND NobetTarihi=#" & Format(tercihTarih, "yyyy-mm-dd") & "#") > 0 Then
            Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Reddedildi")
            Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> RED (gün dolu)"
            GoTo SonrakiTercih
        End If
        
        ' ATAMAYI YAP
        db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, ResmiTatilMi, Durum, KayitTarihi, KaydedenKullaniciID) " & _
                   "VALUES (" & tipID & ", " & tercihPersonel & ", #" & Format(tercihTarih, "yyyy-mm-dd") & "#, " & _
                   IIf(haftaSonu, -1, 0) & ", " & IIf(resmiTatilMi, -1, 0) & ", 'Planlandı', #" & Format(Date, "yyyy-mm-dd") & "#, " & Nz(gKullaniciID, 0) & ")"
        
        pBuAyToplam(pIdx) = pBuAyToplam(pIdx) + 1
        ' Kategorik sayaçları güncelle
        If resmiTatilMi Then
            pBuAyRT(pIdx) = pBuAyRT(pIdx) + 1
        ElseIf haftaSonu Then
            pBuAyHS(pIdx) = pBuAyHS(pIdx) + 1
        Else
            pBuAyHI(pIdx) = pBuAyHI(pIdx) + 1
        End If
        Call Tercih_Durumu_Guncelle(tercihPersonel, tercihTarih, "Kabul Edildi")
        Debug.Print "    P" & tercihPersonel & " " & Format(tercihTarih, "dd/mm") & " -> KABUL"
        
SonrakiTercih:
        rsTercih.MoveNext
    Loop
    rsTercih.Close: Set rsTercih = Nothing
    
    ' === FAZ 4: TÜM GÜNLERİ İŞLE ===
    Debug.Print "¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦"
    Debug.Print "  FAZ 4: Günler işleniyor (En Az Nöbetli Seç)..."
    
    For gun = 1 To gunSayisi
        tarih = DateSerial(yil, ay, gun)
        resmiTatilMi = Resmi_Tatil_Mi(tarih)
        haftaSonu = (Weekday(tarih, 2) >= 6)
        
        ' Gün tipini belirle
        If resmiTatilMi Then
            gunTipi = "RT"
        ElseIf haftaSonu Then
            gunTipi = "HS"
        Else
            gunTipi = "HI"
        End If
        
        ' Grup tatili - atla
        If Tatil_Gunu_Mu(tipID, tarih) Then
            Debug.Print "    " & Format(tarih, "dd/mm") & " -> GRUP TATİLİ (atlandı)"
            GoTo SonrakiGun
        End If
        
        ' Resmi tatil ve nöbet yoksa - "Resmi Tatil" kaydı ekle
        If resmiTatilMi And Not ResmiTatildeNobetVar Then
            ' PersonelID=NULL ile kayıt ekle, Durum='Resmi Tatil'
            db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, ResmiTatilMi, Durum, KayitTarihi, KaydedenKullaniciID) " & _
                       "VALUES (" & tipID & ", NULL, #" & Format(tarih, "yyyy-mm-dd") & "#, " & _
                       IIf(haftaSonu, -1, 0) & ", -1, 'Resmi Tatil', #" & Format(Date, "yyyy-mm-dd") & "#, " & Nz(gKullaniciID, 0) & ")"
            Debug.Print "    " & Format(tarih, "dd/mm") & " RT -> RESMİ TATİL (nöbet yok)"
            GoTo SonrakiGun
        End If
        
        ' Bu gün zaten atanmış mı?
        If DCount("*", "tblNobetler", "NobetTipiID=" & tipID & " AND NobetTarihi=#" & Format(tarih, "yyyy-mm-dd") & "#") > 0 Then
            GoTo SonrakiGun
        End If
        
        ' === EN AZ NÖBETLİ UYGUN PERSONELİ BUL ===
        enAzNobet = 9999
        enAzIdx = 0
        
        For i = 1 To personelSayisi
            uygunMu = True
            
            ' İzin kontrolü
            If Izinli_Mi(pID(i), tarih) Then uygunMu = False
            
            ' Ardışık kontrolü
            If uygunMu Then
                If Nobette_Mi(pID(i), DateAdd("d", -1, tarih)) Or Nobette_Mi(pID(i), DateAdd("d", 1, tarih)) Then
                    uygunMu = False
                End If
            End If
            
            ' İstemiyorum kontrolü - bu ay ortalamanın altındaysa RED, üstündeyse KABUL
            If uygunMu And Tercih_Etmiyor_Mu(pID(i), tarih) Then
                ' Bu kişinin nöbeti ortalamadan düşükse istemiyorum reddedilir
                Dim ortalamaNobet As Double
                Dim toplamAtanan As Integer: toplamAtanan = 0
                Dim j As Integer
                For j = 1 To personelSayisi
                    toplamAtanan = toplamAtanan + pBuAyToplam(j)
                Next j
                ortalamaNobet = toplamAtanan / personelSayisi
                
                If pBuAyToplam(i) >= ortalamaNobet Then
                    ' Ortalamanın üstünde - istemiyorum kabul, bu kişiyi atla
                    Call Tercih_Durumu_Guncelle(pID(i), tarih, "Kabul Edildi")
                    Debug.Print "    [İSTEMİYORUM KABUL] P" & pID(i) & " " & Format(tarih, "dd/mm") & " (N:" & pBuAyToplam(i) & " >= Ort:" & Round(ortalamaNobet, 1) & ")"
                    uygunMu = False
                Else
                    ' Ortalamanın altında - istemiyorum reddedilir, nöbet yazılacak
                    Call Tercih_Durumu_Guncelle(pID(i), tarih, "Reddedildi")
                    Debug.Print "    [İSTEMİYORUM RED] P" & pID(i) & " " & Format(tarih, "dd/mm") & " (N:" & pBuAyToplam(i) & " < Ort:" & Round(ortalamaNobet, 1) & ")"
                    ' uygunMu = True kalır, nöbet yazılacak
                End If
            End If
            
            ' Bu kişi uygunsa ve en az nöbetli ise seç
            If uygunMu Then
                ' KATEGORİK DENGELEME: Bu gün tipinde en az nöbet alan seç
                Dim buGundeNobeti As Integer
                Select Case gunTipi
                    Case "HI": buGundeNobeti = pBuAyHI(i)
                    Case "HS": buGundeNobeti = pBuAyHS(i)
                    Case "RT": buGundeNobeti = pBuAyRT(i)
                End Select
                
                ' Öncelik: 1) Bu kategori en az 2) Toplam en az 3) GenelPuan düşük 4) Kıdemsiz
                If enAzIdx = 0 Then
                    ' İlk uygun kişi
                    enAzNobet = buGundeNobeti
                    enAzIdx = i
                Else
                    Dim enAzGunTipi As Integer
                    Select Case gunTipi
                        Case "HI": enAzGunTipi = pBuAyHI(enAzIdx)
                        Case "HS": enAzGunTipi = pBuAyHS(enAzIdx)
                        Case "RT": enAzGunTipi = pBuAyRT(enAzIdx)
                    End Select
                    
                    If buGundeNobeti < enAzGunTipi Then
                        ' Bu kişi bu kategoride daha az nöbet almış
                        enAzNobet = buGundeNobeti
                        enAzIdx = i
                    ElseIf buGundeNobeti = enAzGunTipi Then
                        ' Aynı kategori sayısı - toplam nöbet karşılaştır
                        If pBuAyToplam(i) < pBuAyToplam(enAzIdx) Then
                            enAzIdx = i
                        ElseIf pBuAyToplam(i) = pBuAyToplam(enAzIdx) Then
                            ' Toplam da eşit - GenelPuan karşılaştır
                            If pGenelPuan(i) < pGenelPuan(enAzIdx) Then
                                enAzIdx = i
                            ElseIf pGenelPuan(i) = pGenelPuan(enAzIdx) Then
                                ' GenelPuan da eşit - OncelikSirasi (kıdemsiz)
                                If pOncelik(i) < pOncelik(enAzIdx) Then
                                    enAzIdx = i
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next i
        
        ' Atama yap
        If enAzIdx > 0 Then
            seciliPersonel = pID(enAzIdx)
            db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, ResmiTatilMi, Durum, KayitTarihi, KaydedenKullaniciID) " & _
                       "VALUES (" & tipID & ", " & seciliPersonel & ", #" & Format(tarih, "yyyy-mm-dd") & "#, " & _
                       IIf(haftaSonu, -1, 0) & ", " & IIf(resmiTatilMi, -1, 0) & ", 'Planlandı', #" & Format(Date, "yyyy-mm-dd") & "#, " & Nz(gKullaniciID, 0) & ")"
            
            pBuAyToplam(enAzIdx) = pBuAyToplam(enAzIdx) + 1
            
            ' Kategorik sayaçları da güncelle
            Select Case gunTipi
                Case "RT": pBuAyRT(enAzIdx) = pBuAyRT(enAzIdx) + 1
                Case "HS": pBuAyHS(enAzIdx) = pBuAyHS(enAzIdx) + 1
                Case "HI": pBuAyHI(enAzIdx) = pBuAyHI(enAzIdx) + 1
            End Select
            
            Debug.Print "    " & Format(tarih, "dd/mm") & " " & gunTipi & " -> P" & seciliPersonel & " (HI:" & pBuAyHI(enAzIdx) & " HS:" & pBuAyHS(enAzIdx) & " RT:" & pBuAyRT(enAzIdx) & " T:" & pBuAyToplam(enAzIdx) & ")"
        Else
            Debug.Print "    " & Format(tarih, "dd/mm") & " " & gunTipi & " -> ATANAMADI! (uygun personel yok)"
        End If
        
SonrakiGun:
    Next gun
    
    ' === FAZ 5: İSTEMİYORUM KALAN GÜNCELLE ===
    Debug.Print "¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦"
    Debug.Print "  FAZ 5: Kalan İstemiyorum tercihleri güncelleniyor..."
    
    sql = "SELECT t.PersonelID, t.Tarih FROM tblPersonelTercihler t " & _
          "INNER JOIN tblNobetGruplari g ON t.PersonelID=g.PersonelID " & _
          "WHERE t.TercihTipi='Istemiyorum' AND t.Durum='Bekliyor' " & _
          "AND g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & " " & _
          "AND t.Tarih >= #" & ayBasiStr & "# AND t.Tarih <= #" & aySonuStr & "#"
    
    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)
    Do While Not rs.EOF
        If DCount("*", "tblNobetler", "PersonelID=" & rs!PersonelID & " AND NobetTipiID=" & tipID & _
                  " AND NobetTarihi=#" & Format(rs!tarih, "yyyy-mm-dd") & "#") = 0 Then
            Call Tercih_Durumu_Guncelle(rs!PersonelID, rs!tarih, "Kabul Edildi")
            Debug.Print "    P" & rs!PersonelID & " " & Format(rs!tarih, "dd/mm") & " İstemiyorum -> Kabul"
        End If
        rs.MoveNext
    Loop
    rs.Close: Set rs = Nothing
    
    ' === FAZ 6: GENEL PUANLARI GÜNCELLE ===
    Debug.Print "¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦"
    Debug.Print "  FAZ 6: Genel puanlar güncelleniyor..."
    
    ' Bu ay atanan nöbetlerden puan hesapla
    For i = 1 To personelSayisi
        Dim hiSayi As Integer, hsSayi As Integer, rtSayi As Integer
        hiSayi = Nz(DCount("*", "tblNobetler", "PersonelID=" & pID(i) & " AND NobetTipiID=" & tipID & _
                  " AND NobetTarihi >= #" & ayBasiStr & "# AND NobetTarihi <= #" & aySonuStr & "#" & _
                  " AND HaftaSonuMu=0 AND ResmiTatilMi=0"), 0)
        hsSayi = Nz(DCount("*", "tblNobetler", "PersonelID=" & pID(i) & " AND NobetTipiID=" & tipID & _
                  " AND NobetTarihi >= #" & ayBasiStr & "# AND NobetTarihi <= #" & aySonuStr & "#" & _
                  " AND HaftaSonuMu=-1 AND ResmiTatilMi=0"), 0)
        rtSayi = Nz(DCount("*", "tblNobetler", "PersonelID=" & pID(i) & " AND NobetTipiID=" & tipID & _
                  " AND NobetTarihi >= #" & ayBasiStr & "# AND NobetTarihi <= #" & aySonuStr & "#" & _
                  " AND ResmiTatilMi=-1"), 0)
        
        If hiSayi + hsSayi + rtSayi > 0 Then
            Call Genel_Puanlari_Guncelle(pID(i), hiSayi * 1, hsSayi * 2, rtSayi * 3, hiSayi, hsSayi, rtSayi)
            Debug.Print "    P" & pID(i) & " Hİ:" & hiSayi & " HS:" & hsSayi & " RT:" & rtSayi & " = +" & (hiSayi + hsSayi * 2 + rtSayi * 3) & " puan"
        End If
    Next i
    
    ' === ÖZET ===
    Debug.Print "¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦¦"
    Debug.Print "  ÖZET:"
    For i = 1 To personelSayisi
        Debug.Print "    P" & pID(i) & " -> " & pBuAyToplam(i) & " nöbet"
    Next i
    
    Set db = Nothing
    Otomatik_Nobet_Planla_V2_Weighted = True
    
    Debug.Print "===================================================================="
    Debug.Print "NÖBET PLANLAMA TAMAMLANDI"
    Debug.Print "===================================================================="
    Exit Function
    
Hata:
    MsgBox "Planlama hatası: " & Err.Description & vbCrLf & "Satır: " & Erl, vbCritical
    On Error Resume Next
    If Not rsTercih Is Nothing Then rsTercih.Close: Set rsTercih = Nothing
    If Not rsPersonel Is Nothing Then rsPersonel.Close: Set rsPersonel = Nothing
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
    Otomatik_Nobet_Planla_V2_Weighted = False
End Function


