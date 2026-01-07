Attribute VB_Name = "mod_Main"
Option Compare Database
Option Explicit

' === MOD_MAİN - 2 FONKSIYON ===

Public Sub Nobet_Sistemi_Kur()
    On Error GoTo Hata_Yakalama
    
    Dim msg As String
    msg = "ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ - ULTIMATE MERGED" & vbCrLf & vbCrLf
    msg = msg & "Kurulacak Modüller:" & vbCrLf
    msg = msg & "? 15 Tablo + İlişkiler + İndeksler" & vbCrLf
    msg = msg & "? Giriş + Multi-Dashboard + Yönetim Formları" & vbCrLf
    msg = msg & "? Takvim Görünümü + Drag-Drop Planlama" & vbCrLf
    msg = msg & "? Otomatik Planlama + Real-Time Raporlar" & vbCrLf
    msg = msg & "? Bildirim Sistemi + Nöbet Değişim Talepleri" & vbCrLf
    msg = msg & "? Test Verileri (20 Personel + 4 Nöbet Tipi + 60 gün plan)" & vbCrLf & vbCrLf
    msg = msg & "Başlatılsın mı?"
    
    If MsgBox(msg, vbYesNo + vbQuestion, "KURULUM - MERGED VERSION") = vbNo Then Exit Sub
    
    DoCmd.Hourglass True
    Debug.Print "=== NÖBET SİSTEMİ ULTIMATE MERGED KURULUMU BAŞLADI ==="
    Debug.Print "Başlangıç: " & Now()
    
    ' Temizlik ve kurulum adımları
    Call Tum_Nesneleri_Temizle
    Call Veritabani_Kur_Nobet
    Call Indeksler_Kur
    Call Eksik_Alanlari_Tamamla
    Call Sorgulari_Kur_Nobet_Guncel  ' msu-nobet2'den geliştirilmiş
    Call Formlar_Kur_Nobet_Tam       ' msu-nobet1'den kapsamlı
    ' Kalıcı form(lar) kurulumda oluşturulur
    On Error Resume Next
    Call Create_frmManuelTasi_Internal
    On Error GoTo 0
    Call Raporlari_Kur_Nobet_Tam
    Call Test_Verileri_Yukle_Nobet_Guncel  ' msu-nobet2'den geliştirilmiş
    Call Kurulum_Tamamla
    
    DoCmd.Hourglass False
    
    Dim msgson As String
    msgson = "? NÖBET SİSTEMİ KURULDU! (MERGED VERSION)" & vbCrLf & vbCrLf
    msgson = msgson & "? Giriş Formu: frmLogin" & vbCrLf
    msgson = msgson & "? TC No: 10000000100 / Şifre: 1234 (Admin)" & vbCrLf
    msgson = msgson & "? TC No: 10000000101-119 / Şifre: 1234 (Diğer)" & vbCrLf & vbCrLf
    msgson = msgson & "Yeni Özellikler:" & vbCrLf
    msgson = msgson & "• TC No ile Giriş (Kullanıcı tablosu kaldırıldı)" & vbCrLf
    msgson = msgson & "• YetkiTipi: Admin, Planlayıcı, Personel" & vbCrLf
    msgson = msgson & "• Real-time Dashboard" & vbCrLf
    msgson = msgson & "• Nöbet Değişim Talepleri" & vbCrLf
    msgson = msgson & "• Ardışık Nöbet Kontrolü"
    
    MsgBox msgson, vbInformation, "TAMAMLANDI"
    
    Debug.Print "=== KURULUM TAMAMLANDI (MERGED) ==="
    Debug.Print "Bitiş: " & Now()
    
    ' Login formunu aç
    DoCmd.OpenForm "frmLogin"
    
    Exit Sub

Hata_Yakalama:
    DoCmd.Hourglass False
    MsgBox "? KURULUM HATASI: " & Err.Description & vbCrLf & "Satır: " & Erl, vbCritical, "HATA"
    Debug.Print "HATA: " & Err.Description
End Sub

Private Sub Test_Verileri_Yukle_Nobet_Guncel()
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim i As Integer, j As Integer, tarih As Date
    Set db = CurrentDb
    On Error GoTo Err_Handle
    
    Debug.Print "Test verileri yükleniyor (Guncel - 20 personel, 60 gün plan)..."
    
    ' 1. 20 personel ekle (GörevYeri, Şifre, Yetki dahil)
    Dim gorevYerleri As Variant
    gorevYerleri = Array("Karargah", "Muhabere", "İstihbarat", "Lojistik", "Sıhhiye", "Teknoloji", "Eğitim")
    
    Dim adlar As Variant, soyadlar As Variant
    adlar = Array("Mehmet", "Ahmet", "Ali", "Veli", "Hasan", "Hüseyin", "Mustafa", "İbrahim", "Ömer", "Yusuf", _
                  "Fatih", "Emre", "Burak", "Kemal", "Serkan", "Tolga", "Murat", "Can", "Cem", "Deniz")
    soyadlar = Array("Yılmaz", "Kaya", "Demir", "Çelik", "Şahin", "Öztürk", "Aydın", "Arslan", "Doğan", "Özdemir", _
                     "Yıldız", "Koç", "Kurt", "Karaca", "Erdoğan", "Türk", "Aksoy", "Polat", "Güneş", "Bulut")
    
    Dim salt As String, hash As String
    
    ' İlk personel Admin
    salt = RandomSalt()
    hash = MD5Hash(salt & "1234" & salt)
    db.Execute "INSERT INTO tblPersonel (TCNo, Ad, Soyad, RutbeID, GörevYeri, SifreHash, SifreSalt, YetkiTipi, Aktif, KayitTarihi) VALUES ('" & _
               "10000000100', '" & adlar(0) & "', '" & soyadlar(0) & "', 10, '" & gorevYerleri(0) & "', '" & hash & "', '" & salt & "', 'Admin', -1, '" & Format(Date, "yyyy-mm-dd") & "')"
    
    ' Diğer personeller
    For i = 1 To 19
        salt = RandomSalt()
        hash = MD5Hash(salt & "1234" & salt)
        db.Execute "INSERT INTO tblPersonel (TCNo, Ad, Soyad, RutbeID, GörevYeri, SifreHash, SifreSalt, YetkiTipi, Aktif, KayitTarihi) VALUES ('" & _
                   "10000" & Format(i + 100, "000000") & "', '" & adlar(i) & "', '" & soyadlar(i) & "', " & _
                   ((i Mod 10) + 1) & ", '" & gorevYerleri(i Mod 7) & "', '" & hash & "', '" & salt & "', " & _
                   IIf(i <= 3, "'Planlayıcı'", "'Personel'") & ", -1, '" & Format(Date, "yyyy-mm-dd") & "')"
    Next i
    Debug.Print "  ? 20 personel eklendi (1 Admin, 3 Planlayıcı, 16 Personel)"
    
    ' 2. 4 nöbet tipi ekle (ResmiTatildeNobetVar: Sabah/Akşam=0, Gece/HaftaSonu=-1)
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, ResmiTatildeNobetVar, Aktif) VALUES ('Sabah Nöbeti', 2, 2, 0, -1)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, ResmiTatildeNobetVar, Aktif) VALUES ('Akşam Nöbeti', 3, 3, 0, -1)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, ResmiTatildeNobetVar, Aktif) VALUES ('Gece Nöbeti', 5, 4, -1, -1)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, ResmiTatildeNobetVar, Aktif) VALUES ('Hafta Sonu Nöbeti', 4, 5, -1, -1)"
    Debug.Print "  ? 4 nöbet tipi eklendi (ResmiTatildeNobetVar ayarlı)"
    
    ' 3. Aylık nöbet grupları (bu ay + sonraki ay) - HER PERSONEL SADECE 1 GRUBA
    Dim yil As Integer, ay As Integer
    Dim grupTipi As Integer
    yil = Year(Date): ay = Month(Date)
    For i = 1 To 20
        ' Her personel sadece 1 gruba atanır (PersonelID mod 4 + 1 = grup tipi)
        grupTipi = ((i - 1) Mod 4) + 1
        db.Execute "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, EklenmeTarihi) VALUES (" & _
                   grupTipi & ", " & i & ", " & yil & ", " & ay & ", Date())"
    Next i
    
    ' Sonraki ay için de (aynı grup atama mantığı)
    ay = ay + 1
    If ay > 12 Then ay = 1: yil = yil + 1
    For i = 1 To 20
        grupTipi = ((i - 1) Mod 4) + 1
        db.Execute "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, EklenmeTarihi) VALUES (" & _
                   grupTipi & ", " & i & ", " & yil & ", " & ay & ", Date())"
    Next i
    Debug.Print "  ? Aylık gruplar atandı (personel başına 1 grup)"
    
    ' 4. 60 günlük nöbet planı (-30 / +30 gün)
    tarih = DateAdd("d", -30, Date)
    Dim tipID As Integer, PersonelID As Integer, haftaSonu As Boolean
    For i = 1 To 60
        tipID = ((i - 1) Mod 4) + 1
        PersonelID = ((i - 1) Mod 20) + 1
        haftaSonu = (Weekday(tarih, 2) >= 6)
        
        db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, Durum, KayitTarihi) VALUES (" & _
                   tipID & ", " & PersonelID & ", '" & Format(tarih, "yyyy-mm-dd") & "', " & IIf(haftaSonu, -1, 0) & ", 'Tamamlandı', '" & Format(Date, "yyyy-mm-dd") & "')"
        tarih = DateAdd("d", 1, tarih)
    Next i
    Debug.Print "  ? 60 günlük nöbet planı oluşturuldu"
    
    ' 5. 10 personel için izin kayıtları
    For i = 1 To 10
        tarih = DateAdd("d", Rnd * 30, Date)
        db.Execute "INSERT INTO tblYazilmayacaklar (PersonelID, Tarih, IzinTipi, Aciklama, KayitTarihi) VALUES (" & _
                   i & ", '" & Format(tarih, "yyyy-mm-dd") & "', 'Yıllık İzin', 'Test izni', '" & Format(Date, "yyyy-mm-dd") & "')"
    Next i
    Debug.Print "  ? İzin kayıtları eklendi"
    
    ' 6. Kullanıcı tablosu kaldırıldı - Artık tblPersonel şifreleri içeriyor
    
    ' 7. 20 bildirim oluştur
    For i = 1 To 20
        db.Execute "INSERT INTO tblBildirimler (KullaniciID, Baslik, Mesaj, BildirimTipi, Okundu, OlusturmaTarihi) VALUES (" & _
                   ((i Mod 6) + 1) & ", 'Nöbet Hatırlatma', 'Yarınki nöbetinizi unutmayın!', 'Hatırlatma', " & IIf(Rnd > 0.5, -1, 0) & ", '" & Format(Date, "yyyy-mm-dd") & "')"
    Next i
    Debug.Print "  ? Bildirimler oluşturuldu"
    
    ' 8. Performans puanları hesapla
    For i = 1 To 20
        Dim tPuan As Double
        tPuan = (Rnd * 50#) + 20#
        db.Execute "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, Puan, HesaplamaTarihi) VALUES (" & _
                   i & ", " & Year(Date) & ", " & Month(Date) & ", " & SqlNumber(tPuan) & ", Date())"
    Next i
    Debug.Print "  ? Performans puanları oluşturuldu"
    
    ' 9. 5 nöbet değişim talebi
    For i = 1 To 5
        Dim talepEdenID As Long, hedefID As Long
        Dim tTalep As Date
        Dim talepEdenNobetID As Variant, hedefNobetID As Variant
        talepEdenID = i
        hedefID = ((i Mod 20) + 1)
        If hedefID = talepEdenID Then hedefID = ((hedefID Mod 20) + 1)

        tTalep = DateAdd("d", Rnd * 15 + 1, Date)
        talepEdenNobetID = DLookup("NobetID", "tblNobetler", "PersonelID=" & talepEdenID & " AND NobetTarihi='" & Format(tTalep, "yyyy-mm-dd") & "'")
        hedefNobetID = DLookup("NobetID", "tblNobetler", "PersonelID=" & hedefID & " AND NobetTarihi='" & Format(DateAdd("d", 7, tTalep), "yyyy-mm-dd") & "'")

        If Not IsNull(talepEdenNobetID) And Not IsNull(hedefNobetID) Then
            db.Execute "INSERT INTO tblNobetDegisimTalepleri (TalepEdenPersonelID, HedefPersonelID, TalepEdenNobetID, HedefNobetID, NobetTipiID, Aciklama, OnayDurumu, KarsiTarafOnayDurumu, AdminOnayDurumu, TalepTarihi) VALUES (" & _
                       talepEdenID & ", " & hedefID & ", " & talepEdenNobetID & ", " & hedefNobetID & ", " & ((i Mod 4) + 1) & ", 'Test talep', 'Bekliyor', 'Bekliyor', 'Bekliyor', Date())"
        End If
    Next i
    Debug.Print "  ? Nöbet değişim talepleri oluşturuldu"
    
    ' 10. Tatil günleri (örnek: 5 resmi tatil)
    Dim tatiller As Variant
    tatiller = Array(#1/1/2025#, #4/23/2025#, #5/19/2025#, #8/30/2025#, #10/29/2025#)
    For i = 0 To 4
        For j = 1 To 4
            db.Execute "INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Tarih, Aciklama, KayitTarihi) VALUES (" & _
                       j & ", '" & Format(tatiller(i), "yyyy-mm-dd") & "', 'Resmi Tatil', '" & Format(Date, "yyyy-mm-dd") & "')"
        Next j
    Next i
    Debug.Print "  ? Tatil günleri eklendi"
    
    Debug.Print "? Test verileri yüklendi (20 personel, 60 günlük plan, tam veri seti)"
    Set db = Nothing
    Exit Sub

Err_Handle:
    Dim msg As String
    msg = "Test veri yükleme hatası: " & Err.Number & " - " & Err.Description
    Debug.Print msg
    MsgBox msg, vbCritical
    On Error Resume Next
    Set db = Nothing
End Sub


