Attribute VB_Name = "mod_Queries"
Option Compare Database
Option Explicit

' === MOD_QUERİES - 1 FONKSIYON ===

Private Sub Sorgulari_Kur_Nobet_Guncel()
    ' Bu prosedür msu-nobet2.bas'taki Access uyumlu sorguları içerir
    ' Date(), IIF(), Weekday() gibi Access fonksiyonları kullanılır
    
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    Dim sql As String
    
    Debug.Print "Sorgular oluşturuluyor (Guncel)..."
    
    ' qryRealTimeNobetDurumu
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
    
    ' qryYarinNobetOlanlar
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "NT.TipAdi, N.NobetTarihi, P.GörevYeri, "
    sql = sql & "IIF(Weekday(N.NobetTarihi, 2) >= 6, 'Hafta Sonu', 'Hafta İçi') AS GunTipi "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi = DateAdd('d', 1, Date()) "
    sql = sql & "AND N.Durum IN ('Planlandı', 'Onaylandı') "
    sql = sql & "ORDER BY NT.TipAdi, R.OncelikSirasi"
    
    db.QueryDefs.Delete "qryYarinNobetOlanlar"
    db.CreateQueryDef "qryYarinNobetOlanlar", sql
    
    ' qryNobetAdaletiAnalizi
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "COUNT(N.NobetID) AS ToplamNobet, "
    sql = sql & "SUM(IIF(Weekday(N.NobetTarihi, 2) >= 6, 1, 0)) AS HaftaSonuSayisi, "
    sql = sql & "SUM(IIF(Weekday(N.NobetTarihi, 2) >= 6, 0, 1)) AS HaftaIciSayisi, "
    sql = sql & "AVG(NT.ZorlukSeviyesi) AS OrtalamaZorluk, "
    sql = sql & "SUM(IIF(Weekday(N.NobetTarihi, 2) >= 6, NT.ZorlukSeviyesi * 2, NT.ZorlukSeviyesi)) AS ToplamPuan "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE YEAR(N.NobetTarihi) = YEAR(Date()) "
    sql = sql & "AND MONTH(N.NobetTarihi) = MONTH(Date()) "
    sql = sql & "AND N.Durum IN ('Onaylandı', 'Gerçekleşti') "
    sql = sql & "GROUP BY P.PersonelID, P.Ad, P.Soyad, R.RutbeAdi "
    sql = sql & "ORDER BY COUNT(N.NobetID) DESC"
    
    db.QueryDefs.Delete "qryNobetAdaletiAnalizi"
    db.CreateQueryDef "qryNobetAdaletiAnalizi", sql
    
    ' qryPersonelNobetIstatistik
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, P.GörevYeri, "
    sql = sql & "COUNT(N.NobetID) AS ToplamNobet, "
    sql = sql & "SUM(IIF(N.HaftaSonuMu, 1, 0)) AS HaftaSonuNobet, "
    sql = sql & "SUM(IIF(N.HaftaSonuMu, 0, 1)) AS HaftaIciNobet "
    sql = sql & "FROM (tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID "
    sql = sql & "GROUP BY P.PersonelID, P.Ad, P.Soyad, R.RutbeAdi, P.GörevYeri"
    db.QueryDefs.Delete "qryPersonelNobetIstatistik"
    db.CreateQueryDef "qryPersonelNobetIstatistik", sql
    
    ' qryAylikNobetDagilimi
    sql = "SELECT YEAR(N.NobetTarihi) AS Yil, MONTH(N.NobetTarihi) AS Ay, "
    sql = sql & "NT.TipAdi, P.Ad & ' ' & P.Soyad AS AdSoyad, "
    sql = sql & "COUNT(N.NobetID) AS NobetSayisi "
    sql = sql & "FROM (tblNobetler N INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID) "
    sql = sql & "INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID "
    sql = sql & "GROUP BY YEAR(N.NobetTarihi), MONTH(N.NobetTarihi), NT.TipAdi, P.Ad, P.Soyad "
    sql = sql & "ORDER BY YEAR(N.NobetTarihi) DESC, MONTH(N.NobetTarihi) DESC"
    db.QueryDefs.Delete "qryAylikNobetDagilimi"
    db.CreateQueryDef "qryAylikNobetDagilimi", sql
    
    ' qryPersonelNobetGecmisi
    sql = "SELECT N.NobetTarihi, NT.TipAdi, "
    sql = sql & "IIF(N.HaftaSonuMu, 'Hafta Sonu', 'Hafta İçi') AS GunTipi, "
    sql = sql & "N.Durum, N.Aciklama "
    sql = sql & "FROM tblNobetler N INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "ORDER BY N.NobetTarihi DESC"
    db.QueryDefs.Delete "qryPersonelNobetGecmisi"
    db.CreateQueryDef "qryPersonelNobetGecmisi", sql
    
    ' qryBugununNobetcileri
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, R.RutbeAdi, "
    sql = sql & "NT.TipAdi, P.GörevYeri, N.Durum "
    sql = sql & "FROM ((tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "WHERE N.NobetTarihi = Date()"
    db.QueryDefs.Delete "qryBugununNobetcileri"
    db.CreateQueryDef "qryBugununNobetcileri", sql
    
    ' qryPersonelNobetDagilimi
    sql = "SELECT P.PersonelID, P.Ad & ' ' & P.Soyad AS AdSoyad, P.GörevYeri, "
    sql = sql & "NT.TipAdi, COUNT(N.NobetID) AS NobetSayisi "
    sql = sql & "FROM (tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID) "
    sql = sql & "INNER JOIN tblNobetTipleri NT ON N.NobetTipiID = NT.NobetTipiID "
    sql = sql & "GROUP BY P.PersonelID, P.Ad, P.Soyad, P.GörevYeri, NT.TipAdi "
    sql = sql & "ORDER BY P.Ad, P.Soyad, NT.TipAdi"
    db.QueryDefs.Delete "qryPersonelNobetDagilimi"
    db.CreateQueryDef "qryPersonelNobetDagilimi", sql
    
    ' qryOkunmamisBildirimler
    sql = "SELECT B.BildirimID, B.Baslik, B.Mesaj, B.BildirimTipi, B.OlusturmaTarihi "
    sql = sql & "FROM tblBildirimler B "
    sql = sql & "WHERE B.Okundu = False "
    sql = sql & "ORDER BY B.OlusturmaTarihi DESC"
    db.QueryDefs.Delete "qryOkunmamisBildirimler"
    db.CreateQueryDef "qryOkunmamisBildirimler", sql
    
    ' qryPersonelIzinleri
    sql = "SELECT P.Ad & ' ' & P.Soyad AS AdSoyad, Y.Tarih, Y.IzinTipi, Y.Aciklama "
    sql = sql & "FROM tblYazilmayacaklar Y INNER JOIN tblPersonel P ON Y.PersonelID = P.PersonelID "
    sql = sql & "WHERE Y.Tarih >= Date() "
    sql = sql & "ORDER BY Y.Tarih, P.Ad, P.Soyad"
    db.QueryDefs.Delete "qryPersonelIzinleri"
    db.CreateQueryDef "qryPersonelIzinleri", sql
    
    Debug.Print "? Sorgular oluşturuldu (12 sorgu - Access uyumlu)"
    Set db = Nothing
End Sub


