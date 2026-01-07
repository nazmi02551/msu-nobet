Attribute VB_Name = "mod_Tables"
Option Compare Database
Option Explicit

' === MOD_TABLES - 2 FONKSIYON ===

Private Sub Tablo_Alanlari_Guncelle_V2()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim alanVar As Boolean
    
    On Error Resume Next
    Set db = CurrentDb
    
    Debug.Print "  V2 için tablo alanları güncelleniyor..."
    
    ' 1. tblNobetTipleri'ne DevamlıMı alanı ekle
    alanVar = False
    Set tdf = db.TableDefs("tblNobetTipleri")
    For Each fld In tdf.Fields
        If fld.name = "DevamlıMı" Then alanVar = True: Exit For
    Next fld
    
    If Not alanVar Then
        db.Execute "ALTER TABLE tblNobetTipleri ADD COLUMN DevamlıMı YESNO"
        db.Execute "UPDATE tblNobetTipleri SET DevamlıMı = 0"
        Debug.Print "    ? tblNobetTipleri.DevamlıMı eklendi"
    End If
    
    ' 2. tblNobetler'e ResmiTatilMi alanı ekle
    alanVar = False
    Set tdf = db.TableDefs("tblNobetler")
    For Each fld In tdf.Fields
        If fld.name = "ResmiTatilMi" Then alanVar = True: Exit For
    Next fld
    
    If Not alanVar Then
        db.Execute "ALTER TABLE tblNobetler ADD COLUMN ResmiTatilMi YESNO"
        db.Execute "UPDATE tblNobetler SET ResmiTatilMi = 0"
        Debug.Print "    ? tblNobetler.ResmiTatilMi eklendi"
    End If
    
    ' 3. tblPersonel'e Genel Puan Takibi alanları ekle (V3)
    Set tdf = db.TableDefs("tblPersonel")
    
    ' GenelPuan
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelPuan" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelPuan DOUBLE"
        db.Execute "UPDATE tblPersonel SET GenelPuan = 0"
        Debug.Print "    ? tblPersonel.GenelPuan eklendi"
    End If
    
    ' GenelHaftaIciPuan
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelHaftaIciPuan" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelHaftaIciPuan DOUBLE"
        db.Execute "UPDATE tblPersonel SET GenelHaftaIciPuan = 0"
        Debug.Print "    ? tblPersonel.GenelHaftaIciPuan eklendi"
    End If
    
    ' GenelHaftaSonuPuan
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelHaftaSonuPuan" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelHaftaSonuPuan DOUBLE"
        db.Execute "UPDATE tblPersonel SET GenelHaftaSonuPuan = 0"
        Debug.Print "    ? tblPersonel.GenelHaftaSonuPuan eklendi"
    End If
    
    ' GenelResmiTatilPuan
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelResmiTatilPuan" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelResmiTatilPuan DOUBLE"
        db.Execute "UPDATE tblPersonel SET GenelResmiTatilPuan = 0"
        Debug.Print "    ? tblPersonel.GenelResmiTatilPuan eklendi"
    End If
    
    ' GenelNobetSayisi
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelNobetSayisi" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelNobetSayisi INTEGER"
        db.Execute "UPDATE tblPersonel SET GenelNobetSayisi = 0"
        Debug.Print "    ? tblPersonel.GenelNobetSayisi eklendi"
    End If
    
    ' GenelHINobetSayisi
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelHINobetSayisi" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelHINobetSayisi INTEGER"
        db.Execute "UPDATE tblPersonel SET GenelHINobetSayisi = 0"
        Debug.Print "    ? tblPersonel.GenelHINobetSayisi eklendi"
    End If
    
    ' GenelHSNobetSayisi
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelHSNobetSayisi" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelHSNobetSayisi INTEGER"
        db.Execute "UPDATE tblPersonel SET GenelHSNobetSayisi = 0"
        Debug.Print "    ? tblPersonel.GenelHSNobetSayisi eklendi"
    End If
    
    ' GenelRTNobetSayisi
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "GenelRTNobetSayisi" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GenelRTNobetSayisi INTEGER"
        db.Execute "UPDATE tblPersonel SET GenelRTNobetSayisi = 0"
        Debug.Print "    ? tblPersonel.GenelRTNobetSayisi eklendi"
    End If
    
    ' PuanGuncellemeTarihi
    alanVar = False
    For Each fld In tdf.Fields
        If fld.name = "PuanGuncellemeTarihi" Then alanVar = True: Exit For
    Next fld
    If Not alanVar Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN PuanGuncellemeTarihi DATETIME"
        Debug.Print "    ? tblPersonel.PuanGuncellemeTarihi eklendi"
    End If
    
    Set tdf = Nothing
    Set db = Nothing
End Sub

Private Sub Rapor_AylikNobetListesiTablo_Olustur()
    Dim rName As String: rName = "rptAylikNobetListesiTablo"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    If CurrentProject.AllReports(rName).IsLoaded Then
        Set rpt = Reports(rName)
    Else
        On Error Resume Next: DoCmd.OpenReport rName, acDesign: Set rpt = Reports(rName): If Err.Number <> 0 Then Exit Sub: On Error GoTo 0
    End If
    rpt.Caption = "AY YIL NÖBETLERİ"
    rpt.Width = 28000 ' Yatay A4
    ' Header/Footer
    DoCmd.RunCommand acCmdReportHdrFtr
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 27000, 600)
    ctl.Caption = "" & Format(Date, "mmmm yyyy") & " NÖBETLERİ"
    ctl.FontSize = 20: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    ' Kayıt kaynağı: Her nöbet tipi, o ayın tüm günleri ve personelleri
    rpt.RecordSource = "SELECT t.TipAdi AS NobetTipi, n.NobetTarihi, Nz(p.Sinif,'') AS Sinif, Nz(r.RutbeAdi,'') AS Rutbe, p.Ad & ' ' & p.Soyad AS AdSoyad, Nz(p.GörevYeri,'') AS GorevYeri " & _
        "FROM ((tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID) " & _
        "INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) " & _
        "LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID " & _
        "WHERE Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) " & _
        "ORDER BY t.TipAdi, n.NobetTarihi, p.Ad, p.Soyad"
    ' Nöbet tipi başlıkları (yan yana)
    Dim x As Long: x = 500
    Dim colW As Long: colW = 4000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, colW, 400): ctl.Caption = "Nöbet Tipi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + colW
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1800, 400): ctl.Caption = "Tarih": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1800
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Sınıf": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Rütbe": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2200, 400): ctl.Caption = "Ad Soyad": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2200, 400): ctl.Caption = "Görev Yeri": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    ' Detay satırı: Nöbet tipi, Tarih, Sınıf, Rütbe, Ad Soyad, Görev Yeri
    x = 500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, colW, 400): ctl.name = "txtNobetTipi": ctl.ControlSource = "NobetTipi": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + colW
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1800, 400): ctl.name = "txtTarih": ctl.ControlSource = "NobetTarihi": ctl.Format = "Short Date": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1800
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtRutbe": ctl.ControlSource = "Rutbe": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2200, 400): ctl.name = "txtAdSoyad": ctl.ControlSource = "AdSoyad": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2200, 400): ctl.name = "txtGorevYeri": ctl.ControlSource = "GorevYeri": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    ' Çizgi
    rpt.Section(acDetail).Height = 900
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 27000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptAylikNobetListesiTablo (excel benzeri, yatay A4) oluşturuldu"
End Sub


