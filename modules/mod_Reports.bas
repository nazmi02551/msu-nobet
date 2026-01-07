Attribute VB_Name = "mod_Reports"
Option Compare Database
Option Explicit

' === MOD_REPORTS - 12 FONKSIYON ===

Public Sub Rapor_AylikNobetListesi_Olustur()
    ' Eski çağrılar için: Hem tablo hem takvim raporunu oluştur
    Call Rapor_AylikNobetListesiTablo_Olustur
    Call Rapor_AylikNobetListesiTakvim_Olustur
End Sub

Private Sub Rapor_AylikNobetPlaniToplu_Olustur()
    Dim rName As String: rName = "rptAylikNobetListesiTablo"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_AylikNobetListesiTablo_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "AYLIK NÖBET LİSTESİ (TABLO)"
    rpt.Width = 20000
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 18000, 500)
    ctl.Caption = "AYLIK NÖBET LİSTESİ (TABLO) - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    ' Tablo başlıkları
    Dim x As Long: x = 500
    Dim sql As String: sql = "SELECT p.Ad & ' ' & p.Soyad AS Personel, p.Sinif, r.RutbeAdi, t.TipAdi AS NobetTipi"
    Dim j As Integer
    For j = 1 To 31
        sql = sql & ", Max(IIf(Day(n.NobetTarihi)=" & j & ", 'X', Null)) AS Gun" & j
    Next j
    sql = sql & " FROM ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) "
    sql = sql & " LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) "
    sql = sql & " LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID "
    sql = sql & " WHERE p.Aktif=-1 AND Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) "
    sql = sql & " GROUP BY p.Ad, p.Soyad, p.Sinif, r.RutbeAdi, t.TipAdi "
    sql = sql & " ORDER BY r.RutbeAdi, p.Ad, p.Soyad, t.TipAdi"
    rpt.RecordSource = sql
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 28000, 500)
    ctl.Caption = "AYLIK NÖBET PLANI - TOPLU ÇIKTI - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(76,175,80): ctl.TextAlign = 2
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2500, 400): ctl.Caption = "Personel": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1000, 400): ctl.Caption = "Sınıf": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Rütbe": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2000, 400): ctl.Caption = "Nöbet Tipi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2000
    Dim i As Integer
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 700, 400)
        ctl.Caption = CStr(i)
        ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(245,245,245)
        x = x + 700
    Next i
    x = 500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2500, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 10: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1000, 400): ctl.name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtRutbe": ctl.ControlSource = "RutbeAdi": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2000, 400): ctl.name = "txtNobetTipi": ctl.ControlSource = "NobetTipi": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2000
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 700, 400)
        ctl.name = "txtGun" & i
        ctl.ControlSource = "=[Gun" & i & "]"
        ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(220,220,220): ctl.BorderWidth = 1
        x = x + 700
    Next i
    rpt.Section(acDetail).Height = 900
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptAylikNobetPlaniToplu (Excel/PDF toplu çıktı) oluşturuldu"
End Sub

Private Sub Rapor_NobetDagilimAnalizi_Olustur()
    Dim rName As String: rName = "rptNobetDagilimAnalizi"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_NobetDagilimAnalizi_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "NÖBET DAĞILIM ANALİZİ"
    rpt.Width = 20000
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 18000, 500)
    ctl.Caption = "NÖBET DAĞILIM ANALİZİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    ' Tablo başlıkları
    Dim x As Long: x = 500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2500, 400): ctl.Caption = "Personel": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1000, 400): ctl.Caption = "Sınıf": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Rütbe": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Toplam": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Hafta İçi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Hafta Sonu": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Resmi Tatil": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "% Hafta İçi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "% Hafta Sonu": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "% Resmi Tatil": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    ' Kayıt kaynağı
    rpt.RecordSource = "SELECT p.Ad & ' ' & p.Soyad AS Personel, p.Sinif, r.RutbeAdi, " & _
        "Nz(SUM(IIf(n.Durum='Tamamlandı',1,0)),0) AS Toplam, " & _
        "Nz(SUM(IIf(n.HaftaSonuMu=0 AND n.Durum='Tamamlandı',1,0)),0) AS HaftaIci, " & _
        "Nz(SUM(IIf(n.HaftaSonuMu=-1 AND n.Durum='Tamamlandı',1,0)),0) AS HaftaSonu, " & _
        "Nz(SUM(IIf(t.ResmiTatildeNobetVar=-1 AND n.Durum='Tamamlandı',1,0)),0) AS ResmiTatil, " & _
        "Format(Nz(SUM(IIf(n.HaftaSonuMu=0 AND n.Durum='Tamamlandı',1,0)),0)/IIf(SUM(IIf(n.Durum='Tamamlandı',1,0))=0,1,SUM(IIf(n.Durum='Tamamlandı',1,0))),'0.0%') AS OranHaftaIci, " & _
        "Format(Nz(SUM(IIf(n.HaftaSonuMu=-1 AND n.Durum='Tamamlandı',1,0)),0)/IIf(SUM(IIf(n.Durum='Tamamlandı',1,0))=0,1,SUM(IIf(n.Durum='Tamamlandı',1,0))),'0.0%') AS OranHaftaSonu, " & _
        "Format(Nz(SUM(IIf(t.ResmiTatildeNobetVar=-1 AND n.Durum='Tamamlandı',1,0)),0)/IIf(SUM(IIf(n.Durum='Tamamlandı',1,0))=0,1,SUM(IIf(n.Durum='Tamamlandı',1,0))),'0.0%') AS OranResmiTatil " & _
        "FROM ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID " & _
        "WHERE p.Aktif=-1 AND Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) " & _
        "GROUP BY p.Ad, p.Soyad, p.Sinif, r.RutbeAdi " & _
        "ORDER BY r.RutbeAdi, p.Ad, p.Soyad"
    ' Detay satırı
    x = 500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2500, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1000, 400): ctl.name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtRutbe": ctl.ControlSource = "RutbeAdi": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtToplam": ctl.ControlSource = "Toplam": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtHaftaIci": ctl.ControlSource = "HaftaIci": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtHaftaSonu": ctl.ControlSource = "HaftaSonu": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtResmiTatil": ctl.ControlSource = "ResmiTatil": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtOranHaftaIci": ctl.ControlSource = "OranHaftaIci": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtOranHaftaSonu": ctl.ControlSource = "OranHaftaSonu": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtOranResmiTatil": ctl.ControlSource = "OranResmiTatil": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    rpt.Section(acDetail).Height = 900
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 19000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptNobetDagilimAnalizi (modern tablo) oluşturuldu"
End Sub

Private Sub Rapor_AylikNobetListesiTakvim_Olustur()
    Dim rName As String: rName = "rptAylikNobetListesiTakvim"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_AylikNobetListesiTakvim_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "AYLIK NÖBET TAKVİMİ"
    rpt.Width = 28000
    rpt.RecordSource = "SELECT t.TipAdi AS NobetGrubu, Day(n.NobetTarihi) AS Gun, n.NobetTarihi, " & _
        "IIf(n.PersonelID IS NULL, 'RESMİ TATİL', Nz(p.Sinif,'') & ' ' & Nz(r.RutbeAdi,'') & ' ' & p.Ad & ' ' & p.Soyad & ' - ' & Nz(p.GörevYeri,'')) AS PersonelBilgi " & _
        "FROM ((tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID) " & _
        "INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) " & _
        "LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID " & _
        "WHERE Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) " & _
        "ORDER BY t.TipAdi, n.NobetTarihi, p.Ad, p.Soyad"
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    Dim grpIdx As Long: grpIdx = CreateGroupLevel(rpt.name, "NobetGrubu", True, True)
    rpt.Section(acGroupLevel1Header).Height = 600
    Set ctl = CreateReportControl(rpt.name, acTextBox, acGroupLevel1Header, , , 500, 50, 8000, 500)
    ctl.name = "txtNobetGrubu": ctl.ControlSource = "NobetGrubu": ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(240,240,240): ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    rpt.Section(acDetail).Height = 700
    Dim i As Integer, xPos As Long
    xPos = 2000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 500, 0, 1400, 400): ctl.Caption = "Gün": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , xPos, 0, 800, 400)
        ctl.name = "lblGun" & i: ctl.Caption = i: ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
        xPos = xPos + 850
    Next i
    Dim yPos As Long: yPos = 450
    For i = 1 To 31
        xPos = 2000 + (i - 1) * 850
        Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , xPos, yPos, 800, 250)
        ctl.name = "txtGun" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[PersonelBilgi],Null)"
        ctl.FontSize = 9: ctl.TextAlign = 1: ctl.CanGrow = True: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    Next i
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 500, yPos, 1400, 250)
    ctl.name = "txtGunIsmi": ctl.ControlSource = "=Format([NobetTarihi],'dddd')": ctl.FontSize = 9: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 27000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptAylikNobetListesiTakvim (her nöbet tipi için tek takvim) oluşturuldu"
End Sub

Private Sub Rapor_BugunkuNobetciler_Olustur()
    Dim rName As String: rName = "rptBugunkuNobetciler"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_BugunkuNobetciler_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    rpt.Caption = "BUGÜNKÜ NÖBETÇİLER"
    rpt.Width = 3000
    rpt.Section(acReportHeader).Height = 600
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 0, 100, 3000, 400)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - " & Format(Date, "dd.mm.yyyy")
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    rpt.RecordSource = "SELECT p.Ad & ' ' & p.Soyad AS Personel, Nz(p.Sinif,'') AS Sinif, Nz(r.RutbeAdi,'') AS Rutbe, Nz(p.GörevYeri,'') AS GorevYeri, t.TipAdi AS NobetTipi FROM ((tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID) INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE n.NobetTarihi=Date() ORDER BY t.TipAdi, p.Ad, p.Soyad"
    rpt.Section(acPageHeader).Height = 400
    Dim x As Long: x = 0
    Set ctl = CreateReportControl(rpt.name, acLabel, acPageHeader, , , x, 0, 150, 350): ctl.Caption = "Sınıf": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 150
    Set ctl = CreateReportControl(rpt.name, acLabel, acPageHeader, , , x, 0, 150, 350): ctl.Caption = "Rütbe": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 150
    Set ctl = CreateReportControl(rpt.name, acLabel, acPageHeader, , , x, 0, 250, 350): ctl.Caption = "Ad Soyad": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 250
    Set ctl = CreateReportControl(rpt.name, acLabel, acPageHeader, , , x, 0, 300, 350): ctl.Caption = "Görev Yeri": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 300
    Set ctl = CreateReportControl(rpt.name, acLabel, acPageHeader, , , x, 0, 200, 350): ctl.Caption = "Nöbet Tipi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    rpt.Section(acDetail).Height = 400
    x = 0
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 0, 150, 400): ctl.name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 150
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 0, 150, 400): ctl.name = "txtRutbe": ctl.ControlSource = "Rutbe": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 150
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 0, 250, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 250
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 0, 300, 400): ctl.name = "txtGorevYeri": ctl.ControlSource = "GorevYeri": ctl.FontSize = 10: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 300
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 0, 200, 400): ctl.name = "txtNobetTipi": ctl.ControlSource = "NobetTipi": ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptBugunkuNobetciler (basitleştirilmiş, grupsuz) oluşturuldu"
End Sub

Private Sub Rapor_PersonelNobetIstatistik_Olustur()
    Dim rName As String: rName = "rptPersonelNobetIstatistik"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_PersonelNobetIstatistik_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "PERSONEL NÖBET İSTATİSTİKLERİ"
    rpt.Width = 20000
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 18000, 500)
    ctl.Caption = "PERSONEL NÖBET İSTATİSTİKLERİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    ' Tablo başlıkları
    Dim x As Long: x = 500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2500, 400): ctl.Caption = "Personel": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1000, 400): ctl.Caption = "Sınıf": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Rütbe": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Toplam": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Hafta İçi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Hafta Sonu": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Resmi Tatil": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Planlanan": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Onaylanan": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 1200, 400): ctl.Caption = "Puan": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    ' Detay satırı
    x = 500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2500, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1000, 400): ctl.name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtRutbe": ctl.ControlSource = "RutbeID": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtToplam": ctl.ControlSource = "ToplamNobet": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtHaftaIci": ctl.ControlSource = "HaftaIci": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtHaftaSonu": ctl.ControlSource = "HaftaSonu": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtResmiTatil": ctl.ControlSource = "ResmiTatil": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtPlanlanan": ctl.ControlSource = "Planlanan": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtOnaylanan": ctl.ControlSource = "Onaylanan": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 1200
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 1200, 400): ctl.name = "txtToplamPuan": ctl.ControlSource = "ToplamPuan": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    rpt.Section(acDetail).Height = 900
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 19000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptPersonelNobetIstatistik (modern tablo) oluşturuldu"
End Sub

Private Sub Rapor_PersonelNobetKarnesi_Olustur()
    Dim rName As String: rName = "rptPersonelNobetKarnesi"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_PersonelNobetKarnesi_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "PERSONEL NÖBET KARNESİ"
    rpt.Width = 24000
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 22000, 600)
    ctl.Caption = "PERSONEL NÖBET KARNESİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(76,175,80): ctl.TextAlign = 2
    ' Tablo başlıkları (günler)
    Dim i As Integer, xPos As Long
    xPos = 2500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 500, 0, 2000, 400): ctl.Caption = "Personel": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , xPos, 0, 600, 400)
        ctl.name = "lblGun" & i: ctl.Caption = i: ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
        xPos = xPos + 650
    Next i
    ' Kayıt kaynağı: Personel bazında aylık nöbet takvimi
    rpt.RecordSource = "SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS Personel, r.RutbeAdi, Day(n.NobetTarihi) AS Gun, t.TipAdi AS NobetTipi FROM ((tblPersonel p LEFT JOIN tblNobetler n ON p.PersonelID=n.PersonelID) LEFT JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) AND p.Aktif=-1 ORDER BY r.OncelikSirasi, p.Ad, p.Soyad, n.NobetTarihi"
    ' Detay satırı: Personel adı ve günler
    Dim yPos As Long: yPos = 450
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 500, yPos, 2000, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel & ' - ' & RutbeAdi": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    xPos = 2500
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , xPos, yPos, 600, 400)
        ctl.name = "txtGun" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[NobetTipi],Null)"
        ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
        xPos = xPos + 650
    Next i
    rpt.Section(acDetail).Height = 900
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 23000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptPersonelNobetKarnesi (modern tablo) oluşturuldu"
End Sub

Private Sub Rapor_IzinliGunlerListesi_Olustur()
    Dim rName As String: rName = "rptIzinliGunlerListesi"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_IzinliGunlerListesi_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    rpt.Caption = "İZİNLİ GÜNLER LİSTESİ"
    rpt.Width = 16000
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 14000, 500)
    ctl.Caption = "İZİNLİ GÜNLER LİSTESİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243): ctl.TextAlign = 2
    ' Tablo başlıkları
    Dim x As Long: x = 500
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 3000, 400): ctl.Caption = "Personel": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 3000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2000, 400): ctl.Caption = "Tarih": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 2000, 400): ctl.Caption = "İzin Tipi": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    x = x + 2000
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , x, 0, 6000, 400): ctl.Caption = "Açıklama": ctl.FontWeight = 700: ctl.TextAlign = 2: ctl.BackColor = RGB(230,230,230)
    ' Kayıt kaynağı
    rpt.RecordSource = "SELECT i.ID AS IzinID, p.Ad & ' ' & p.Soyad AS Personel, i.Tarih AS IzinTarihi, i.IzinTipi, i.Aciklama FROM tblYazilmayacaklar i INNER JOIN tblPersonel p ON i.PersonelID=p.PersonelID WHERE Month(i.Tarih)=Month(Date()) AND Year(i.Tarih)=Year(Date()) ORDER BY i.Tarih DESC"
    ' Detay satırı
    x = 500
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 3000, 400): ctl.name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 3000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2000, 400): ctl.name = "txtIzinTarihi": ctl.ControlSource = "IzinTarihi": ctl.Format = "Short Date": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 2000, 400): ctl.name = "txtIzinTipi": ctl.ControlSource = "IzinTipi": ctl.FontSize = 11: ctl.TextAlign = 2: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    x = x + 2000
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , x, 450, 6000, 400): ctl.name = "txtAciklama": ctl.ControlSource = "Aciklama": ctl.FontSize = 11: ctl.TextAlign = 1: ctl.BorderColor = RGB(200,200,200): ctl.BorderWidth = 1
    rpt.Section(acDetail).Height = 900
    rpt.Section(acGroupLevel1Footer).Height = 200
    Set ctl = CreateReportControl(rpt.name, acLine, acGroupLevel1Footer, , , 500, 100, 15000, 0): ctl.BorderColor = RGB(200,200,200)
    On Error Resume Next: DoCmd.Close acReport, rName, acSaveYes: On Error GoTo 0
    Debug.Print "  rptIzinliGunlerListesi (modern tablo) oluşturuldu"
End Sub

Private Sub Rapor_NobetDegisimTalepleriOzeti_Olustur()
    Dim rName As String: rName = "rptNobetDegisimTalepleriOzeti"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_NobetDegisimTalepleriOzeti_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    rpt.Caption = "NÖBET DEĞİŞİM TALEPLERİ ÖZETİ"
    rpt.Width = 20000
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rpt.name, acLabel, acReportHeader, , , 500, 200, 19000, 600)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ ÖZETİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(156, 39, 176): ctl.TextAlign = 2
    rpt.RecordSource = "SELECT t.TalepID, Format(t.TalepTarihi,'dd.mm.yyyy') AS TalepTarihi, Format(n.NobetTarihi,'dd.mm.yyyy') AS NobetTarihi, p1.Ad & ' ' & p1.Soyad AS TalepEden, p2.Ad & ' ' & p2.Soyad AS TalepEdilen, nt.TipAdi AS NobetTipi, t.OnayDurumu, t.KarsiTarafOnayDurumu, t.AdminOnayDurumu FROM ((((tblNobetDegisimTalepleri t INNER JOIN tblPersonel p1 ON t.TalepEdenPersonelID=p1.PersonelID) INNER JOIN tblPersonel p2 ON t.HedefPersonelID=p2.PersonelID) INNER JOIN tblNobetTipleri nt ON t.NobetTipiID=nt.NobetTipiID) LEFT JOIN tblNobetler n ON t.TalepEdenNobetID=n.NobetID) WHERE Month(t.TalepTarihi)=Month(Date()) AND Year(t.TalepTarihi)=Year(Date()) ORDER BY t.TalepTarihi DESC"
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 500, 0, 2000, 400): ctl.name = "txtTalepID": ctl.ControlSource = "TalepID": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 2600, 0, 2000, 400): ctl.name = "txtTalepTarihi": ctl.ControlSource = "TalepTarihi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 4700, 0, 2000, 400): ctl.name = "txtNobetTarihi": ctl.ControlSource = "NobetTarihi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 6800, 0, 3000, 400): ctl.name = "txtTalepEden": ctl.ControlSource = "TalepEden": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 9900, 0, 3000, 400): ctl.name = "txtTalepEdilen": ctl.ControlSource = "TalepEdilen": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 13000, 0, 2000, 400): ctl.name = "txtNobetTipi": ctl.ControlSource = "NobetTipi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 15100, 0, 1500, 400): ctl.name = "txtOnayDurumu": ctl.ControlSource = "OnayDurumu": ctl.FontSize = 9: ctl.ForeColor = RGB(0, 0, 0)
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 16700, 0, 1500, 400): ctl.name = "txtKarsiOnay": ctl.ControlSource = "KarsiTarafOnayDurumu": ctl.FontSize = 9
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  rptNobetDegisimTalepleriOzeti oluşturuldu"
End Sub

Private Sub Raporlari_Kur_Nobet_Tam()
    Debug.Print "Raporlar oluşturuluyor..."
    
    ' Yeni raporları çağır (gelişmiş tasarımlar)
    Call Rapor_BugunkuNobetciler_Olustur
    Call Rapor_AylikNobetListesi_Olustur
    Call Rapor_PersonelNobetKarnesi_Olustur
    Call Rapor_IzinliGunlerListesi_Olustur
    Call Rapor_NobetDegisimTalepleriOzeti_Olustur
    Call Rapor_HaftaSonuDagilimi_Olustur          ' YENİ
    Call Rapor_YillikNobetOzeti_Olustur            ' YENİ
    
    Debug.Print "? Raporlar oluşturuldu (7 yeni rapor)"
End Sub

Private Sub Rapor_HaftaSonuDagilimi_Olustur()
    ' Hafta sonu nöbetlerinin personel bazlı adil dağılımı raporu
    Dim rName As String: rName = "rptHaftaSonuDagilimi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    On Error Resume Next
    DoCmd.DeleteObject acReport, rName
    On Error GoTo 0
    Set rpt = CreateReport
    temp = rpt.name
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_HaftaSonuDagilimi_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "Hafta Sonu Nöbet Dağılımı"
    rpt.RecordSource = "SELECT p.Ad & ' ' & p.Soyad AS AdSoyad, " & _
                       "COUNT(*) AS ToplamNobet, " & _
                       "SUM(IIf(n.HaftaSonuMu, 1, 0)) AS HaftaSonuSayisi, " & _
                       "SUM(IIf(NOT n.HaftaSonuMu, 1, 0)) AS HaftaIciSayisi, " & _
                       "Format(SUM(IIf(n.HaftaSonuMu, 1, 0)) / COUNT(*), 'Percent') AS HaftaSonuOrani " & _
                       "FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID = p.PersonelID " & _
                       "WHERE Year(n.NobetTarihi) = Year(Date()) " & _
                       "GROUP BY p.Ad & ' ' & p.Soyad " & _
                       "ORDER BY HaftaSonuSayisi DESC"
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 8000, 500)
    ctl.Caption = "HAFTA SONU NÖBET DAĞILIMI ANALİZİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 750, 8000, 200)
    ctl.Caption = "Yıl: " & Year(Date)
    ctl.FontSize = 10
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 500, y, 2500, 300)
    ctl.Caption = "Ad Soyad": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3100, y, 1200, 300)
    ctl.ControlSource = "ToplamNobet": ctl.name = "txtToplam"
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 4400, y, 1200, 300)
    ctl.ControlSource = "HaftaSonuSayisi": ctl.name = "txtHS"
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5700, y, 1200, 300)
    ctl.ControlSource = "HaftaIciSayisi": ctl.name = "txtHI"
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 7000, y, 1500, 300)
    ctl.ControlSource = "HaftaSonuOrani": ctl.name = "txtOran": ctl.Format = "Percent"
    rpt.Section(acDetail).Height = 500
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptHaftaSonuDagilimi oluşturuldu"
End Sub

Private Sub Rapor_YillikNobetOzeti_Olustur()
    ' Yıllık nöbet özet raporu - aylar arası karşılaştırma
    Dim rName As String: rName = "rptYillikNobetOzeti"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    On Error Resume Next
    DoCmd.DeleteObject acReport, rName
    On Error GoTo 0
    Set rpt = CreateReport
    temp = rpt.name
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    ' Sağlam rapor açma: Reports ve AllReports ile kontrol, retry
    Dim retry As Integer: retry = 0
    Do While retry < 2
        If ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded) Then
            Set rpt = Reports(rName)
            Exit Do
        Else
            On Error Resume Next: DoCmd.OpenReport rName, acDesign: On Error GoTo 0
            retry = retry + 1
            DoEvents
        End If
    Loop
    If Not (ReportIsLoaded(rName) Or (CurrentProject.AllReports(rName).IsLoaded)) Then
        LogRuntimeError "Rapor_YillikNobetOzeti_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    rpt.Caption = "Yıllık Nöbet Özeti"
    rpt.RecordSource = "SELECT Format(n.NobetTarihi, 'MMMM') AS Ay, " & _
                       "Month(n.NobetTarihi) AS AyNo, " & _
                       "COUNT(*) AS ToplamNobet, " & _
                       "SUM(IIf(n.HaftaSonuMu, 1, 0)) AS HaftaSonuNobet, " & _
                       "COUNT(DISTINCT n.PersonelID) AS PersonelSayisi " & _
                       "FROM tblNobetler n " & _
                       "WHERE Year(n.NobetTarihi) = Year(Date()) " & _
                       "GROUP BY Month(n.NobetTarihi), Format(n.NobetTarihi, 'MMMM') " & _
                       "ORDER BY Month(n.NobetTarihi)"
    On Error Resume Next: DoCmd.RunCommand acCmdReportHdrFtr: On Error GoTo 0
    ' Header/Footer oluşturulduktan sonra section erişimi
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 8000, 500)
    ctl.Caption = "YILLIK NÖBET ÖZETİ - " & Year(Date)
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.TextAlign = 2
    ctl.BackColor = RGB(0, 150, 136): ctl.ForeColor = RGB(255, 255, 255)
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 2000, 300)
    ctl.ControlSource = "Ay": ctl.name = "txtAy": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 2600, y, 1200, 300)
    ctl.ControlSource = "ToplamNobet": ctl.name = "txtToplam": ctl.TextAlign = 2
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3900, y, 1200, 300)
    ctl.ControlSource = "HaftaSonuNobet": ctl.name = "txtHS": ctl.TextAlign = 2
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5200, y, 1200, 300)
    ctl.ControlSource = "PersonelSayisi": ctl.name = "txtPersonel": ctl.TextAlign = 2
    
    rpt.Section(acDetail).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptYillikNobetOzeti oluşturuldu"
End Sub


