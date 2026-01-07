' ============================================================================================
' GLOBAL DEĞİŞKENLER - Oturum Bilgileri
' ============================================================================================
Public gKullaniciID As Long
Public gPersonelID As Long
Public gKullaniciAdi As String
Public gAdSoyad As String
Public gRol As String

' V2 - Type Tanımları (Weighted Planning için)
Type PersonelAgirlik
    PersonelID As Long
    Agirlik As Double
End Type

' Simple runtime logger for capturing errors during report/form operations
Public Sub LogRuntimeError(proc As String, errNum As Long, errDesc As String)
    On Error Resume Next
    Dim fnum As Integer: fnum = FreeFile
    Dim path As String
    path = CurrentProject.Path & "\" & "runtime-errors.log"
    Open path For Append As #fnum
    Print #fnum, Now & " | " & proc & " | Err=" & errNum & " | " & errDesc
    Close #fnum
    On Error GoTo 0
End Sub

' Check whether a report with given name exists in the project
Public Function ReportInAllReports(name As String) As Boolean
    On Error Resume Next
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllReports
        If obj.Name = name Then
            ReportInAllReports = True
            Exit Function
        End If
    Next
    ReportInAllReports = False
    On Error GoTo 0
End Function

' Ensure known report exists; for missing known reports attempt to recreate
Public Sub EnsureReportExists(raporAdi As String)
    On Error Resume Next
    If ReportInAllReports(raporAdi) Then Exit Sub
    Select Case raporAdi
        Case "rptBugunkuNobetciler"
            Call Rapor_BugunkuNobetciler_Olustur
        Case "rptAylikNobetListesi"
            Call Rapor_AylikNobetListesi_Olustur
        Case Else
            LogRuntimeError "EnsureReportExists", 0, "Unknown report not found: " & raporAdi
    End Select
    On Error GoTo 0
End Sub

'============================================================================================
' RAPOR: Aylık Nöbet Listesi (Gelişmiş)
'============================================================================================
Private Sub Rapor_AylikNobetListesi_Olustur()
    Dim rName As String: rName = "rptAylikNobetListesi"
    Dim rpt As Report
    Dim ctl As Control
    Dim temp As String
    On Error Resume Next
    DoCmd.DeleteObject acReport, rName
    On Error GoTo 0
    Set rpt = CreateReport
    temp = rpt.Name
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    If CurrentProject.AllReports(rName).IsLoaded Then
        Set rpt = Reports(rName)
    Else
        On Error Resume Next
        DoCmd.OpenReport rName, acDesign
        Set rpt = Reports(rName)
        If Err.Number <> 0 Then
            LogRuntimeError "Rapor_AylikNobetListesi_Olustur_OpenReport", Err.Number, Err.Description
            MsgBox "Rapor açılamadı: " & Err.Description, vbCritical
            Err.Clear
            Exit Sub
        End If
        On Error GoTo 0
    End If
    rpt.Caption = "AYLIK NÖBET LİSTESİ"
    rpt.Width = 28000
    rpt.Orientation = 2 ' A4 Yatay
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rpt.Name, acLabel, 1, , , 500, 200, 27000, 600)
    ctl.Caption = "AYLIK NÖBET LİSTESİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 20: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(33, 150, 243): ctl.TextAlign = 2
    ' Kayıt kaynağı: Seçili ay ve yıl için nöbetler, gruplara göre
    rpt.RecordSource = "SELECT t.TipAdi AS NobetGrubu, Day(n.NobetTarihi) AS Gun, n.NobetTarihi, p.Ad & ' ' & p.Soyad AS Personel, r.RutbeAdi FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) ORDER BY t.TipAdi, n.NobetTarihi"
    ' Grup başlığı: Nöbet grubu ismi
    Set ctl = CreateReportControl(rpt.Name, acTextBox, 2, , , 500, 0, 8000, 500)
    ctl.Name = "txtNobetGrubu"
    ctl.ControlSource = "NobetGrubu"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(240, 240, 240): ctl.BorderColor = RGB(200, 200, 200): ctl.BorderWidth = 1
    ' Detay: Gün sütunları (1-31)
    Dim i As Integer, xPos As Long
    xPos = 500
    For i = 1 To 31
        Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , xPos, 0, 800, 400)
        ctl.Name = "txtGun" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[Gun],Null)"
        ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BackColor = IIf(i Mod 7 = 1 Or i Mod 7 = 0, RGB(240, 240, 240), RGB(255, 255, 255))
        ' Personel alt satırı
        Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , xPos, 450, 800, 600)
        ctl.Name = "txtPersonel" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[Personel] & ' ' & [RutbeAdi],Null)"
        ctl.FontSize = 9: ctl.ForeColor = RGB(70, 70, 70)
        xPos = xPos + 850
        If i = 15 Then ' 2. satıra geç
            xPos = 500
        ElseIf i = 30 Then ' 3. satıra geç (varsa)
            xPos = 500
        End If
    Next i
    ' Group Footer ayırıcı
    rpt.GroupLevel(0).GroupFooter = True
    rpt.Section(4).Height = 400
    Set ctl = CreateReportControl(rpt.Name, acLine, 4, , , 500, 200, 27000, 0)
    ctl.BorderColor = RGB(200, 200, 200)
    On Error Resume Next
    DoCmd.Close acReport, rName, acSaveYes
    On Error GoTo 0
    Debug.Print "  rptAylikNobetListesi (yatay takvim) oluşturuldu"
End Sub

' RaporuAc_Filtreli ve RaporuPDFYap_Filtreli: frmRaporlar'dan filtreli rapor açma ve PDF'ye aktarma
Public Sub RaporuAc_Filtreli(raporAdi As String)
    On Error GoTo Err_Handle
    Dim yil As Variant, ay As Variant, nobetTipi As Variant, personel As Variant
    yil = Null: ay = Null: nobetTipi = Null: personel = Null
    If CurrentProject.AllForms("frmRaporlar").IsLoaded Then
        yil = Nz(Forms!frmRaporlar!cmbYil, Null)
        ay = Nz(Forms!frmRaporlar!cmbAy, Null)
        nobetTipi = Nz(Forms!frmRaporlar!cmbNobetTipi, Null)
        personel = Nz(Forms!frmRaporlar!cmbPersonel, Null)
    End If
    
    ' Bugünkü nöbetçiler için filtreleme yapma (tarihi sabit)
    If raporAdi = "rptBugunkuNobetciler" Then
        DoCmd.OpenReport raporAdi, acViewPreview
        Exit Sub
    End If
    
    Dim strFilter As String: strFilter = ""
    If Not IsNull(yil) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "Year(NobetTarihi)=" & yil
    End If
    If Not IsNull(ay) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "Month(NobetTarihi)=" & ay
    End If
    If Not IsNull(nobetTipi) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "NobetTipiID=" & nobetTipi
    End If
    If Not IsNull(personel) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "PersonelID=" & personel
    End If
    
    ' Ensure the report exists (try to create if missing)
    EnsureReportExists raporAdi
    If strFilter <> "" Then
        On Error GoTo Err_Handle
        DoCmd.OpenReport raporAdi, acViewPreview, , strFilter
    Else
        On Error GoTo Err_Handle
        DoCmd.OpenReport raporAdi, acViewPreview
    End If
    Exit Sub
Err_Handle:
    LogRuntimeError "RaporuAc_Filtreli", Err.Number, Err.Description
    MsgBox "Rapor açılırken hata: " & Err.Description, vbCritical
End Sub

Public Sub RaporuPDFYap_Filtreli(raporAdi As String)
    On Error GoTo Err_Handle
    Dim yil As Variant, ay As Variant, nobetTipi As Variant, personel As Variant
    yil = Null: ay = Null: nobetTipi = Null: personel = Null
    If CurrentProject.AllForms("frmRaporlar").IsLoaded Then
        yil = Nz(Forms!frmRaporlar!cmbYil, Null)
        ay = Nz(Forms!frmRaporlar!cmbAy, Null)
        nobetTipi = Nz(Forms!frmRaporlar!cmbNobetTipi, Null)
        personel = Nz(Forms!frmRaporlar!cmbPersonel, Null)
    End If
    
    ' Bugünkü nöbetçiler için filtreleme yapma (tarihi sabit)
    If raporAdi = "rptBugunkuNobetciler" Then
        Dim dosya As String
        dosya = CurrentProject.Path & "\" & raporAdi & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
        DoCmd.OpenReport raporAdi, acViewPreview
        DoCmd.OutputTo acOutputReport, raporAdi, acFormatPDF, dosya, True
        DoCmd.Close acReport, raporAdi
        MsgBox "PDF dosyası oluşturuldu: " & dosya, vbInformation
        Exit Sub
    End If
    
    Dim strFilter As String: strFilter = ""
    If Not IsNull(yil) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "Year(NobetTarihi)=" & yil
    End If
    If Not IsNull(ay) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "Month(NobetTarihi)=" & ay
    End If
    If Not IsNull(nobetTipi) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "NobetTipiID=" & nobetTipi
    End If
    If Not IsNull(personel) Then
        If strFilter <> "" Then strFilter = strFilter & " AND "
        strFilter = strFilter & "PersonelID=" & personel
    End If
    
    Dim dosyaAdi As String
    dosyaAdi = CurrentProject.Path & "\" & raporAdi & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    ' Ensure the report exists (try to create if missing)
    EnsureReportExists raporAdi
    If strFilter <> "" Then
        On Error GoTo Err_Handle
        DoCmd.OpenReport raporAdi, acViewPreview, , strFilter
    Else
        On Error GoTo Err_Handle
        DoCmd.OpenReport raporAdi, acViewPreview
    End If
    DoCmd.OutputTo acOutputReport, raporAdi, acFormatPDF, dosyaAdi, True
    DoCmd.Close acReport, raporAdi
    MsgBox "PDF dosyası oluşturuldu: " & dosyaAdi, vbInformation
    Exit Sub
Err_Handle:
    LogRuntimeError "RaporuPDFYap_Filtreli", Err.Number, Err.Description
    MsgBox "PDF aktarımında hata: " & Err.Description, vbCritical
End Sub
'============================================================================================
' RAPOR: Bugünkü Nöbetçiler (Gelişmiş)
'============================================================================================
Private Sub Rapor_BugunkuNobetciler_Olustur()
    Dim rName As String: rName = "rptBugunkuNobetciler"
    Dim rpt As Report
    Dim ctl As Control
    Dim temp As String
    
    On Error Resume Next
    DoCmd.DeleteObject acReport, rName
    On Error GoTo 0
    
    Set rpt = CreateReport
    temp = rpt.Name
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    
    ' Raporun yüklendiğinden emin ol (max 1 sn bekle)
    Dim t0 As Single: t0 = Timer
    Do While Not ReportIsLoaded(rName)
        DoEvents
        If Timer - t0 > 1 Then Exit Do
    Loop
    
    If ReportIsLoaded(rName) Then
        Set rpt = Reports(rName)
    Else
        LogRuntimeError "Rapor_BugunkuNobetciler_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If

    ' Başlık: Bugünün tarihi
    rpt.Caption = "BUGÜNKÜ NÖBETÇİLER"
    rpt.Width = 16000
    rpt.Section(acReportHeader).Height = 1200
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 15000, 600)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - " & Format(Date, "dd.mm.yyyy")
    ctl.FontSize = 20: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(33, 150, 243): ctl.TextAlign = 2
    
    ' Kayıt kaynağı: Bugünkü nöbetler, gruplara göre
    rpt.RecordSource = "SELECT t.TipAdi AS NobetGrubu, p.Ad & ' ' & p.Soyad AS Personel, p.Sinif, r.RutbeAdi, p.GörevYeri FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE n.NobetTarihi=Date() ORDER BY t.TipAdi, r.OncelikSirasi, p.Ad, p.Soyad"
    
    ' Grup başlığı: Nöbet grubu ismi
    Set ctl = CreateReportControl(rpt.Name, acTextBox, 2, , , 500, 0, 8000, 500)
    ctl.Name = "txtNobetGrubu"
    ctl.ControlSource = "NobetGrubu"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(240, 240, 240): ctl.BorderColor = RGB(200, 200, 200): ctl.BorderWidth = 1
    
    ' Detay: Personel bilgileri
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 700, 0, 4000, 400)
    ctl.Name = "txtPersonel"
    ctl.ControlSource = "Personel"
    ctl.FontSize = 12
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 4800, 0, 1500, 400)
    ctl.Name = "txtSinif"
    ctl.ControlSource = "Sinif"
    ctl.FontSize = 10: ctl.ForeColor = RGB(100, 100, 100)
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 6400, 0, 1800, 400)
    ctl.Name = "txtRutbe"
    ctl.ControlSource = "RutbeAdi"
    ctl.FontSize = 11
    
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 8300, 0, 3000, 400)
    ctl.Name = "txtGorevYeri"
    ctl.ControlSource = "GörevYeri"
    ctl.FontSize = 10: ctl.ForeColor = RGB(100, 100, 100)
    
    ' Group Footer ayırıcı
    rpt.GroupLevel(0).GroupFooter = True
    rpt.Section(4).Height = 400
    Set ctl = CreateReportControl(rpt.Name, acLine, 3, , , 500, 100, 15000, 0)
    ctl.BorderColor = RGB(200, 200, 200)
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ✓ rptBugunkuNobetciler (yeniden tasarlandı) oluşturuldu"

End Sub

' Bu fonksiyon Sub'ın içinden çıkarılıp dışına taşındı:
Public Function ReportIsLoaded(rName As String) As Boolean
    On Error Resume Next
    ReportIsLoaded = False
    Dim rpt As Object
    For Each rpt In Reports
        If rpt.Name = rName Then
            ReportIsLoaded = True
            Exit Function
        End If
    Next
    On Error GoTo 0
End Function
    ' Başlık: Bugünün tarihi
    rpt.Caption = "BUGÜNKÜ NÖBETÇİLER"
    rpt.Width = 16000
    rpt.Section(acReportHeader).Height = 1200
    Set ctl = CreateReportControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 15000, 600)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - " & Format(Date, "dd.mm.yyyy")
    ctl.FontSize = 20: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(33, 150, 243): ctl.TextAlign = 2
    ' Kayıt kaynağı: Bugünkü nöbetler, gruplara göre
    rpt.RecordSource = "SELECT t.TipAdi AS NobetGrubu, p.Ad & ' ' & p.Soyad AS Personel, p.Sinif, r.RutbeAdi, p.GörevYeri FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE n.NobetTarihi=Date() ORDER BY t.TipAdi, r.OncelikSirasi, p.Ad, p.Soyad"
    ' Grup başlığı: Nöbet grubu ismi
    Set ctl = CreateReportControl(rpt.Name, acTextBox, 2, , , 500, 0, 8000, 500)
    ctl.Name = "txtNobetGrubu"
    ctl.ControlSource = "NobetGrubu"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(240, 240, 240): ctl.BorderColor = RGB(200, 200, 200): ctl.BorderWidth = 1
    ' Detay: Personel bilgileri
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 700, 0, 4000, 400)
    ctl.Name = "txtPersonel"
    ctl.ControlSource = "Personel"
    ctl.FontSize = 12
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 4800, 0, 1500, 400)
    ctl.Name = "txtSinif"
    ctl.ControlSource = "Sinif"
    ctl.FontSize = 10: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 6400, 0, 1800, 400)
    ctl.Name = "txtRutbe"
    ctl.ControlSource = "RutbeAdi"
    ctl.FontSize = 11
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 8300, 0, 3000, 400)
    ctl.Name = "txtGorevYeri"
    ctl.ControlSource = "GörevYeri"
    ctl.FontSize = 10: ctl.ForeColor = RGB(100, 100, 100)
    ' Group Footer ayırıcı
    rpt.GroupLevel(0).GroupFooter = True
    rpt.Section(4).Height = 400
    Set ctl = CreateReportControl(rpt.Name, acLine, 3, , , 500, 100, 15000, 0)
    ctl.BorderColor = RGB(200, 200, 200)
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ✓ rptBugunkuNobetciler (yeniden tasarlandı) oluşturuldu"
End Sub
'' Nöbet Değişim Admin Onay Formu
Private Sub Form_NobetDegisimAdminOnay_Yap()
    Dim fName As String: fName = "frmNobetDegisimAdminOnay"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    frm.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ADMIN ONAY)"
    frm.Width = 11000
    frm.Section(acDetail).Height = 5000
    frm.AutoCenter = True
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)
    ' Header
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 200, 10000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ADMIN ONAY)"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talepler Listesi
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 1000, 10000, 2500)
    ctl.Name = "lstTalepler"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT TalepID, NobetTarihi, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=TalepEdenID) AS TalepEden, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=TalepEdilenID) AS TalepEdilen, Aciklama FROM tblNobetDegisimTalepleri WHERE Durum='Bekliyor - Admin Onayı' AND Year(NobetTarihi)=Year(Date()) AND Month(NobetTarihi)=Month(Date()) ORDER BY NobetTarihi"
    ctl.ColumnCount = 5: ctl.ColumnWidths = "0;2.5cm;2.5cm;2.5cm;2.5cm"
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 3700, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 2500, 3700, 7000, 350)
    ctl.Name = "txtAciklama"
    ctl.Enabled = False
    ' Yeni Talep Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 500, 4300, 2000, 600)
    ctl.Name = "btnYeniTalepOlustur"
    ctl.Caption = "YENİ TALEP"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Onayla Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2500, 4300, 2000, 600)
    ctl.Name = "btnOnayla"
    ctl.Caption = "ONAYLA"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Reddet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 4700, 4300, 2000, 600)
    ctl.Name = "btnReddet"
    ctl.Caption = "REDDET"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 6900, 4300, 2000, 600)
    ctl.Name = "btnKapat"
    ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub lstTalepler_AfterUpdate()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT Aciklama FROM tblNobetDegisimTalepleri WHERE TalepID="" & Me.lstTalepler.Column(0))" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then Me.txtAciklama = rs!Aciklama Else Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing: Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYeniTalepOlustur_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepOlustur""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnOnayla_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then MsgBox ""Talep seçiniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Dim talepID As Long: talepID = Me.lstTalepler.Column(0)" & vbCrLf
    strCode = strCode & "    ' Talep bilgilerini al" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT TalepEdenID, TalepEdilenID, NobetTarihi FROM tblNobetDegisimTalepleri WHERE TalepID="" & talepID)" & vbCrLf
    strCode = strCode & "    If rs.EOF Then MsgBox ""Talep bulunamadı!"", vbCritical: rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim pA As Long, pB As Long, t As Date" & vbCrLf
    strCode = strCode & "    pA = rs!TalepEdenID: pB = rs!TalepEdilenID: t = rs!NobetTarihi" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing" & vbCrLf
    strCode = strCode & "    ' Nöbetleri değiştir" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & pB & "" WHERE PersonelID="" & pA & "" AND NobetTarihi=#"" & Format(t, ""mm/dd/yyyy"") & ""#""" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & pA & "" WHERE PersonelID="" & pB & "" AND NobetTarihi=#"" & Format(t, ""mm/dd/yyyy"") & ""#""" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET Durum='Onaylandı', OnaylayanID="" & gKullaniciID & "", OnayTarihi=Now() WHERE TalepID="" & talepID""" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbet değişimi başarıyla tamamlandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.lstTalepler.Requery: Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnReddet_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then MsgBox ""Talep seçiniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim neden As String: neden = InputBox(""Red nedeni giriniz:"")" & vbCrLf
    strCode = strCode & "    If neden = """" Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET Durum='Reddedildi', RedNedeni='"" & Replace(neden, ""'"", ""''"") & ""', OnaylayanID="" & gKullaniciID & "", OnayTarihi=Now() WHERE TalepID="" & Me.lstTalepler.Column(0)""" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""Talep reddedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.lstTalepler.Requery: Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  frmNobetDegisimAdminOnay oluşturuldu"
End Sub
'' Nöbet Değişim Onay Formu (Personel B)
Private Sub Form_NobetDegisimOnayla_Yap()
    Dim fName As String: fName = "frmNobetDegisimOnayla"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    frm.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ONAY/RED)"
    frm.Width = 11000
    frm.Section(acDetail).Height = 5000
    frm.AutoCenter = True
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)
    ' Header
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(33, 150, 243)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 200, 10000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ONAY/RED)"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talepler Listesi
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 1000, 10000, 2500)
    ctl.Name = "lstTalepler"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT TalepID, NobetTarihi, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=TalepEdenID) AS TalepEden, Aciklama FROM tblNobetDegisimTalepleri WHERE TalepEdilenID=" & gPersonelID & " AND Durum='Bekliyor - Karşı Taraf Onayı' AND Year(NobetTarihi)=Year(Date()) AND Month(NobetTarihi)=Month(Date()) ORDER BY NobetTarihi"
    ctl.ColumnCount = 4: ctl.ColumnWidths = "0;3cm;4cm;4cm"
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 3700, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 2500, 3700, 7000, 350)
    ctl.Name = "txtAciklama"
    ctl.Enabled = False
    ' Onayla Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2500, 4300, 2000, 600)
    ctl.Name = "btnOnayla"
    ctl.Caption = "ONAYLA"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Reddet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 4700, 4300, 2000, 600)
    ctl.Name = "btnReddet"
    ctl.Caption = "REDDET"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 6900, 4300, 2000, 600)
    ctl.Name = "btnKapat"
    ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing: Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""Talep onaylandı, admin onayına gönderildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.lstTalepler.Requery: Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnReddet_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then MsgBox ""Talep seçiniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim neden As String: neden = InputBox(""Red nedeni giriniz:"")" & vbCrLf
    strCode = strCode & "    If neden = """" Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET Durum='Reddedildi', RedNedeni='"" & Replace(neden, ""'"", ""''"") & ""', OnaylayanID="" & gPersonelID & "", OnayTarihi=Now() WHERE TalepID="" & Me.lstTalepler.Column(0)""" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""Talep reddedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.lstTalepler.Requery: Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  frmNobetDegisimOnayla oluşturuldu"
End Sub

'============================================================================================
' RAPOR: Personel Bazlı Nöbet İstatistikleri
'============================================================================================
Private Sub Rapor_PersonelNobetIstatistik_Olustur()
    Dim rName As String: rName = "rptPersonelNobetIstatistik"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.Name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    rpt.Caption = "PERSONEL NÖBET İSTATİSTİKLERİ"
    rpt.Width = 18000: rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 12000, 500)
    ctl.Caption = "PERSONEL NÖBET İSTATİSTİKLERİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243)
    rpt.RecordSource = "SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS Personel, p.Sinif, p.RutbeID, Nz(pu.ToplamNobetSayisi,0) AS ToplamNobet, Nz(pu.HaftaIciNobetSayisi,0) AS HaftaIci, Nz(pu.HaftaSonuNobetSayisi,0) AS HaftaSonu, Nz(pu.ResmiTatilNobetSayisi,0) AS ResmiTatil, Nz(pu.PlanlananNobetSayisi,0) AS Planlanan, Nz(pu.OnaylananNobetSayisi,0) AS Onaylanan, Nz(pu.ToplamPuan,0) AS ToplamPuan FROM tblPersonel p LEFT JOIN tblPersonelNobetPuanlari pu ON p.PersonelID=pu.PersonelID AND pu.Yil=Year(Date()) AND pu.Ay=Month(Date()) WHERE p.Aktif=-1 ORDER BY p.Ad, p.Soyad"
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 500, 0, 3000, 400): ctl.Name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 3600, 0, 1200, 400): ctl.Name = "txtSinif": ctl.ControlSource = "Sinif": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 4900, 0, 1200, 400): ctl.Name = "txtRutbe": ctl.ControlSource = "RutbeID": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 6200, 0, 1200, 400): ctl.Name = "txtToplam": ctl.ControlSource = "ToplamNobet": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 7500, 0, 1200, 400): ctl.Name = "txtHaftaIci": ctl.ControlSource = "HaftaIci": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 8800, 0, 1200, 400): ctl.Name = "txtHaftaSonu": ctl.ControlSource = "HaftaSonu": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 10100, 0, 1200, 400): ctl.Name = "txtResmiTatil": ctl.ControlSource = "ResmiTatil": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 11400, 0, 1200, 400): ctl.Name = "txtPlanlanan": ctl.ControlSource = "Planlanan": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 12700, 0, 1200, 400): ctl.Name = "txtOnaylanan": ctl.ControlSource = "Onaylanan": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 14000, 0, 1200, 400): ctl.Name = "txtToplamPuan": ctl.ControlSource = "ToplamPuan": ctl.FontSize = 11
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  rptPersonelNobetIstatistik oluşturuldu"
End Sub

'============================================================================================
' RAPOR: Personel Nöbet Karnesi (Aylık Takvim Görünümü)
'============================================================================================
Private Sub Rapor_PersonelNobetKarnesi_Olustur()
    Dim rName As String: rName = "rptPersonelNobetKarnesi"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.Name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    rpt.Caption = "PERSONEL NÖBET KARNESİ"
    rpt.Width = 24000: rpt.Orientation = 2 ' A4 Yatay
    rpt.Section(acReportHeader).Height = 1200
    Set ctl = CreateControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 23000, 600)
    ctl.Caption = "PERSONEL NÖBET KARNESİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 20: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(76, 175, 80): ctl.TextAlign = 2
    ' Kayıt kaynağı: Personel bazında aylık nöbet takvimi
    rpt.RecordSource = "SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS Personel, r.RutbeAdi, Day(n.NobetTarihi) AS Gun, t.TipAdi AS NobetTipi FROM tblPersonel p LEFT JOIN (tblNobetler n INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) ON p.PersonelID=n.PersonelID WHERE Month(n.NobetTarihi)=Month(Date()) AND Year(n.NobetTarihi)=Year(Date()) AND p.Aktif=True ORDER BY r.OncelikSirasi, p.Ad, p.Soyad, n.NobetTarihi"
    ' Grup başlığı: Personel adı ve rütbesi
    Set ctl = CreateControl(rpt.Name, acTextBox, acGroupHeader + 1, , , 500, 0, 8000, 500)
    ctl.Name = "txtPersonel"
    ctl.ControlSource = "Personel & ' - ' & RutbeAdi"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(245, 245, 245): ctl.BorderColor = RGB(200, 200, 200): ctl.BorderWidth = 1
    ' Detay: Gün sütunları (1-31)
    Dim i As Integer, xPos As Long
    xPos = 500
    For i = 1 To 31
        Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , xPos, 0, 700, 400)
        ctl.Name = "txtGun" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[Gun],Null)"
        ctl.FontSize = 10: ctl.TextAlign = 2: ctl.BackColor = IIf(Weekday(DateSerial(Year(Date), Month(Date), i), vbMonday) > 5, RGB(255, 235, 235), RGB(255, 255, 255))
        ' Nöbet tipi alt satırı
        Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , xPos, 450, 700, 600)
        ctl.Name = "txtTip" & i
        ctl.ControlSource = "=IIf([Gun]=" & i & ",[NobetTipi],Null)"
        ctl.FontSize = 8: ctl.ForeColor = RGB(70, 70, 70)
        xPos = xPos + 750
        If i = 15 Then xPos = 500
        If i = 30 Then xPos = 500
    Next i
    rpt.GroupLevel(0).GroupFooter = True
    rpt.Section(4).Height = 400
    Set ctl = CreateControl(rpt.Name, acLine, 4, , , 500, 100, 23000, 0)
    ctl.BorderColor = RGB(200, 200, 200)
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  rptPersonelNobetKarnesi (aylık takvim) oluşturuldu"
End Sub

'============================================================================================
' RAPOR: İzinli Günler Listesi
'============================================================================================
Private Sub Rapor_IzinliGunlerListesi_Olustur()
    Dim rName As String: rName = "rptIzinliGunlerListesi"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.Name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    rpt.Caption = "İZİNLİ GÜNLER LİSTESİ"
    rpt.Width = 16000
    rpt.Section(acReportHeader).Height = 900
    Set ctl = CreateControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 10000, 500)
    ctl.Caption = "İZİNLİ GÜNLER LİSTESİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.ForeColor = RGB(255,255,255): ctl.BackColor = RGB(33,150,243)
    rpt.RecordSource = "SELECT i.IzinID, p.Ad & ' ' & p.Soyad AS Personel, i.IzinTarihi, i.IzinTipi, i.Aciklama FROM tblYazilmayacaklar i INNER JOIN tblPersonel p ON i.PersonelID=p.PersonelID WHERE Month(i.IzinTarihi)=Month(Date()) AND Year(i.IzinTarihi)=Year(Date()) ORDER BY i.IzinTarihi DESC"
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 500, 0, 3000, 400): ctl.Name = "txtPersonel": ctl.ControlSource = "Personel": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 3600, 0, 2000, 400): ctl.Name = "txtIzinTarihi": ctl.ControlSource = "IzinTarihi": ctl.Format = "Short Date": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 5700, 0, 2000, 400): ctl.Name = "txtIzinTipi": ctl.ControlSource = "IzinTipi": ctl.FontSize = 11
    Set ctl = CreateControl(rpt.Name, acTextBox, acDetail, , , 7800, 0, 4000, 400): ctl.Name = "txtAciklama": ctl.ControlSource = "Aciklama": ctl.FontSize = 11
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  rptIzinliGunlerListesi oluşturuldu"
End Sub

'============================================================================================
' RAPOR: Nöbet Değişim Talepleri Özeti
'============================================================================================
Private Sub Rapor_NobetDegisimTalepleriOzeti_Olustur()
    Dim rName As String: rName = "rptNobetDegisimTalepleriOzeti"
    Dim rpt As Report, ctl As Control, temp As String
    On Error Resume Next: DoCmd.DeleteObject acReport, rName: On Error GoTo 0
    Set rpt = CreateReport: temp = rpt.Name
    DoCmd.Save acReport, temp: DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp: DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    rpt.Caption = "NÖBET DEĞİŞİM TALEPLERİ ÖZETİ"
    rpt.Width = 20000
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rpt.Name, acLabel, acReportHeader, , , 500, 200, 19000, 600)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ ÖZETİ - " & Format(Date, "mmmm yyyy")
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackColor = RGB(156, 39, 176): ctl.TextAlign = 2
    rpt.RecordSource = "SELECT t.TalepID, Format(t.TalepTarihi,'dd.mm.yyyy') AS TalepTarihi, Format(t.NobetTarihi,'dd.mm.yyyy') AS NobetTarihi, p1.Ad & ' ' & p1.Soyad AS TalepEden, p2.Ad & ' ' & p2.Soyad AS TalepEdilen, nt.TipAdi AS NobetTipi, t.OnayDurumu AS OnayDurumu, t.KarsiTarafOnayDurumu AS KarsiTarafOnayDurumu, t.AdminOnayDurumu AS AdminOnayDurumu FROM tblNobetDegisimTalepleri t INNER JOIN tblPersonel p1 ON t.TalepEdenPersonelID=p1.PersonelID INNER JOIN tblPersonel p2 ON t.TalepEdilenPersonelID=p2.PersonelID INNER JOIN tblNobetTipleri nt ON t.NobetTipiID=nt.NobetTipiID WHERE Month(t.TalepTarihi)=Month(Date()) AND Year(t.TalepTarihi)=Year(Date()) ORDER BY t.TalepTarihi DESC"
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 500, 0, 2000, 400): ctl.Name = "txtTalepID": ctl.ControlSource = "TalepID": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 2600, 0, 2000, 400): ctl.Name = "txtTalepTarihi": ctl.ControlSource = "TalepTarihi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 4700, 0, 2000, 400): ctl.Name = "txtNobetTarihi": ctl.ControlSource = "NobetTarihi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 6800, 0, 3000, 400): ctl.Name = "txtTalepEden": ctl.ControlSource = "TalepEden": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 9900, 0, 3000, 400): ctl.Name = "txtTalepEdilen": ctl.ControlSource = "TalepEdilen": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 13000, 0, 2000, 400): ctl.Name = "txtNobetTipi": ctl.ControlSource = "NobetTipi": ctl.FontSize = 10
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 15100, 0, 1500, 400): ctl.Name = "txtOnayDurumu": ctl.ControlSource = "OnayDurumu": ctl.FontSize = 9: ctl.ForeColor = RGB(0, 0, 0)
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 16700, 0, 1500, 400): ctl.Name = "txtKarsiOnay": ctl.ControlSource = "KarsiTarafOnayDurumu": ctl.FontSize = 9
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  rptNobetDegisimTalepleriOzeti oluşturuldu"
End Sub

' Nöbet Değişim Talebi Oluşturma Formu
Private Sub Form_NobetDegisimTalepOlustur_Yap()
    Dim fName As String: fName = "frmNobetDegisimTalepOlustur"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    frm.Caption = "NÖBET DEĞİŞİM TALEBİ OLUŞTUR"
    frm.Width = 9000
    frm.Section(acDetail).Height = 3500
    frm.AutoCenter = True
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)
    ' Header
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(33, 150, 243)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 200, 8000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEBİ OLUŞTUR"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talep Edilen Tarih
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 800, 1000, 2000, 350)
    ctl.Caption = "Nöbet Tarihi:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3200, 1000, 2500, 350)
    ctl.Name = "txtNobetTarihi"
    ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    ' Karşı Taraf (Personel)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 800, 1600, 2000, 350)
    ctl.Caption = "Değişim Yapılacak Personel:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 3200, 1600, 4000, 350)
    ctl.Name = "cmbPersonel"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT p.PersonelID, p.Ad & ' ' & p.Soyad FROM tblPersonel p INNER JOIN tblNobetGruplari ng ON p.PersonelID=ng.PersonelID WHERE p.Aktif=-1 AND p.PersonelID<> " & gPersonelID & " AND ng.Yil=Year(Date()) AND ng.Ay=Month(Date()) ORDER BY p.Ad, p.Soyad"
    ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 800, 2200, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3200, 2200, 4000, 350)
    ctl.Name = "txtAciklama"
    ctl.ControlTipText = "İsteğe bağlı açıklama giriniz."
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 3200, 2800, 2000, 600)
    ctl.Name = "btnKaydet"
    ctl.Caption = "TALEP OLUŞTUR"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 5400, 2800, 1500, 600)
    ctl.Name = "btnKapat"
    ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtNobetTarihi) Or IsNull(Me.cmbPersonel) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tarih ve personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If Me.cmbPersonel = gPersonelID Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Kendinizle değişim talebi oluşturamazsınız!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If Me.txtNobetTarihi < Date Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Geçmiş bir tarih için talep oluşturulamaz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblNobetDegisimTalepleri (TalepEdenID, TalepEdilenID, NobetTarihi, Durum, Aciklama, OlusturmaTarihi) VALUES ("" & gPersonelID & "", "" & Me.cmbPersonel & "", #"" & Format(Me.txtNobetTarihi, ""mm\/dd\/yyyy"") & ""#, 'Bekliyor - Karşı Taraf Onayı', '"" & Nz(Me.txtAciklama, """") & ""', Now())""" & vbCrLf
    strCode = strCode & "    db.Execute sql" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""Talebiniz kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ✓ frmNobetDegisimTalepOlustur oluşturuldu"
End Sub
' MODÜL: mod_Nobet_Sistemi_Ultimate - TAM VERSİYON
' ============================================================================================
' ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ - ULTIMATE FULL EDITION
'
' msu-nobet1.bas + msu-nobet2.bas TAMAMEN BİRLEŞTİRİLDİ
' TÜM tablolar, formlar, raporlar, sorgular, ilişkiler ve test verileri EKSİKSİZ
'
' Özellikler:
' ? 15 Tablo + İlişkiler + İndeksler
' ? Real-time dashboard KPI'lar (6 kart)
' ? Takvim görünümü (aylık/haftalık/günlük)
' ? 17 Form (tüm detaylarıyla)
' ? 8 Rapor
' ? 12 Sorgu (Access uyumlu)
' ? Nöbet değişim talepleri + workflow
' ? Ardışık nöbet kontrolü
' ? Hafta sonu/hafta içi adalet analizi
' ? Personel aktif/pasif geçmişi
' ? Bildirim sistemi + push notification
' ? Rol bazlı form davranışları (Admin/Planlayıcı/Personel/Misafir)
' ? TC bazlı arama
' ? GörevYeri yönetimi
' ? Otomatik planlama algoritması
' ? Performans puanlama sistemi
' ? Test verileri (20 personel + 60 günlük plan)
' ============================================================================================


' ============================================================================================
' ANA KURULUM FONKSİYONU
' ============================================================================================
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

' ============================================================================================

' Create `frmManuelTasi` programmatically (call once to create form in design)
Private Sub Create_frmManuelTasi_Internal()
    Dim fName As String: fName = "frmManuelTasi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String

    Dim createdTemp As Boolean: createdTemp = False
    On Error GoTo ErrHandle
    Dim af As AccessObject
    For Each af In CurrentProject.AllForms
        If af.Name = fName Then
            Debug.Print "frmManuelTasi zaten mevcut — kalıcı form kullanılacak."
            Exit Sub
        End If
    Next af

    Set frm = CreateForm
    temp = frm.Name
    createdTemp = True
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    createdTemp = False
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)

    frm.Caption = "Manuel Nöbet Taşı"
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 600

    ' Kaynak combobox
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 1000, 1000, 7000, 500)
    ctl.Name = "cmbKaynak"
    ctl.ColumnCount = 2
    ctl.BoundColumn = 1

    ' Hedef combobox
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 1000, 1700, 7000, 500)
    ctl.Name = "cmbHedef"
    ctl.ColumnCount = 2
    ctl.BoundColumn = 1

    ' OK button
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 1000, 2400, 3000, 600)
    ctl.Name = "btnOK": ctl.Caption = "TAŞI"

    ' Cancel button
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 4200, 2400, 3000, 600)
    ctl.Name = "btnCancel": ctl.Caption = "İPTAL"

    ' Add module code
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Dim parts As Variant, tip As Long, yil As Long, ay As Long" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.OpenArgs) Then" & vbCrLf
    strCode = strCode & "        parts = Split(Me.OpenArgs, ""|"")" & vbCrLf
    strCode = strCode & "        tip = CLng(parts(0)): yil = CLng(parts(1)): ay = CLng(parts(2))" & vbCrLf
    strCode = strCode & "        Me.cmbKaynak.RowSourceType = ""Table/Query""" & vbCrLf
    strCode = strCode & "        Me.cmbHedef.RowSourceType = ""Table/Query""" & vbCrLf
    strCode = strCode & "        Me.cmbKaynak.RowSource = ""SELECT N.NobetID, Format(N.NobetTarihi, 'dd/mm/yyyy') & ' - ' & P.Ad & ' ' & P.Soyad AS Display FROM tblNobetler N INNER JOIN tblPersonel P ON N.PersonelID = P.PersonelID WHERE N.NobetTipiID = "" & tip & "" AND Year(N.NobetTarihi) = "" & yil & "" AND Month(N.NobetTarihi) = "" & ay & "" ORDER BY N.NobetTarihi""" & vbCrLf
    strCode = strCode & "        Me.cmbKaynak.ColumnCount = 2" & vbCrLf
    strCode = strCode & "        Me.cmbKaynak.ColumnWidths = ""0;4000""" & vbCrLf
    strCode = strCode & "        Me.cmbHedef.RowSource = Me.cmbKaynak.RowSource" & vbCrLf
    strCode = strCode & "        Me.cmbHedef.ColumnCount = 2" & vbCrLf
    strCode = strCode & "        Me.cmbHedef.ColumnWidths = ""0;4000""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnOK_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbKaynak) Or IsNull(Me.cmbHedef) Then MsgBox ""Lütfen iki nöbet seçin!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    If Me.cmbKaynak = Me.cmbHedef Then MsgBox ""Aynı nöbet seçilemez!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs1 As DAO.Recordset, rs2 As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs1 = db.OpenRecordset(""SELECT NobetID, PersonelID FROM tblNobetler WHERE NobetID="" & Me.cmbKaynak)" & vbCrLf
    strCode = strCode & "    Set rs2 = db.OpenRecordset(""SELECT NobetID, PersonelID FROM tblNobetler WHERE NobetID="" & Me.cmbHedef)" & vbCrLf
    strCode = strCode & "    If rs1.EOF Or rs2.EOF Then MsgBox ""Seçilen nöbetler bulunamadı."", vbExclamation: GoTo Cleanup" & vbCrLf
    strCode = strCode & "    Dim p1 As Long, p2 As Long" & vbCrLf
    strCode = strCode & "    p1 = rs1!PersonelID: p2 = rs2!PersonelID" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & p2 & "" WHERE NobetID="" & rs1!NobetID" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & p1 & "" WHERE NobetID="" & rs2!NobetID" & vbCrLf
    strCode = strCode & "    Call Performans_Puanlarini_Hesapla(Year(Date), Month(Date))" & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbetler değiştirildi."", vbInformation" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name, acSaveNo" & vbCrLf
    strCode = strCode & "Cleanup:" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If Not rs1 Is Nothing Then rs1.Close: Set rs1 = Nothing" & vbCrLf
    strCode = strCode & "    If Not rs2 Is Nothing Then rs2.Close: Set rs2 = Nothing" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnCancel_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name, acSaveNo" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf

    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmManuelTasi oluşturuldu"
    Exit Sub

ErrHandle:
    On Error Resume Next
    If createdTemp Then
        DoCmd.Close acForm, temp, acSaveNo
        DoCmd.DeleteObject acForm, temp
    End If
    MsgBox "frmManuelTasi oluşturulurken hata: " & Err.Description, vbCritical
    Debug.Print "Hata - Create_frmManuelTasi: " & Err.Description
    Exit Sub
End Sub

' TEMİZLİK FONKSİYONU - GÜNCELLENMİŞ
' ============================================================================================
Private Sub Tum_Nesneleri_Temizle()
    On Error Resume Next
    Dim i As Integer
    
    Debug.Print "Mevcut nesneler temizleniyor..."
    
    ' Açık formları kapat
    For i = Forms.Count - 1 To 0 Step -1
        DoCmd.Close acForm, Forms(i).Name, acSaveNo
        If Err.Number <> 0 Then
            LogRuntimeError "Tum_Nesneleri_Temizle_CloseForm", Err.Number, "i=" & i & " ErrDesc=" & Err.Description
            Err.Clear
        End If
    Next i
    
    ' Açık raporları kapat
    For i = Reports.Count - 1 To 0 Step -1
        DoCmd.Close acReport, Reports(i).Name, acSaveNo
        If Err.Number <> 0 Then
            LogRuntimeError "Tum_Nesneleri_Temizle_CloseReport", Err.Number, "i=" & i & " ErrDesc=" & Err.Description
            Err.Clear
        End If
    Next i
    
    ' Formları sil (genişletilmiş liste)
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
    Sil_Nesne "frmManuelNobetPlanlama", acForm
    Sil_Nesne "frmNobetOnaylama", acForm
    Sil_Nesne "frmNobetDegisimTalepleri", acForm
    Sil_Nesne "frmNobetDegisimTalepOlustur", acForm
    Sil_Nesne "frmKullaniciYonetimi", acForm
    Sil_Nesne "frmPersonelIzin", acForm
    Sil_Nesne "frmTatilGirisi", acForm
    Sil_Nesne "frmYazilmayacaklarYonetimi", acForm
    Sil_Nesne "frmRaporlar", acForm
    Sil_Nesne "frmBildirimler", acForm
    Sil_Nesne "frmSistemAyarlari", acForm
    Sil_Nesne "frmTakvimGorunumu", acForm
    Sil_Nesne "frmNobetCizelgeYazdirma", acForm
    Sil_Nesne "frmPersonelPerformansDetay", acForm
    Sil_Nesne "frmPersonelAktifPasifGecmis", acForm
    
    ' Raporları sil
    Sil_Nesne "rptGunlukNobetciListesi", acReport
    Sil_Nesne "rptAylikNobetListesi", acReport
    Sil_Nesne "rptPersonelPerformans", acReport
    Sil_Nesne "rptOnayBekleyenIslemler", acReport
    Sil_Nesne "rptNobetDagilimAnalizi", acReport
    Sil_Nesne "rptPersonelNobetKarnesi", acReport
    Sil_Nesne "rptNobetIstatistikleri", acReport
    Sil_Nesne "rptGrupDagilimi", acReport
    
    ' Sorguları sil (genişletilmiş liste)
    Sil_Nesne "qryRealTimeNobetDurumu", acQuery
    Sil_Nesne "qryYarinNobetOlanlar", acQuery
    Sil_Nesne "qryNobetAdaletiAnalizi", acQuery
    Sil_Nesne "qryPersonelNobetIstatistik", acQuery
    Sil_Nesne "qryAylikNobetDagilimi", acQuery
    Sil_Nesne "qryArdisikNobetKontrol", acQuery
    Sil_Nesne "qryPersonelNobetPerformans", acQuery
    Sil_Nesne "qryPersonelIzinleri", acQuery
    Sil_Nesne "qryPersonelNobetGecmisi", acQuery
    Sil_Nesne "qryBugununNobetcileri", acQuery
    Sil_Nesne "qryPersonelNobetDagilimi", acQuery
    Sil_Nesne "qryOkunmamisBildirimler", acQuery
    
    Debug.Print "Temizlik tamamlandı"
End Sub

Private Sub Sil_Nesne(Ad As String, Tur As AcObjectType)
    On Error Resume Next
    DoCmd.DeleteObject Tur, Ad
End Sub

' ============================================================================================
' VERİTABANI TABLOLARINI OLUŞTUR - TAM LİSTE
' ============================================================================================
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
        sql3 = sql3 & "GrupKisiSayisi INTEGER, Aciklama MEMO, "
        sql3 = sql3 & "Aktif YESNO, AktifDegisimTarihi DATETIME)"
        db.Execute sql3
        Debug.Print "  ? tblNobetTipleri oluşturuldu"
    End If
    
    ' 4. tblNobetGruplari - Aylık nöbet grupları
    If DCount("*", "MSysObjects", "Name='tblNobetGruplari' AND Type=1") = 0 Then
        sql4 = "CREATE TABLE tblNobetGruplari (GrupID COUNTER PRIMARY KEY, "
        sql4 = sql4 & "NobetTipiID LONG NOT NULL, PersonelID LONG NOT NULL, "
        sql4 = sql4 & "Yil INTEGER NOT NULL, Ay INTEGER NOT NULL, "
        sql4 = sql4 & "EklenmeTarihi DATETIME, EkleyenKullaniciID LONG)"
        db.Execute sql4
        Debug.Print "  ? tblNobetGruplari oluşturuldu"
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
    
    ' 9. tblPersonelNobetIstemedigiGunler - Personel tercih etmedikleri günler
    If DCount("*", "MSysObjects", "Name='tblPersonelNobetIstemedigiGunler' AND Type=1") = 0 Then
        sql9 = "CREATE TABLE tblPersonelNobetIstemedigiGunler (ID COUNTER PRIMARY KEY, "
        sql9 = sql9 & "PersonelID LONG NOT NULL, Gun INTEGER NOT NULL, "
        sql9 = sql9 & "Ay INTEGER, Yil INTEGER, NobetTipiID LONG, "
        sql9 = sql9 & "Aciklama TEXT(200), KayitTarihi DATETIME)"
        db.Execute sql9
        Debug.Print "  ? tblPersonelNobetIstemedigiGunler oluşturuldu"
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
                   "VALUES ('Varsayılan', False, 1, 'C:\Nobet_Yedekleri', 12, 1, True, 3, Now())"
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
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Yılbaşı', #01/01/2025#, True, True)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Ulusal Egemenlik ve Çocuk Bayramı', #04/23/2025#, True, True)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Emek ve Dayanışma Günü', #05/01/2025#, True, True)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Gençlik ve Spor Bayramı', #05/19/2025#, True, True)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Zafer Bayramı', #08/30/2025#, True, True)"
        db.Execute "INSERT INTO tblResmiTatiller (TatilAdi, TatilTarihi, YillikMi, Aktif) VALUES ('Cumhuriyet Bayramı', #10/29/2025#, True, True)"
        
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

' ============================================================================================
' V2 İÇİN TABLO ALAN GÜNCELLEMELERİ
' ============================================================================================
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
        If fld.Name = "DevamlıMı" Then alanVar = True: Exit For
    Next fld
    
    If Not alanVar Then
        db.Execute "ALTER TABLE tblNobetTipleri ADD COLUMN DevamlıMı YESNO"
        db.Execute "UPDATE tblNobetTipleri SET DevamlıMı = False"
        Debug.Print "    ? tblNobetTipleri.DevamlıMı eklendi"
    End If
    
    ' 2. tblNobetler'e ResmiTatilMi alanı ekle
    alanVar = False
    Set tdf = db.TableDefs("tblNobetler")
    For Each fld In tdf.Fields
        If fld.Name = "ResmiTatilMi" Then alanVar = True: Exit For
    Next fld
    
    If Not alanVar Then
        db.Execute "ALTER TABLE tblNobetler ADD COLUMN ResmiTatilMi YESNO"
        db.Execute "UPDATE tblNobetler SET ResmiTatilMi = False"
        Debug.Print "    ? tblNobetler.ResmiTatilMi eklendi"
    End If
    
    Set tdf = Nothing
    Set db = Nothing
End Sub

Private Sub Indeksler_Kur()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "İndeksler oluşturuluyor..."
    
    ' Personel tablosu indeksleri
    db.Execute "CREATE INDEX idx_Personel_TC ON tblPersonel(TCNo)"
    db.Execute "CREATE INDEX idx_Personel_Aktif ON tblPersonel(Aktif)"
    db.Execute "CREATE INDEX idx_Personel_Rutbe ON tblPersonel(RutbeID)"
    
    ' Nöbet tabloları indeksleri
    db.Execute "CREATE INDEX idx_Nobet_Tarih ON tblNobetler(NobetTarihi)"
    db.Execute "CREATE INDEX idx_Nobet_Personel ON tblNobetler(PersonelID)"
    db.Execute "CREATE INDEX idx_Nobet_Tip ON tblNobetler(NobetTipiID)"
    db.Execute "CREATE INDEX idx_Nobet_Durum ON tblNobetler(Durum)"
    
    ' Grup tablosu indeksleri
    db.Execute "CREATE INDEX idx_Grup_YilAy ON tblNobetGruplari(Yil, Ay)"
    db.Execute "CREATE INDEX idx_Grup_Personel ON tblNobetGruplari(PersonelID)"
    db.Execute "CREATE INDEX idx_Grup_Tip ON tblNobetGruplari(NobetTipiID)"
    
    ' Personel indeksleri (TCNo, YetkiTipi)
    db.Execute "CREATE INDEX idx_Personel_Yetki ON tblPersonel(YetkiTipi)"
    
    ' Bildirim indeksleri
    db.Execute "CREATE INDEX idx_Bildirim_Personel ON tblBildirimler(KullaniciID)"
    db.Execute "CREATE INDEX idx_Bildirim_Okundu ON tblBildirimler(Okundu)"
    
    ' İzin tablosu indeksleri
    db.Execute "CREATE INDEX idx_Yazilmayacak_Personel ON tblYazilmayacaklar(PersonelID)"
    db.Execute "CREATE INDEX idx_Yazilmayacak_Tarih ON tblYazilmayacaklar(Tarih)"
    
    ' Puan tablosu indeksleri
    db.Execute "CREATE INDEX idx_Puan_Personel ON tblPersonelNobetPuanlari(PersonelID)"
    db.Execute "CREATE INDEX idx_Puan_YilAy ON tblPersonelNobetPuanlari(Yil, Ay)"
    
    Debug.Print "? İndeksler oluşturuldu"
    Set db = Nothing
End Sub

' ============================================================================================
' YARDIMCI FONKSİYONLAR
' ============================================================================================
Private Function RandomSalt() As String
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

Public Sub Ensure_Default_Admin()
    On Error GoTo Err_Handle
    If DCount("*", "tblPersonel") > 0 Then Exit Sub

    Dim salt As String, hash As String
    salt = RandomSalt()
    hash = MD5Hash(salt & "1234" & salt)

    CurrentDb.Execute "INSERT INTO tblPersonel (TCNo, Ad, Soyad, RutbeID, GörevYeri, SifreHash, SifreSalt, YetkiTipi, Aktif, KayitTarihi) VALUES (" & _
                      "'10000000100', 'Admin', 'Admin', 10, 'Karargah', '" & hash & "', '" & salt & "', 'Admin', -1, #" & Format(Date, "mm\/dd\/yyyy") & "#)"
    Exit Sub
Err_Handle:
    Debug.Print "Ensure_Default_Admin hata: " & Err.Number & " - " & Err.Description
End Sub

Public Function IsHaftaSonu(tarih As Date) As Boolean
    Dim gun As Integer
    gun = Weekday(tarih, vbMonday)
    IsHaftaSonu = (gun = 6 Or gun = 7)
End Function

Public Function SqlNumber(ByVal d As Double) As String
    ' Locale bağımsız sayısal literal üret (ondalık ayırıcı nokta)
    SqlNumber = Replace(Trim$(Str(d)), ",", ".")
End Function

Public Function ControlExists(ByVal frm As Object, ByVal controlName As String) As Boolean
    On Error GoTo Err_Handle
    Dim tmp As Object
    Set tmp = frm.Controls(controlName)
    ControlExists = True
    Exit Function
Err_Handle:
    ControlExists = False
End Function

' ValueList yardımcıları: ValueList için güvenli kaçış ve Recordset'ten ValueList oluşturma
' Kullanım: lst.RowSourceType = "Value List": lst.RowSource = BuildValueListFromRecordset(rs, "DisplayField")
Public Function EscapeForValueList(ByVal s As String) As String
    If Len(s) = 0 Then
        EscapeForValueList = ""
        Exit Function
    End If
    ' Semikolonlar ValueList ayırıcı olduğundan virgül ile değiştir
    s = Replace(s, ";", ",")
    ' Yeni satırları boşluk ile değiştir
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbCr, " ")
    ' Çift tırnakları tek tırnaklarla değiştir (VBA string delim ile çakışmayı azaltır)
    s = Replace(s, """", "'")
    EscapeForValueList = s
End Function

Public Function BuildValueListFromRecordset(ByRef rs As DAO.Recordset, ByVal fieldName As String) As String
    Dim parts As String
    parts = ""
    If rs Is Nothing Then
        BuildValueListFromRecordset = ""
        Exit Function
    End If
    If rs.RecordCount = 0 Then
        BuildValueListFromRecordset = ""
        Exit Function
    End If
    rs.MoveFirst
    Do While Not rs.EOF
        parts = parts & EscapeForValueList(Nz(rs.Fields(fieldName).Value, "")) & ";"
        rs.MoveNext
    Loop
    ' Son noktali virgülü kaldır
    If Right(parts, 1) = ";" Then parts = Left(parts, Len(parts) - 1)
    BuildValueListFromRecordset = parts
End Function

' İki alanlı ValueList oluşturucu: Value;Display;Value;Display;...
Public Function BuildValueListFromRecordsetTwoFields(ByRef rs As DAO.Recordset, ByVal valueField As String, ByVal displayField As String) As String
    Dim parts As String
    parts = ""
    If rs Is Nothing Then
        BuildValueListFromRecordsetTwoFields = ""
        Exit Function
    End If
    If rs.BOF And rs.EOF Then
        BuildValueListFromRecordsetTwoFields = ""
        Exit Function
    End If
    On Error Resume Next
    rs.MoveFirst
    On Error GoTo 0
    Do While Not rs.EOF
        parts = parts & Nz(rs.Fields(valueField).Value, "") & ";" & EscapeForValueList(Nz(rs.Fields(displayField).Value, "")) & ";"
        rs.MoveNext
    Loop
    If Len(parts) > 0 And Right(parts, 1) = ";" Then parts = Left(parts, Len(parts) - 1)
    BuildValueListFromRecordsetTwoFields = parts
End Function

' ============================================================================================
' SORGULARI KUR - msu-nobet2.bas'tan GELİŞTİRİLMİŞ
' ============================================================================================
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

' ============================================================================================
' TEST VERİLERİ YÜKLE - msu-nobet2.bas'tan GELİŞTİRİLMİŞ
' ============================================================================================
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
               "10000000100', '" & adlar(0) & "', '" & soyadlar(0) & "', 10, '" & gorevYerleri(0) & "', '" & hash & "', '" & salt & "', 'Admin', -1, #" & Format(Date, "mm\/dd\/yyyy") & "#)"
    
    ' Diğer personeller
    For i = 1 To 19
        salt = RandomSalt()
        hash = MD5Hash(salt & "1234" & salt)
        db.Execute "INSERT INTO tblPersonel (TCNo, Ad, Soyad, RutbeID, GörevYeri, SifreHash, SifreSalt, YetkiTipi, Aktif, KayitTarihi) VALUES ('" & _
                   "10000" & Format(i + 100, "000000") & "', '" & adlar(i) & "', '" & soyadlar(i) & "', " & _
                   ((i Mod 10) + 1) & ", '" & gorevYerleri(i Mod 7) & "', '" & hash & "', '" & salt & "', " & _
                   IIf(i <= 3, "'Planlayıcı'", "'Personel'") & ", -1, #" & Format(Date, "mm\/dd\/yyyy") & "#)"
    Next i
    Debug.Print "  ? 20 personel eklendi (1 Admin, 3 Planlayıcı, 16 Personel)"
    
    ' 2. 4 nöbet tipi ekle
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aktif) VALUES ('Sabah Nöbeti', 2, 2, True)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aktif) VALUES ('Akşam Nöbeti', 3, 3, True)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aktif) VALUES ('Gece Nöbeti', 5, 4, True)"
    db.Execute "INSERT INTO tblNobetTipleri (TipAdi, ZorlukSeviyesi, GrupKisiSayisi, Aktif) VALUES ('Hafta Sonu Nöbeti', 4, 5, True)"
    Debug.Print "  ? 4 nöbet tipi eklendi"
    
    ' 3. Aylık nöbet grupları (bu ay + sonraki ay)
    Dim yil As Integer, ay As Integer
    yil = Year(Date): ay = Month(Date)
    For i = 1 To 20
        For j = 1 To 4
            db.Execute "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, EklenmeTarihi) VALUES (" & _
                       j & ", " & i & ", " & yil & ", " & ay & ", Date())"
        Next j
    Next i
    
    ' Sonraki ay için de
    ay = ay + 1
    If ay > 12 Then ay = 1: yil = yil + 1
    For i = 1 To 20
        For j = 1 To 4
            db.Execute "INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay, EklenmeTarihi) VALUES (" & _
                       j & ", " & i & ", " & yil & ", " & ay & ", Date())"
        Next j
    Next i
    Debug.Print "  ? Aylık gruplar atandı"
    
    ' 4. 60 günlük nöbet planı (-30 / +30 gün)
    tarih = DateAdd("d", -30, Date)
    Dim tipID As Integer, PersonelID As Integer, haftaSonu As Boolean
    For i = 1 To 60
        tipID = ((i - 1) Mod 4) + 1
        PersonelID = ((i - 1) Mod 20) + 1
        haftaSonu = (Weekday(tarih, 2) >= 6)
        
        db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, Durum, KayitTarihi) VALUES (" & _
                   tipID & ", " & PersonelID & ", #" & Format(tarih, "mm\/dd\/yyyy") & "#, " & haftaSonu & ", 'Tamamlandı', Date())"
        tarih = DateAdd("d", 1, tarih)
    Next i
    Debug.Print "  ? 60 günlük nöbet planı oluşturuldu"
    
    ' 5. 10 personel için izin kayıtları
    For i = 1 To 10
        tarih = DateAdd("d", Rnd * 30, Date)
        db.Execute "INSERT INTO tblYazilmayacaklar (PersonelID, Tarih, IzinTipi, Aciklama, KayitTarihi) VALUES (" & _
                   i & ", #" & Format(tarih, "mm\/dd\/yyyy") & "#, 'Yıllık İzin', 'Test izni', Date())"
    Next i
    Debug.Print "  ? İzin kayıtları eklendi"
    
    ' 6. Kullanıcı tablosu kaldırıldı - Artık tblPersonel şifreleri içeriyor
    
    ' 7. 20 bildirim oluştur
    For i = 1 To 20
        db.Execute "INSERT INTO tblBildirimler (KullaniciID, Baslik, Mesaj, BildirimTipi, Okundu, OlusturmaTarihi) VALUES (" & _
                   ((i Mod 6) + 1) & ", 'Nöbet Hatırlatma', 'Yarınki nöbetinizi unutmayın!', 'Hatırlatma', " & (Rnd > 0.5) & ", Date())"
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
        talepEdenNobetID = DLookup("NobetID", "tblNobetler", "PersonelID=" & talepEdenID & " AND NobetTarihi=#" & Format(tTalep, "mm\/dd\/yyyy") & "#")
        hedefNobetID = DLookup("NobetID", "tblNobetler", "PersonelID=" & hedefID & " AND NobetTarihi=#" & Format(DateAdd("d", 7, tTalep), "mm\/dd\/yyyy") & "#")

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
                       j & ", #" & Format(tatiller(i), "mm\/dd\/yyyy") & "#, 'Resmi Tatil', Date())"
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

' ============================================================================================
' FORMLAR KUR - msu-nobet1.bas + msu-nobet2.bas BİRLEŞTİRİLMİŞ
' ============================================================================================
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
    Call Form_Raporlar_Yap_Tam
    Call Form_Bildirimler_Yap_Tam
    Call Form_SistemAyarlari_Yap_Tam
    Call Form_TakvimGorunumu_Yap        ' Aylık/Haftalık/Günlük
    Call Form_NobetDegisimTalepleri_Yap
    Call Form_NobetDegisimTalepOlustur_Yap
    Call Form_NobetCizelgeYazdirma_Yap
    Call Form_PersonelPerformansDetay_Yap
    
    Debug.Print "? Formlar oluşturuldu (Ultimate Merged)"
End Sub

' ============================================================================================
' FORM OLUŞTURMA FONKSİYONLARI (STUB - DETAYLI İMPLEMENTASYON YAPILACAK)
' ============================================================================================

' Bu fonksiyonlar msu-nobet1.bas ve msu-nobet2.bas'taki tam implementasyonlarla doldurulacak
' Şimdilik stub olarak bırakıyorum çünkü her biri 200-500 satır kod içeriyor

Private Sub Form_Login_Yap()
    Dim fName As String: fName = "frmLogin"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET SİSTEMİ - GİRİŞ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.BorderStyle = 3
    frm.Width = 8000
    frm.Section(acDetail).Height = 5000
    frm.Section(acDetail).BackColor = RGB(240, 240, 240)
    
    ' Başlık rectangle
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
    ctl.Caption = "TC Kimlik No:"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3100, 1800, 3500, 350)
    ctl.Name = "txtTCNo"
    ctl.FontSize = 11
    ctl.InputMask = "00000000000"
    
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
    
    ' VBA Kodu enjekte et
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnGiris_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo HataYakala" & vbCrLf
    strCode = strCode & "    If Nz(Me.txtTCNo, """") = """" Or Nz(Me.txtSifre, """") = """" Then" & vbCrLf
    strCode = strCode & "        MsgBox ""TC Kimlik No ve şifre giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT P.PersonelID, P.TCNo, P.Ad, P.Soyad, P.SifreSalt, P.SifreHash, P.YetkiTipi, P.Aktif, R.RutbeAdi FROM tblPersonel P INNER JOIN tblRutbe R ON P.RutbeID = R.RutbeID WHERE P.TCNo = '"" & Me.txtTCNo & ""'"")" & vbCrLf
    strCode = strCode & "    If rs.EOF Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Personel bulunamadı!"", vbCritical" & vbCrLf
    strCode = strCode & "        rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If Not rs!Aktif Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Hesabınız pasif durumda!"", vbCritical" & vbCrLf
    strCode = strCode & "        rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(rs!SifreHash) Or IsNull(rs!SifreSalt) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu personel için şifre tanımlanmamış!"", vbCritical" & vbCrLf
    strCode = strCode & "        rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim salt As String, hash As String" & vbCrLf
    strCode = strCode & "    salt = rs!SifreSalt" & vbCrLf
    strCode = strCode & "    hash = MD5Hash(salt & Me.txtSifre & salt)" & vbCrLf
    strCode = strCode & "    If hash <> rs!SifreHash Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Şifre hatalı!"", vbCritical" & vbCrLf
    strCode = strCode & "        rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    gKullaniciID = rs!PersonelID" & vbCrLf
    strCode = strCode & "    gPersonelID = rs!PersonelID" & vbCrLf
    strCode = strCode & "    gKullaniciAdi = rs!TCNo" & vbCrLf
    strCode = strCode & "    gAdSoyad = rs!Ad & "" "" & rs!Soyad" & vbCrLf
    strCode = strCode & "    gRol = rs!YetkiTipi" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblPersonel SET SonGirisTarihi = #"" & Format(Now, ""mm\/dd\/yyyy hh:nn:ss"") & ""# WHERE PersonelID = "" & rs!PersonelID" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing: Set db = Nothing" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmAnaMenu""" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "HataYakala:" & vbCrLf
    strCode = strCode & "    MsgBox ""Giriş hatası: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    ' MD5Hash fonksiyonu artık global olarak modülde tanımlı; form modülüne tekrar eklenmiyor
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmLogin oluşturuldu"
End Sub

Private Sub Form_AnaMenu_Yap()
    Dim fName As String: fName = "frmAnaMenu"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "ANA MENÜ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 8000
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 150, 10000, 600)
    ctl.Caption = "NÖBET SİSTEMİ ANA MENÜ"
    ctl.FontSize = 20
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Hoşgeldin mesajı
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 750, 10000, 200)
    ctl.Name = "lblHosgeldin"
    ctl.Caption = "Hoşgeldiniz"
    ctl.FontSize = 10
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Butonlar (3 sütun x 4 satır)
    Dim btnX As Long, btnY As Long, btnW As Long, btnH As Long, gap As Long
    btnW = 3500: btnH = 800: gap = 200
    
    ' 1. Satır
    btnX = 500: btnY = 500
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnDashboard": ctl.Caption = "DASHBOARD": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnPersonelYonetimi": ctl.Caption = "PERSONEL YÖNETİMİ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnNobetTipleri": ctl.Caption = "NÖBET TİPLERİ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 2. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnNobetGrubu": ctl.Caption = "NÖBET GRUBU ATAMA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnNobetOnaylama": ctl.Caption = "NÖBET ONAYLAMA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 87, 34): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnNobetPlanlamaV2": ctl.Caption = "NÖBET PLANLAMA V2 ?": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnTakvim": ctl.Caption = "TAKVİM GÖRÜNÜMÜ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 150, 136): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 3. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnIzinler": ctl.Caption = "İZİN/HASTALIK": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 193, 7): ctl.ForeColor = RGB(0, 0, 0)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnDegisimTalepleri": ctl.Caption = "NÖBET DEĞİŞİM": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(233, 30, 99): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnRaporlar": ctl.Caption = "RAPORLAR": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(96, 125, 139): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 4. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnBildirimler": ctl.Caption = "BİLDİRİMLER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(63, 81, 181): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnSistemAyarlari": ctl.Caption = "SİSTEM AYARLARI": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(121, 85, 72): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.Name = "btnCikis": ctl.Caption = "ÇIKIŞ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    If Len(Nz(gRol, """")) = 0 Then" & vbCrLf
    strCode = strCode & "        gRol = ""Misafir""" & vbCrLf
    strCode = strCode & "        gAdSoyad = ""Misafir""" & vbCrLf
    strCode = strCode & "        gKullaniciID = 0" & vbCrLf
    strCode = strCode & "        gPersonelID = 0" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If DCount(""*"", ""tblPersonel"") = 0 Then Call Ensure_Default_Admin" & vbCrLf
    strCode = strCode & "    On Error GoTo 0" & vbCrLf
    strCode = strCode & "    Me.lblHosgeldin.Caption = ""Hoşgeldiniz, "" & gAdSoyad & "" ("" & gRol & "")""" & vbCrLf
    strCode = strCode & "    ' frmManuelTasi oluşturulması kurulumda yapılır (Nobet_Sistemi_Kur)" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then Call Bildirim_ErtesiGunNobet" & vbCrLf
    strCode = strCode & "    Select Case gRol" & vbCrLf
    strCode = strCode & "        Case ""Admin""" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnPersonelYonetimi"") Then Me.btnPersonelYonetimi.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetTipleri"") Then Me.btnNobetTipleri.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetGrubu"") Then Me.btnNobetGrubu.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnSistemAyarlari"") Then Me.btnSistemAyarlari.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetOnaylama"") Then Me.btnNobetOnaylama.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnDegisimTalepleri"") Then Me.btnDegisimTalepleri.Visible = True" & vbCrLf
    strCode = strCode & "        Case ""Planlayıcı""" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnPersonelYonetimi"") Then Me.btnPersonelYonetimi.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetTipleri"") Then Me.btnNobetTipleri.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetGrubu"") Then Me.btnNobetGrubu.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnSistemAyarlari"") Then Me.btnSistemAyarlari.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetOnaylama"") Then Me.btnNobetOnaylama.Visible = True" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnDegisimTalepleri"") Then Me.btnDegisimTalepleri.Visible = True" & vbCrLf
    strCode = strCode & "        Case ""Personel""" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnPersonelYonetimi"") Then Me.btnPersonelYonetimi.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetTipleri"") Then Me.btnNobetTipleri.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetGrubu"") Then Me.btnNobetGrubu.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnSistemAyarlari"") Then Me.btnSistemAyarlari.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnNobetOnaylama"") Then Me.btnNobetOnaylama.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnDegisimTalepleri"") Then Me.btnDegisimTalepleri.Visible = False" & vbCrLf
    strCode = strCode & "    End Select" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnDashboard_Click()" & vbCrLf
    strCode = strCode & "    If gRol = ""Admin"" Then" & vbCrLf
    strCode = strCode & "        DoCmd.OpenForm ""frmAdminDashboard""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        DoCmd.OpenForm ""frmAdminDashboard""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnPersonelYonetimi_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelYonetimi""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnNobetTipleri_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetTipleriYonetimi""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnNobetGrubu_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetGrubuAtama""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    ' `btnNobetPlanlama_Click` handler removed (frmNobetPlanlama deprecated)
    strCode = strCode & "Private Sub btnNobetPlanlamaV2_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    ' frmManuelTasi oluşturulmaz; kurulumda oluşturulur" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetPlanlamaV2""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTakvim_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmTakvimGorunumu""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnIzinler_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelIzin""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnDegisimTalepleri_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepleri""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnRaporlar_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmRaporlar""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnBildirimler_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmBildirimler""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnSistemAyarlari_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmSistemAyarlari""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnCikis_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmLogin""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmAnaMenu oluşturuldu"
End Sub

Private Sub Form_AdminDashboard_Yap()
    Dim fName As String: fName = "frmAdminDashboard"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "ADMIN DASHBOARD"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 16000
    frm.Section(acDetail).Height = 10000
    frm.Section(acDetail).BackColor = RGB(240, 240, 240)
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "ADMIN DASHBOARD - REAL-TIME KONTROL PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' KPI Kartları (2 satır x 3 sütun)
    Dim kpiX As Long, kpiY As Long, kpiW As Long, kpiH As Long, kpiGap As Long
    kpiW = 3500: kpiH = 1500: kpiGap = 200: kpiX = 500: kpiY = 1000
    
    ' KPI 1: Aktif Personel
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(76, 175, 80): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "AKTİF PERSONEL": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtAktifPersonel"
    ctl.ControlSource = "=DCount(""PersonelID"",""tblPersonel"",""Aktif=True"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(76, 175, 80)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 2: Bu Ayki Nöbet
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(33, 150, 243): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BU AYKI NÖBET": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtBuAyNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(33, 150, 243)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 3: Bugünkü Nöbet
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(255, 152, 0): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BUGÜNKÜ NÖBET": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtBugunNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""NobetTarihi=Date()"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(255, 152, 0)
    
    ' İkinci satır
    kpiX = 500: kpiY = kpiY + kpiH + kpiGap
    ' KPI 4: Onay Bekleyen
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(244, 67, 54): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ONAY BEKLEYEN": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtOnayBekleyen"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Durum='Planlandı'"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(244, 67, 54)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 5: Hafta Sonu Oranı
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(156, 39, 176): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "HAFTA SONU ORANI": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtHaftaSonuOrani"
    ctl.ControlSource = "=Format(DCount(""NobetID"",""tblNobetler"",""HaftaSonuMu=True And Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")/IIf(DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")>0,DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())""),1),""Percent"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 28: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(156, 39, 176)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 6: Adalet Puanı
    Set ctl = CreateControl(frm.Name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(0, 150, 136): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ADALET PUANI": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.Name = "txtAdaletPuani"
    ctl.ControlSource = "=Nz(DAvg(""ToplamPuan"",""qryNobetAdaletiAnalizi""),0)"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 32: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(0, 150, 136)
    
    ' Bugünkü Nöbetçiler Listesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 5500, 6000, 400)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - REAL TIME"
    ctl.FontSize = 14: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 6000, 14000, 3500)
    ctl.Name = "subBugununNobetcileri"
    ctl.SourceObject = "Query.qryRealTimeNobetDurumu"
    ctl.BorderStyle = 1
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmAdminDashboard oluşturuldu (6 KPI kart)"
End Sub

Private Sub Form_PersonelYonetimi_Yap()
    Dim fName As String: fName = "frmPersonelYonetimi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "PERSONEL YÖNETİMİ"
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.RecordSource = "tblPersonel"
    frm.Width = 14000
    frm.Section(acDetail).Height = 8000
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(46, 125, 50)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL YÖNETİMİ - GÖREV YERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' Arama Paneli
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, 500, 2000, 300)
    ctl.Caption = "TC ile Ara:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 3000, 500, 3000, 350)
    ctl.Name = "txtAraTCNo": ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 6100, 500, 2000, 400)
    ctl.Name = "btnAra": ctl.Caption = "ARA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Form Alanları
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 1200: yGap = 500
    
    ' TC No
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "TC Kimlik No:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.Name = "txtTCNo": ctl.ControlSource = "TCNo": ctl.InputMask = "00000000000"
    yPos = yPos + yGap
    
    ' Ad
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ad:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtAd": ctl.ControlSource = "Ad"
    yPos = yPos + yGap
    
    ' Soyad
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Soyad:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtSoyad": ctl.ControlSource = "Soyad"
    yPos = yPos + yGap
    
    ' Rütbe
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Rütbe:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbRutbe": ctl.ControlSource = "RutbeID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT RutbeID, RutbeAdi FROM tblRutbe WHERE Aktif=True ORDER BY OncelikSirasi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Görev Yeri
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Görev Yeri:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtGorevYeri": ctl.ControlSource = "GörevYeri"
    yPos = yPos + yGap

    ' Yetki
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yetki:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbYetki": ctl.ControlSource = "YetkiTipi"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "Admin;Planlayıcı;Personel;Misafir"
    yPos = yPos + yGap
    
    ' Aktif
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Aktif:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.Name = "chkAktif": ctl.ControlSource = "Aktif"
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 4500, 4000, 700)
    ctl.Name = "btnKaydet": ctl.Caption = "KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(46, 125, 50): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 5300, 4000, 600)
    ctl.Name = "btnYeni": ctl.Caption = "YENİ KAYIT": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 6000, 4000, 600)
    ctl.Name = "btnSifreSifirla": ctl.Caption = "ŞİFRE SIFIRLA (1234)": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 6700, 4000, 600)
    ctl.Name = "btnKapat": ctl.Caption = "KAPAT": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnAra_Click()" & vbCrLf
    strCode = strCode & "    Dim strTC As String" & vbCrLf
    strCode = strCode & "    strTC = Nz(Me.txtAraTCNo, """")" & vbCrLf
    strCode = strCode & "    If Len(strTC) < 3 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""En az 3 haneli TC giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = Me.RecordsetClone" & vbCrLf
    strCode = strCode & "    rs.FindFirst ""TCNo Like '*"" & Replace(strTC, ""'"", ""''"") & ""*'""" & vbCrLf
    strCode = strCode & "    If rs.NoMatch Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu TC No ile personel bulunamadı!"", vbExclamation" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.Bookmark = rs.Bookmark" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnYeni_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnSifreSifirla_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.PersonelID) Then Exit Sub" & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçili personelin şifresi 1234 olarak sıfırlanacak. Devam?"", vbYesNo + vbQuestion) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim salt As String, hash As String" & vbCrLf
    strCode = strCode & "    salt = RandomSalt()" & vbCrLf
    strCode = strCode & "    hash = MD5Hash(salt & ""1234"" & salt)" & vbCrLf
    strCode = strCode & "    CurrentDb.Execute ""UPDATE tblPersonel SET SifreSalt='"" & salt & ""', SifreHash='"" & hash & ""' WHERE PersonelID="" & Me.PersonelID" & vbCrLf
    strCode = strCode & "    MsgBox ""Şifre sıfırlandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtTCNo) Or Len(Me.txtTCNo) <> 11 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""TC Kimlik No 11 haneli olmalıdır!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    strCode = strCode & "    MsgBox ""Personel kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu TC zaten kayıtlı!"", vbCritical" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmPersonelYonetimi oluşturuldu (TC arama + GörevYeri)"
End Sub

Private Sub Form_NobetTipleriGrupKisiSayisi_Yap()
    Dim fName As String: fName = "frmNobetTipleriGrupKisiSayisi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET TİPLERİ GRUP KİŞİ SAYISI YÖNETİMİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 8000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "NÖBET TİPLERİ GRUP KİŞİ SAYISI YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' Listbox - Tüm nöbet tipleri
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 300, 10000, 400)
    ctl.Caption = "NÖBET TİPLERİ VE GRUP KİŞİ SAYILARI (Çift tıklayarak düzenleyin)"
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 800, 10000, 5500)
    ctl.Name = "lstNobetTipleri": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi, GrupKisiSayisi, ZorlukSeviyesi, IIF(Aktif,'Aktif','Pasif') AS Durum FROM tblNobetTipleri ORDER BY TipAdi"
    ctl.ColumnCount = 5: ctl.ColumnHeads = True
    ctl.ColumnWidths = "0;4000;2000;2000;1500"
    
    ' Düzenleme alanları
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 500: ctrlX = 2500: yPos = 6500
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtSeciliTipAdi": ctl.Enabled = False: ctl.Locked = True
    ctl.BackColor = RGB(240, 240, 240)
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX + 5500, yPos, 2000, 300)
    ctl.Caption = "Grup Kişi Sayısı:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX + 6500, yPos, 1500, 350)
    ctl.Name = "txtGrupKisiSayisi": ctl.Format = "0"
    yPos = yPos + 500
    
    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 3000, 600)
    ctl.Name = "btnGuncelle": ctl.Caption = "GÜNCELLE": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 3300, yPos, 3000, 600)
    ctl.Name = "btnYenile": ctl.Caption = "YENİLE": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.txtSeciliTipAdi.Tag = """"" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub lstNobetTipleri_DblClick(Cancel As Integer)" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.lstNobetTipleri) Then" & vbCrLf
    strCode = strCode & "        Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "        Set db = CurrentDb" & vbCrLf
    strCode = strCode & "        Set rs = db.OpenRecordset(""SELECT NobetTipiID, TipAdi, GrupKisiSayisi FROM tblNobetTipleri WHERE NobetTipiID="" & Me.lstNobetTipleri)" & vbCrLf
    strCode = strCode & "        If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "            Me.txtSeciliTipAdi = rs!TipAdi" & vbCrLf
    strCode = strCode & "            Me.txtGrupKisiSayisi = Nz(rs!GrupKisiSayisi, 1)" & vbCrLf
    strCode = strCode & "            Me.txtSeciliTipAdi.Tag = Me.lstNobetTipleri" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnGuncelle_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If Len(Me.txtSeciliTipAdi.Tag) = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Listeden bir nöbet tipi seçiniz (çift tıklayın)!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtGrupKisiSayisi) Or Me.txtGrupKisiSayisi < 1 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Grup kişi sayısı 1'den küçük olamaz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetTipleri SET GrupKisiSayisi="" & Me.txtGrupKisiSayisi & "" WHERE NobetTipiID="" & Me.txtSeciliTipAdi.Tag" & vbCrLf
    strCode = strCode & "    MsgBox ""Grup kişi sayısı güncellendi!"", vbInformation" & vbCrLf
    strCode = strCode & "    btnYenile_Click" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYenile_Click()" & vbCrLf
    strCode = strCode & "    Me.lstNobetTipleri.Requery" & vbCrLf
    strCode = strCode & "    Me.txtSeciliTipAdi = """": Me.txtGrupKisiSayisi = Null" & vbCrLf
    strCode = strCode & "    Me.txtSeciliTipAdi.Tag = """"" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetTipleriGrupKisiSayisi oluşturuldu (toplu güncelleme)"
End Sub

Private Sub Form_NobetTipleriYonetimi_Yap()
    Dim fName As String: fName = "frmNobetTipleriYonetimi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET TİPLERİ YÖNETİMİ"
    frm.AutoCenter = True
    frm.NavigationButtons = True
    frm.RecordSelectors = True
    frm.RecordSource = "tblNobetTipleri"
    frm.Width = 12000
    frm.Section(acDetail).Height = 6000
    frm.AllowAdditions = True
    frm.AllowDeletions = True
    frm.AllowEdits = True
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(255, 87, 34)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET TİPLERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 500: yGap = 500
    
    ' Tip Adı
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "txtTipAdi": ctl.ControlSource = "TipAdi": ctl.FontSize = 11
    yPos = yPos + yGap
    
    ' Zorluk Seviyesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Zorluk Seviyesi (1-5):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "cmbZorlukSeviyesi": ctl.ControlSource = "ZorlukSeviyesi"
    ctl.RowSourceType = "Value List": ctl.RowSource = "1;2;3;4;5"
    ctl.FontSize = 11
    yPos = yPos + yGap
    
    ' Grup Kişi Sayısı
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Grup Kişi Sayısı:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.Name = "txtGrupKisiSayisi": ctl.ControlSource = "GrupKisiSayisi"
    ctl.FontSize = 11: ctl.Format = "0"
    yPos = yPos + yGap
    
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.Name = "txtAciklama": ctl.ControlSource = "Aciklama"
    ctl.FontSize = 11: ctl.TextAlign = 1
    yPos = yPos + 900
    
    ' Aktif
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Aktif:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.Name = "chkAktif": ctl.ControlSource = "Aktif"
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, 3500, 1900, 600)
    ctl.Name = "btnKaydet": ctl.Caption = "KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Yeni Kayıt Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 2100, 3500, 1900, 600)
    ctl.Name = "btnYeniKayit": ctl.Caption = "YENİ KAYIT": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 4200, 3500, 1900, 600)
    ctl.Name = "btnSil": ctl.Caption = "SİL": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Tipi Seçimi için ComboBox (üstte)
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, 200, 1800, 300)
    ctl.Caption = "Mevcut Tipler:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, 200, 4000, 350)
    ctl.Name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    ctl.FontSize = 11
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub cmbNobetTipi_AfterUpdate()" & vbCrLf
    strCode = strCode & "    ' Seçilen nöbet tipini forma yükle" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "        Set rs = Me.RecordsetClone" & vbCrLf
    strCode = strCode & "        rs.FindFirst ""NobetTipiID = "" & Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "        If Not rs.NoMatch Then" & vbCrLf
    strCode = strCode & "            Me.Bookmark = rs.Bookmark" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        rs.Close" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYeniKayit_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    strCode = strCode & "    Me.cmbNobetTipi = Null" & vbCrLf
    strCode = strCode & "    Me.txtTipAdi.SetFocus" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtTipAdi) Or Len(Trim(Me.txtTipAdi)) = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi adı giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbZorlukSeviyesi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Zorluk seviyesi seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtGrupKisiSayisi) Then" & vbCrLf
    strCode = strCode & "        Me.txtGrupKisiSayisi = 1" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.chkAktif) Then" & vbCrLf
    strCode = strCode & "        Me.chkAktif = True" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbet tipi kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.cmbNobetTipi.Requery" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnSil_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If Me.NewRecord Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Silinecek kayıt yok!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If MsgBox(""Bu nöbet tipini silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    strCode = strCode & "        DoCmd.RunCommand acCmdDeleteRecord" & vbCrLf
    strCode = strCode & "        Me.cmbNobetTipi.Requery" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Current()" & vbCrLf
    strCode = strCode & "    ' Form yüklendiğinde combo'yu güncelle" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If Not Me.NewRecord Then" & vbCrLf
    strCode = strCode & "        Me.cmbNobetTipi = Me.txtTipAdi.Tag" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetTipleriYonetimi oluşturuldu"
End Sub

Private Sub Form_NobetOnaylama_Yap()
    Dim fName As String: fName = "frmNobetOnaylama"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String

    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)

    frm.Caption = "PLANLANAN NÖBETLERİ ONAYLA"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 14000
    frm.Section(acDetail).Height = 9000

    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(76, 175, 80)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "PLANLANAN NÖBETLERİ ONAYLA - ADMIN PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)

    ' Filtre Alanları
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 300, 1500, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 2000, 300, 3000, 350)
    ctl.Name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;3000": ctl.BoundColumn = 1

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 5500, 280, 1800, 400)
    ctl.Name = "btnListele": ctl.Caption = "LİSTELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    ' Planlanan Nöbetler Listesi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 800, 6000, 400)
    ctl.Caption = "PLANLANAN NÖBETLER (ÇOKLU SEÇİM YAPABİLİRSİNİZ)"
    ctl.FontSize = 12: ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 1200, 12000, 5000)
    ctl.Name = "lstPlanlananNobetler": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Table/Query": ctl.ColumnCount = 6
    ctl.ColumnWidths = "0;2000;1500;2000;1500;1000": ctl.ColumnHeads = True

    ' Butonlar
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 500, 6500, 3000, 700)
    ctl.Name = "btnOnayla": ctl.Caption = "SEÇİLİLERİ ONAYLA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 3700, 6500, 3000, 700)
    ctl.Name = "btnReddet": ctl.Caption = "SEÇİLİLERİ REDDET": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 6900, 6500, 3000, 700)
    ctl.Name = "btnTumunuOnayla": ctl.Caption = "TÜMÜNÜ ONAYLA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(139, 195, 74): ctl.ForeColor = RGB(255, 255, 255)

    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnListele_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Me.lstPlanlananNobetler.RowSource = ""SELECT n.NobetID, Format(n.NobetTarihi,'dd/mm/yyyy') AS Tarih, p.Ad & ' ' & p.Soyad AS Personel, t.TipAdi, IIf(n.HaftaSonuMu,'Hafta Sonu','Hafta İçi') AS GunTipi, n.Durum FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID WHERE n.Durum='Planlandı' AND n.NobetTipiID="" & Me.cmbNobetTipi & "" ORDER BY n.NobetTarihi""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnOnayla_Click()" & vbCrLf
    strCode = strCode & "    If Me.lstPlanlananNobetler.ItemsSelected.Count = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Lütfen onaylanacak nöbetleri seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçili nöbetleri onaylıyor musunuz?"", vbQuestion + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, i As Long, nobetID As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstPlanlananNobetler.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        nobetID = Me.lstPlanlananNobetler.ItemData(Me.lstPlanlananNobetler.ItemsSelected(i))" & vbCrLf
    strCode = strCode & "        db.Execute ""UPDATE tblNobetler SET Durum='Onaylandı', KaydedenKullaniciID="" & Nz(gKullaniciID,0) & "" WHERE NobetID="" & nobetID" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    MsgBox ""Seçili nöbetler onaylandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    btnListele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnReddet_Click()" & vbCrLf
    strCode = strCode & "    If Me.lstPlanlananNobetler.ItemsSelected.Count = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Lütfen reddedilecek nöbetleri seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçili nöbetleri reddediyor musunuz (silinecek)?"", vbQuestion + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, i As Long, nobetID As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstPlanlananNobetler.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        nobetID = Me.lstPlanlananNobetler.ItemData(Me.lstPlanlananNobetler.ItemsSelected(i))" & vbCrLf
    strCode = strCode & "        db.Execute ""DELETE FROM tblNobetler WHERE NobetID="" & nobetID" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    MsgBox ""Seçili nöbetler reddedildi ve silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "    btnListele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTumunuOnayla_Click()" & vbCrLf
    strCode = strCode & "    If MsgBox(""Tüm planlanan nöbetleri onaylıyor musunuz?"", vbQuestion + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET Durum='Onaylandı', KaydedenKullaniciID="" & Nz(gKullaniciID,0) & "" WHERE Durum='Planlandı' AND NobetTipiID="" & Me.cmbNobetTipi" & vbCrLf
    strCode = strCode & "    MsgBox ""Tüm planlanan nöbetler onaylandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    btnListele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf

    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode

    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetOnaylama oluşturuldu"
End Sub

Private Sub Form_NobetGrubuAtama_Yap()
    Dim fName As String: fName = "frmNobetGrubuAtama"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String

    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)

    frm.Caption = "NÖBET GRUBU ATAMA"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 16000
    frm.Section(acDetail).Height = 9000

    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "NÖBET GRUBU ATAMA - AY BAZLI"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)

    ' Filtre Alanları
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 300, 1500, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 2000, 300, 3000, 350)
    ctl.Name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;3000": ctl.BoundColumn = 1

    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 5500, 300, 800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 6300, 300, 1200, 350)
    ctl.Name = "txtYil": ctl.Format = "0000": ctl.DefaultValue = "Year(Date())"

    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 7800, 300, 800, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 8600, 300, 1500, 350)
    ctl.Name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12": ctl.DefaultValue = "Month(Date())"

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 10500, 280, 1800, 400)
    ctl.Name = "btnFiltrele": ctl.Caption = "FİLTRELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    ' Sol ListBox - Atanmamış Personel
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 1000, 4000, 400)
    ctl.Caption = "ATANMAMIŞ PERSONEL": ctl.FontSize = 12: ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 500, 1400, 5000, 5500)
    ctl.Name = "lstAtanmamis": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Table/Query": ctl.ColumnCount = 3
    ctl.ColumnWidths = "0;2000;2500": ctl.BoundColumn = 1

    ' Orta Butonlar
    Dim btnX As Long: btnX = 5800
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, 2500, 1400, 600)
    ctl.Name = "btnEkle": ctl.Caption = "EKLE >": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, 3300, 1400, 600)
    ctl.Name = "btnCikar": ctl.Caption = "< ÇIKAR": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, 4300, 1400, 600)
    ctl.Name = "btnTumunuEkle": ctl.Caption = "TÜMÜNÜ EKLE >>": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(139, 195, 74): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , btnX, 5100, 1400, 600)
    ctl.Name = "btnTumunuCikar": ctl.Caption = "<< TÜMÜNÜ ÇIKAR": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 112, 67): ctl.ForeColor = RGB(255, 255, 255)

    ' Sağ ListBox - Atanmış Personel
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 7500, 1000, 4000, 400)
    ctl.Caption = "ATANMIŞ PERSONEL (GRUPTA)": ctl.FontSize = 12: ctl.FontWeight = 700

    ' Grup limit bilgisi label'ı
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 11800, 1050, 2500, 350)
    ctl.Name = "lblGrupLimiti": ctl.Caption = ""
    ctl.FontSize = 10: ctl.FontWeight = 700: ctl.ForeColor = RGB(244, 67, 54)
    ctl.TextAlign = 3 ' Right align

    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 7500, 1400, 5000, 5500)
    ctl.Name = "lstAtanmis": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Table/Query": ctl.ColumnCount = 3
    ctl.ColumnWidths = "0;2000;2500": ctl.BoundColumn = 1

    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnFiltrele_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tip, Yıl ve Ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Grup kişi sayısını al" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset, grupLimit As Long, mevcutSayi As Long" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(""SELECT GrupKisiSayisi FROM tblNobetTipleri WHERE NobetTipiID="" & Me.cmbNobetTipi)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then grupLimit = Nz(rs!GrupKisiSayisi, 0) Else grupLimit = 0" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.lstAtanmamis.RowSource = ""SELECT PersonelID, Ad, Soyad FROM tblPersonel WHERE Aktif=True AND PersonelID NOT IN (SELECT PersonelID FROM tblNobetGruplari WHERE Yil="" & Me.txtYil & "" AND Ay="" & Me.cmbAy & "") ORDER BY Ad, Soyad""" & vbCrLf
    strCode = strCode & "    Me.lstAtanmis.RowSource = ""SELECT p.PersonelID, p.Ad, p.Soyad FROM tblPersonel p INNER JOIN tblNobetGruplari ng ON p.PersonelID=ng.PersonelID WHERE ng.NobetTipiID="" & Me.cmbNobetTipi & "" AND ng.Yil="" & Me.txtYil & "" AND ng.Ay="" & Me.cmbAy & "" ORDER BY p.Ad, p.Soyad""" & vbCrLf
    strCode = strCode & "    Me.lstAtanmamis.Requery" & vbCrLf
    strCode = strCode & "    Me.lstAtanmis.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Limit bilgisini güncelle" & vbCrLf
    strCode = strCode & "    mevcutSayi = Me.lstAtanmis.ListCount" & vbCrLf
    strCode = strCode & "    If grupLimit > 0 Then" & vbCrLf
    strCode = strCode & "        Me.lblGrupLimiti.Caption = ""("" & mevcutSayi & "" / "" & grupLimit & "" kişi)""" & vbCrLf
    strCode = strCode & "        If mevcutSayi >= grupLimit Then" & vbCrLf
    strCode = strCode & "            Me.lblGrupLimiti.ForeColor = RGB(76, 175, 80)" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            Me.lblGrupLimiti.ForeColor = RGB(244, 67, 54)" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.lblGrupLimiti.Caption = """"" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnEkle_Click()" & vbCrLf
    strCode = strCode & "    If Me.lstAtanmamis.ItemsSelected.Count = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Lütfen eklemek için personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Grup limiti kontrolü" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset, grupLimit As Long, mevcutSayi As Long, eklenecekSayi As Long" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(""SELECT GrupKisiSayisi FROM tblNobetTipleri WHERE NobetTipiID="" & Me.cmbNobetTipi)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then grupLimit = Nz(rs!GrupKisiSayisi, 0) Else grupLimit = 0" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    mevcutSayi = Me.lstAtanmis.ListCount" & vbCrLf
    strCode = strCode & "    eklenecekSayi = Me.lstAtanmamis.ItemsSelected.Count" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If grupLimit > 0 And (mevcutSayi + eklenecekSayi) > grupLimit Then" & vbCrLf
    strCode = strCode & "        MsgBox ""UYARI: Grup limiti aşılacak!"" & vbCrLf & ""Mevcut: "" & mevcutSayi & vbCrLf & ""Eklenecek: "" & eklenecekSayi & vbCrLf & ""Limit: "" & grupLimit & vbCrLf & vbCrLf & ""Maksimum "" & (grupLimit - mevcutSayi) & "" kişi ekleyebilirsiniz!"", vbCritical, ""Limit Aşımı""" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, i As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstAtanmamis.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay) VALUES ("" & Me.cmbNobetTipi & "", "" & Me.lstAtanmamis.ItemData(Me.lstAtanmamis.ItemsSelected(i)) & "", "" & Me.txtYil & "", "" & Me.cmbAy & "")""" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    btnFiltrele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnCikar_Click()" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, i As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstAtanmis.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        db.Execute ""DELETE FROM tblNobetGruplari WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND PersonelID="" & Me.lstAtanmis.ItemData(Me.lstAtanmis.ItemsSelected(i)) & "" AND Yil="" & Me.txtYil & "" AND Ay="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    btnFiltrele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTumunuEkle_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tip, Yıl ve Ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Grup limiti kontrolü" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset, grupLimit As Long, mevcutSayi As Long, toplamSayi As Long" & vbCrLf
    strCode = strCode & "    Set rs = CurrentDb.OpenRecordset(""SELECT GrupKisiSayisi FROM tblNobetTipleri WHERE NobetTipiID="" & Me.cmbNobetTipi)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then grupLimit = Nz(rs!GrupKisiSayisi, 0) Else grupLimit = 0" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    mevcutSayi = Me.lstAtanmis.ListCount" & vbCrLf
    strCode = strCode & "    toplamSayi = Me.lstAtanmamis.ListCount" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If grupLimit > 0 And (mevcutSayi + toplamSayi) > grupLimit Then" & vbCrLf
    strCode = strCode & "        MsgBox ""UYARI: Tümünü eklerseniz grup limiti aşılacak!"" & vbCrLf & ""Mevcut: "" & mevcutSayi & vbCrLf & ""Eklenecek: "" & toplamSayi & vbCrLf & ""Limit: "" & grupLimit & vbCrLf & vbCrLf & ""Maksimum "" & (grupLimit - mevcutSayi) & "" kişi ekleyebilirsiniz. Manuel seçim yaparak ekleyin!"", vbCritical, ""Limit Aşımı""" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, i As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf

    strCode = strCode & "    " & vbCrLf

    strCode = strCode & "End Sub" & vbCrLf

'' `frmNobetPlanlama` artık kullanımdan kaldırıldı; oluşturma rutini silindi.

    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode

    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetGrubuAtama oluşturuldu"
End Sub

Private Sub Form_ManuelNobetPlanlama_Yap()
    Dim fName As String: fName = "frmManuelNobetPlanlama"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "MANUEL NÖBET PLANLAMA"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 10000
    frm.Section(acDetail).Height = 6000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(121, 85, 72)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "MANUEL NÖBET PLANLAMA - TEK TEK ATAMA"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 500: yGap = 600
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Nöbet Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "txtNobetTarihi": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' Personel
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=True ORDER BY Ad, Soyad"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Hafta Sonu
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Hafta Sonu:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.Name = "chkHaftaSonu"
    yPos = yPos + yGap
    
    ' Durum
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Durum:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "cmbDurum": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Planlandı;Onaylandı;Tamamlandı;İptal"
    ctl.DefaultValue = """Planlandı"""
    yPos = yPos + yGap + 300
    
    ' Ekle Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnEkle": ctl.Caption = "NÖBET EKLE": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(121, 85, 72): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub txtNobetTarihi_AfterUpdate()" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.txtNobetTarihi) Then" & vbCrLf
    strCode = strCode & "        Me.chkHaftaSonu = (Weekday(Me.txtNobetTarihi, vbMonday) > 5)" & vbCrLf
    strCode = strCode & "        If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "            Dim yil As Integer, ay As Integer" & vbCrLf
    strCode = strCode & "            yil = Year(Me.txtNobetTarihi)" & vbCrLf
    strCode = strCode & "            ay = Month(Me.txtNobetTarihi)" & vbCrLf
    strCode = strCode & "            Me.cmbPersonel.RowSource = ""SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS AdSoyad FROM tblPersonel p INNER JOIN tblNobetGruplari ng ON p.PersonelID=ng.PersonelID WHERE ng.NobetTipiID="" & Me.cmbNobetTipi & "" AND ng.Yil="" & yil & "" AND ng.Ay="" & ay & "" AND p.Aktif=True ORDER BY p.Ad, p.Soyad""" & vbCrLf
    strCode = strCode & "            Me.cmbPersonel.Requery" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub cmbNobetTipi_AfterUpdate()" & vbCrLf
    strCode = strCode & "    ' Nöbet tipi değiştiğinde personel listesini güncelle" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.txtNobetTarihi) And Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        txtNobetTarihi_AfterUpdate" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnEkle_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbPersonel) Or IsNull(Me.txtNobetTarihi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, strSQL As String" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    strSQL = ""INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, Durum) "" & _" & vbCrLf
    strCode = strCode & "             ""VALUES ("" & Me.cmbNobetTipi & "", "" & Me.cmbPersonel & "", #"" & Format(Me.txtNobetTarihi, ""mm\/dd\/yyyy"") & ""#, "" & IIf(Me.chkHaftaSonu,-1,0) & "", '"" & Me.cmbDurum & ""')""" & vbCrLf
    strCode = strCode & "    db.Execute strSQL" & vbCrLf
    strCode = strCode & "    MsgBox ""Nöbet başarıyla eklendi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.cmbPersonel = Null: Me.txtNobetTarihi = Null: Me.chkHaftaSonu = False" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu tarihte bu personel zaten nöbetçi!"", vbCritical" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmManuelNobetPlanlama oluşturuldu"
End Sub

Private Sub Form_PersonelIzin_Yap_Tam()
    Dim fName As String: fName = "frmPersonelIzin"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "PERSONEL İZİN GİRİŞİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 7000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(0, 137, 123)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL İZİN VE YAZILMAYACAK GÜNLER"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 550, 12000, 250)
    ctl.Caption = "Personel arama kutusuna yazarak filtreleyebilirsiniz. Tarih aralığı seçip kaydedin."
    ctl.FontSize = 10: ctl.ForeColor = RGB(220, 220, 220): ctl.BackStyle = 0

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 8500, 600, 3000, 600)
    ctl.Name = "btnTemizle": ctl.Caption = "TEMİZLE"
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(0, 0, 0)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 8500, 1300, 3000, 600)
    ctl.Name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 700: yGap = 700
    
    ' Arama Kutusu
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel Ara:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 5000, 350)
    ctl.Name = "txtPersonelAra"
    ctl.ControlTipText = "Ad, soyad veya TCNo ile arama yapın. Yazarken filtrelenir."
    yPos = yPos + yGap
    
    ' Personel Seçimi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 5000, 350)
    ctl.Name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=True ORDER BY Ad, Soyad"
    ctl.ColumnCount = 3: ctl.ColumnWidths = "0;1500;3500": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Başlangıç Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Başlangıç Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "txtBaslangic": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' Bitiş Tarihi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Bitiş Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "txtBitis": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' İzin Tipi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "İzin Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.Name = "cmbIzinTipi": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Yıllık İzin;Mazeret İzni;Hastalık İzni;Diğer"
    ctl.DefaultValue = """Yıllık İzin"""
    yPos = yPos + yGap
    
    ' Açıklama
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.Name = "txtAciklama": ctl.FontSize = 11: ctl.TextAlign = 1
    yPos = yPos + 900
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 5000, 700)
    ctl.Name = "btnKaydet": ctl.Caption = "İZİN KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 137, 123): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.Enabled = False" & vbCrLf
    strCode = strCode & "        Me.txtPersonelAra.Visible = False" & vbCrLf
    strCode = strCode & "    Me.cmbPersonel.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub txtPersonelAra_Change()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Dim strArama As String" & vbCrLf
    strCode = strCode & "    strArama = Me.txtPersonelAra" & vbCrLf
    strCode = strCode & "    If Len(strArama) > 0 Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.RowSource = ""SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=True AND (Ad LIKE '*"" & strArama & ""*' OR Soyad LIKE '*"" & strArama & ""*' OR TCNo LIKE '*"" & strArama & ""*') ORDER BY Ad, Soyad""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.RowSource = ""SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=True ORDER BY Ad, Soyad""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Me.cmbPersonel.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTemizle_Click()" & vbCrLf
    strCode = strCode & "    Me.txtBaslangic = Null" & vbCrLf
    strCode = strCode & "    Me.txtBitis = Null" & vbCrLf
    strCode = strCode & "    Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbPersonel) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If Me.txtBitis < Me.txtBaslangic Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bitiş tarihi başlangıçtan önce olamaz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, strSQL As String, tarih As Date" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For tarih = Me.txtBaslangic To Me.txtBitis" & vbCrLf
    strCode = strCode & "        strSQL = ""INSERT INTO tblYazilmayacaklar (PersonelID, Tarih, IzinTipi, Aciklama) "" & _" & vbCrLf
    strCode = strCode & "                 ""VALUES ("" & Me.cmbPersonel & "", #"" & Format(tarih, ""mm\/dd\/yyyy"") & ""#, '"" & Nz(Me.cmbIzinTipi,""Yıllık İzin"") & ""', '"" & Nz(Me.txtAciklama,"""") & ""')""" & vbCrLf
    strCode = strCode & "        db.Execute strSQL" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    MsgBox ""Toplam "" & DateDiff(""d"", Me.txtBaslangic, Me.txtBitis) + 1 & "" gün izin kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Me.txtBaslangic = Null: Me.txtBitis = Null: Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmPersonelIzin oluşturuldu (rol bazlı)"
End Sub

Private Sub Form_TatilGunleri_Yap_Tam()
    Dim fName As String: fName = "frmTatilGirisi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "TATİL GÜNLERİ GİRİŞİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 13000
    frm.Section(acDetail).Height = 8000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(233, 30, 99)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "RESMİ TATİL GÜNLERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 3000: yPos = 500
    
    ' Nöbet Tipi Seçimi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX + 4500, yPos, 300, 300)
    ctl.Name = "chkTumTipler"
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , ctrlX + 4900, yPos, 2000, 300)
    ctl.Caption = "Tüm Tipler": ctl.FontWeight = 700: ctl.FontSize = 10
    yPos = yPos + 600
    
    ' Yıl ve Ay
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1200, 350)
    ctl.Name = "txtYil": ctl.Format = "0000": ctl.DefaultValue = "Year(Date())"
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , ctrlX + 1500, yPos, 800, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX + 2300, yPos, 1500, 350)
    ctl.Name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12": ctl.DefaultValue = "Month(Date())"
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX + 4100, yPos - 20, 2000, 400)
    ctl.Name = "btnYukle": ctl.Caption = "GÜNLERİ YÜKLE": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 700
    
    ' Tatil Günleri ListBox
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 8000, 400)
    ctl.Caption = "TATİL GÜNLERİ - ÇOKLU SEÇİM YAPABİLİRSİNİZ"
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , lblX, yPos + 500, 8000, 4500)
    ctl.Name = "lstTatilGunleri": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Value List": ctl.ColumnCount = 1
    yPos = yPos + 5200
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 6000, 700)
    ctl.Name = "btnKaydet": ctl.Caption = "SEÇİLİ GÜNLERİ KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(233, 30, 99): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub chkTumTipler_AfterUpdate()" & vbCrLf
    strCode = strCode & "    Me.cmbNobetTipi.Enabled = Not Me.chkTumTipler" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYukle_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Yıl ve Ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim tarih As Date, gunSayisi As Integer, strList As String, i As Integer" & vbCrLf
    strCode = strCode & "    gunSayisi = Day(DateSerial(Me.txtYil, Me.cmbAy + 1, 0))" & vbCrLf
    strCode = strCode & "    strList = """"" & vbCrLf
    strCode = strCode & "    For i = 1 To gunSayisi" & vbCrLf
    strCode = strCode & "        tarih = DateSerial(Me.txtYil, Me.cmbAy, i)" & vbCrLf
    strCode = strCode & "        If strList <> """" Then strList = strList & "";""" & vbCrLf
    strCode = strCode & "        strList = strList & Format(tarih, ""dd/mm/yyyy"") & "" - "" & WeekdayName(Weekday(tarih, 2))" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    Me.lstTatilGunleri.RowSource = strList" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If Me.lstTatilGunleri.ItemsSelected.Count = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Lütfen tatil günlerini seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If Not Me.chkTumTipler And IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi seçiniz veya 'Tüm Tipler' işaretleyiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset, i As Long, tarihStr As String, tarih As Date" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstTatilGunleri.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        tarihStr = Split(Me.lstTatilGunleri.ItemData(Me.lstTatilGunleri.ItemsSelected(i)), "" - "")(0)" & vbCrLf
    strCode = strCode & "        tarih = CDate(tarihStr)" & vbCrLf
    strCode = strCode & "        If Me.chkTumTipler Then" & vbCrLf
    strCode = strCode & "            Set rs = db.OpenRecordset(""SELECT NobetTipiID FROM tblNobetTipleri WHERE Aktif=True"")" & vbCrLf
    strCode = strCode & "            While Not rs.EOF" & vbCrLf
    strCode = strCode & "                db.Execute ""INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Tarih) VALUES ("" & rs!NobetTipiID & "", #"" & Format(tarih, ""mm\/dd\/yyyy"") & ""#)""" & vbCrLf
    strCode = strCode & "                rs.MoveNext" & vbCrLf
    strCode = strCode & "            Wend" & vbCrLf
    strCode = strCode & "            rs.Close" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            db.Execute ""INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Tarih) VALUES ("" & Me.cmbNobetTipi & "", #"" & Format(tarih, ""mm\/dd\/yyyy"") & ""#)""" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    MsgBox ""Tatil günleri kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmTatilGirisi oluşturuldu (toplu giriş)"
End Sub

Private Sub Form_Raporlar_Yap_Tam()
    Dim fName As String: fName = "frmRaporlar"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "RAPOR MERKEZİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 7000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(96, 125, 139)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "RAPOR MERKEZİ - ÖNZLEME VE YAZDIR"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim yPos As Long: yPos = 800
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.Name = "btnRapor1": ctl.Caption = "GÜNLÜK NÖBETÇİ LİSTESİ": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.Name = "btnRapor2": ctl.Caption = "AYLIK NÖBET LİSTESİ": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.Name = "btnRapor3": ctl.Caption = "PERSONEL PERFORMANS RAPORU": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.Name = "btnRapor4": ctl.Caption = "ONAY BEKLEYEN İŞLEMLER": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.Name = "btnRapor5": ctl.Caption = "NÖBET DAĞILIM ANALİZİ": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    
    Dim strCode As String
    strCode = "Private Sub btnRapor1_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptGunlukNobetciListesi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnRapor2_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnRapor3_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptPersonelPerformans"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnRapor4_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptOnayBekleyenIslemler"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnRapor5_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptNobetDagilimAnalizi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmRaporlar oluşturuldu"
End Sub

Private Sub Form_Bildirimler_Yap_Tam()
    Dim fName As String: fName = "frmBildirimler"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "BİLDİRİMLER"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.RecordSource = "tblBildirimler"
    frm.Width = 14000
    frm.Section(acDetail).Height = 9000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(255, 193, 7)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "BİLDİRİMLER - SİSTEM MESAJLARI"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(33, 33, 33)
    
    Set ctl = CreateControl(frm.Name, acCheckBox, acHeader, , , 300, 700, 300, 300)
    ctl.Name = "chkSadeceOkunmamis"
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 700, 700, 2000, 300)
    ctl.Caption = "Sadece Okunmamış": ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acHeader, , , 3000, 680, 2500, 350)
    ctl.Name = "btnFiltrele": ctl.Caption = "FİLTRELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 300, 12000, 7500)
    ctl.Name = "subBildirimler": ctl.SourceObject = "Table.tblBildirimler"
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 500, 8000, 3000, 600)
    ctl.Name = "btnOkunduIsaretle": ctl.Caption = "OKUNDU İŞARETLE": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    Dim strCode As String
    strCode = "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.Filter = ""KullaniciID = "" & gKullaniciID" & vbCrLf
    strCode = strCode & "    Me.FilterOn = True" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnFiltrele_Click()" & vbCrLf
    strCode = strCode & "    If Me.chkSadeceOkunmamis Then" & vbCrLf
    strCode = strCode & "    Me.Filter = ""KullaniciID = "" & gKullaniciID & "" AND Okundu = False""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.Filter = ""KullaniciID = "" & gKullaniciID" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Me.FilterOn = True" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnOkunduIsaretle_Click()" & vbCrLf
    strCode = strCode & "    CurrentDb.Execute ""UPDATE tblBildirimler SET Okundu=True WHERE KullaniciID="" & gKullaniciID & "" AND Okundu=False""" & vbCrLf
    strCode = strCode & "    Me.Requery" & vbCrLf
    strCode = strCode & "    MsgBox ""Tüm bildirimler okundu olarak işaretlendi!"", vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmBildirimler oluşturuldu"
End Sub

Private Sub Form_SistemAyarlari_Yap_Tam()
    Dim fName As String: fName = "frmSistemAyarlari"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "SİSTEM AYARLARI"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.RecordSource = "tblSistemAyarlari"
    frm.Width = 12000
    frm.Section(acDetail).Height = 7000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(69, 90, 100)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "SİSTEM AYARLARI - YÖNETİM PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 4000: yPos = 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Otomatik Yedekleme:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.Name = "chkOtoYedek": ctl.ControlSource = "OtomatikYedekleme"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Yedekleme Saklama Süresi (Gün):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtYedekSure": ctl.ControlSource = "YedekSaklamaSuresi": ctl.Format = "0"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Bildirim Gönderim Süresi (Gün):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtBildirimSure": ctl.ControlSource = "BildirimGonderimSuresi": ctl.Format = "0"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Max Ardışık Nöbet:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.Name = "txtMaxArdisik": ctl.ControlSource = "MaxArdisikNobet": ctl.Format = "0"
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnKaydet": ctl.Caption = "AYARLARI KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(69, 90, 100): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 900
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnYedekAl": ctl.Caption = "MANUEL YEDEK AL": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    
    Dim strCode As String
    strCode = "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.RunCommand acCmdSaveRecord" & vbCrLf
    strCode = strCode & "    MsgBox ""Sistem ayarları kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnYedekAl_Click()" & vbCrLf
    strCode = strCode & "    Dim yedekYol As String" & vbCrLf
    strCode = strCode & "    yedekYol = CurrentProject.Path & ""\\Yedek_"" & Format(Now, ""yyyymmdd_hhnnss"") & "".accdb""" & vbCrLf
    strCode = strCode & "    FileCopy CurrentProject.FullName, yedekYol" & vbCrLf
    strCode = strCode & "    MsgBox ""Yedek alındı: "" & yedekYol, vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmSistemAyarlari oluşturuldu"
End Sub

Private Sub Form_TakvimGorunumu_Yap()
    Dim fName As String: fName = "frmTakvimGorunumu"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "TAKVİM GÖRÜNÜMÜ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 16000
    frm.Section(acDetail).Height = 11000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1200
    frm.Section(acHeader).BackColor = RGB(63, 81, 181)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "TAKVİM GÖRÜNÜMÜ - AYLIK/HAFTALIK/GÜNLÜK"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acOptionGroup, acHeader, , , 300, 700, 8000, 400)
    ctl.Name = "opgGorunum"
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, "opgGorunum", , 500, 750, 300, 300)
    ctl.Name = "optAylik": ctl.OptionValue = 1
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 900, 750, 1500, 300)
    ctl.Caption = "Aylık": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, "opgGorunum", , 2500, 750, 300, 300)
    ctl.Name = "optHaftalik": ctl.OptionValue = 2
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 2900, 750, 1500, 300)
    ctl.Caption = "Haftalık": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.Name, acOptionButton, acHeader, "opgGorunum", , 4500, 750, 300, 300)
    ctl.Name = "optGunluk": ctl.OptionValue = 3
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 4900, 750, 1500, 300)
    ctl.Caption = "Günlük": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acHeader, , , 9000, 720, 2000, 400)
    ctl.Name = "btnGoster": ctl.Caption = "GÖSTER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 500, 14000, 9500)
    ctl.Name = "subTakvim"
    
    Dim strCode As String
    strCode = "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.opgGorunum = 1" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnGoster_Click()" & vbCrLf
    strCode = strCode & "    Select Case Me.opgGorunum" & vbCrLf
    strCode = strCode & "        Case 1" & vbCrLf
    strCode = strCode & "            Me.subTakvim.SourceObject = ""Query.qryAylikNobetDagilimi""" & vbCrLf
    strCode = strCode & "        Case 2" & vbCrLf
    strCode = strCode & "            Me.subTakvim.SourceObject = ""Query.qryRealTimeNobetDurumu""" & vbCrLf
    strCode = strCode & "        Case 3" & vbCrLf
    strCode = strCode & "            Me.subTakvim.SourceObject = ""Query.qryBugununNobetcileri""" & vbCrLf
    strCode = strCode & "    End Select" & vbCrLf
    strCode = strCode & "    Me.subTakvim.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmTakvimGorunumu oluşturuldu"
End Sub

Private Sub Form_NobetDegisimTalepleri_Yap()
    Dim fName As String: fName = "frmNobetDegisimTalepleri"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET DEĞİŞİM TALEPLERİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 16000
    frm.Section(acDetail).Height = 9500
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)

    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 900
    frm.Section(acHeader).BackColor = RGB(233, 30, 99)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 200, 12000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 500, 400, 2500, 600)
    ctl.Name = "btnYeniTalep": ctl.Caption = "YENİ TALEP"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 3200, 400, 2500, 600)
    ctl.Name = "btnYenile": ctl.Caption = "YENİLE"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 5900, 400, 2500, 600)
    ctl.Name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 1200, 15000, 8000)
    ctl.Name = "subDegisimTalepleri"
    ctl.SourceObject = "Table.tblNobetDegisimTalepleri"

    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYeniTalep_Click()" & vbCrLf
    strCode = strCode & "    Ensure_frmNobetDegisimTalepOlustur" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepOlustur""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYenile_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Me.subDegisimTalepleri.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf

    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetDegisimTalepleri oluşturuldu"
End Sub

Private Sub Form_Raporlar_FiltreliPDF_Yap()
    Dim fName As String: fName = "frmRaporlar"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Dim yPos As Long
    Dim raporlar As Variant
    Dim i As Integer
    Dim strCode As String
    Dim mdl As Module

    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    frm.Caption = "RAPOR MERKEZİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 18000
    frm.Section(acDetail).Height = 9000
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(96, 125, 139)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 12000, 500)
    ctl.Caption = "RAPOR MERKEZİ - FİLTRELE, ÖNİZLE, PDF"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ' Filtreler
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 500, 1200, 350): ctl.Caption = "Yıl:" : ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 1800, 500, 1200, 350): ctl.Name = "cmbYil": ctl.RowSourceType = "Value List": ctl.RowSource = "2024;2025;2026;2027;2028"
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 3200, 500, 800, 350): ctl.Caption = "Ay:" : ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 4100, 500, 1000, 350): ctl.Name = "cmbAy": ctl.RowSourceType = "Value List": ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12"
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 5300, 500, 1500, 350): ctl.Caption = "Nöbet Tipi:" : ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 7000, 500, 3000, 350): ctl.Name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query": ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi": ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 10200, 500, 1200, 350): ctl.Caption = "Personel:" : ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 11500, 500, 3500, 350): ctl.Name = "cmbPersonel": ctl.RowSourceType = "Table/Query": ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad": ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    ' Rapor butonları ve PDF
    yPos = 1200
    raporlar = Array( _
        Array("BUGÜNKÜ NÖBETÇİLER", "rptBugunkuNobetciler"), _
        Array("AYLIK NÖBET LİSTESİ", "rptAylikNobetListesi"), _
        Array("PERSONEL NÖBET KARNESİ", "rptPersonelNobetKarnesi"), _
        Array("İZİNLİ GÜNLER", "rptIzinliGunlerListesi"), _
        Array("NÖBET DEĞİŞİM TALEPLERİ", "rptNobetDegisimTalepleriOzeti") _
    )
    For i = 0 To UBound(raporlar)
        Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
        ctl.Name = "btnRapor" & (i + 1): ctl.Caption = raporlar(i)(0): ctl.FontSize = 14: ctl.FontWeight = 700
        ctl.BackColor = RGB(33 + i * 40, 150, 243 - i * 40): ctl.ForeColor = RGB(255, 255, 255)
        Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 9500, yPos, 2000, 700)
        ctl.Name = "btnPDF" & (i + 1): ctl.Caption = "PDF'ye Aktar": ctl.FontSize = 12: ctl.FontWeight = 600
        ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
        yPos = yPos + 900
    Next i
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    For i = 0 To UBound(raporlar)
        strCode = strCode & "Private Sub btnRapor" & (i + 1) & "_Click()" & vbCrLf
        strCode = strCode & "    Call RaporuAc_Filtreli(""" & raporlar(i)(1) & """)" & vbCrLf
        strCode = strCode & "End Sub" & vbCrLf
        strCode = strCode & "Private Sub btnPDF" & (i + 1) & "_Click()" & vbCrLf
        strCode = strCode & "    Call RaporuPDFYap_Filtreli(""" & raporlar(i)(1) & """)" & vbCrLf
        strCode = strCode & "End Sub" & vbCrLf
    Next i
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    Me.cmbYil = Year(Date)" & vbCrLf
    strCode = strCode & "    Me.cmbAy = Month(Date)" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    Set mdl = frm.Module
    mdl.InsertText strCode
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmRaporlar (filtreli+PDF) oluşturuldu"

End Sub

Private Sub Form_NobetCizelgeYazdirma_Yap()
    Dim fName As String: fName = "frmNobetCizelgeYazdirma"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET ÇİZELGE YAZDIRMA"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 6000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(121, 85, 72)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET ÇİZELGE YAZDIRMA VE EXPORT"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 3000: yPos = 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.Name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=True ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Başlangıç:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "txtBaslangic": ctl.Format = """dd/mm/yyyy""": ctl.ShowDatePicker = 1
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Bitiş:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.Name = "txtBitis": ctl.Format = """dd/mm/yyyy""": ctl.ShowDatePicker = 1
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnOnizle": ctl.Caption = "ÖNİZLEME": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnYazdir": ctl.Caption = "YAZDIR": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.Name = "btnExcel": ctl.Caption = "EXCEL'E AKTAR": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 137, 123): ctl.ForeColor = RGB(255, 255, 255)
    
    Dim strCode As String
    strCode = "Private Sub btnOnizle_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptAylikNobetListesi"", acViewPreview" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnYazdir_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tüm alanları doldurunuz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptAylikNobetListesi"", acViewNormal" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    strCode = strCode & "Private Sub btnExcel_Click()" & vbCrLf
    strCode = strCode & "    Dim strSQL As String" & vbCrLf
    strCode = strCode & "    strSQL = ""SELECT * FROM tblNobetler WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND NobetTarihi Between '"" & Format(Me.txtBaslangic,""mm/dd/yyyy"") & ""' AND '"" & Format(Me.txtBitis,""mm/dd/yyyy"") & ""'""" & vbCrLf
    strCode = strCode & "    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, ""qryPersonelNobetIstatistik"", CurrentProject.Path & ""\\NobetCizelgesi_"" & Format(Date,""yyyymmdd"") & "".xlsx"", True" & vbCrLf
    strCode = strCode & "    MsgBox ""Excel'e aktarıldı!"", vbInformation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetCizelgeYazdirma oluşturuldu"
End Sub

Private Sub Form_PersonelPerformansDetay_Yap()
    Dim fName As String: fName = "frmPersonelPerformansDetay"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "PERSONEL PERFORMANS DETAY"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 15000
    frm.Section(acDetail).Height = 10000
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "PERSONEL PERFORMANS VE ADALET ANALİZİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 300, 700, 1500, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.Name, acComboBox, acHeader, , , 1800, 700, 5000, 350)
    ctl.Name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=True ORDER BY Ad, Soyad"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;5000": ctl.BoundColumn = 1
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acHeader, , , 7200, 680, 2000, 400)
    ctl.Name = "btnGoster": ctl.Caption = "GÖSTER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Performans Metrikleri Paneli
    Dim yPos As Long: yPos = 500
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 6000, 400)
    ctl.Caption = "PERFORMANS METRİKLERİ": ctl.FontSize = 12: ctl.FontWeight = 700
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Toplam Nöbet Sayısı:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.Name = "txtToplamNobet": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Hafta Sonu Nöbet:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.Name = "txtHaftaSonu": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Hafta İçi Nöbet:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.Name = "txtHaftaIci": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Toplam Puan:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.Name = "txtToplamPuan": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 700
    
    ' Nöbet Geçmişi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 1000, yPos, 6000, 400)
    ctl.Caption = "NÖBET GEÇMİŞİ": ctl.FontSize = 12: ctl.FontWeight = 700
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 1000, yPos, 12000, 4000)
    ctl.Name = "subGecmis": ctl.SourceObject = "Query.qryPersonelNobetGecmisi"
    
    Dim strCode As String
    strCode = "Private Sub btnGoster_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbPersonel) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Personel seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT COUNT(*) AS Toplam FROM tblNobetler WHERE PersonelID="" & Me.cmbPersonel)" & vbCrLf
    strCode = strCode & "    Me.txtToplamNobet = Nz(rs!Toplam, 0)" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT COUNT(*) AS HS FROM tblNobetler WHERE PersonelID="" & Me.cmbPersonel & "" AND HaftaSonuMu=True"")" & vbCrLf
    strCode = strCode & "    Me.txtHaftaSonu = Nz(rs!HS, 0)" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Me.txtHaftaIci = Val(Nz(Me.txtToplamNobet, 0)) - Val(Nz(Me.txtHaftaSonu, 0))" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT SUM(Puan) AS TopPuan FROM tblPersonelNobetPuanlari WHERE PersonelID="" & Me.cmbPersonel)" & vbCrLf
    strCode = strCode & "    Me.txtToplamPuan = Format(Nz(rs!TopPuan, 0), ""0.00"")" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    Me.subGecmis.Form.Filter = ""PersonelID="" & Me.cmbPersonel" & vbCrLf
    strCode = strCode & "    Me.subGecmis.Form.FilterOn = True" & vbCrLf
    strCode = strCode & "    Me.subGecmis.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmPersonelPerformansDetay oluşturuldu"
End Sub

' ============================================================================================
' RAPORLARI KUR
' ============================================================================================
Private Sub Raporlari_Kur_Nobet_Tam()
    Debug.Print "Raporlar oluşturuluyor..."
    
    ' Yeni raporları çağır (gelişmiş tasarımlar)
    Call Rapor_BugunkuNobetciler_Olustur
    Call Rapor_AylikNobetListesi_Olustur
    Call Rapor_PersonelNobetKarnesi_Olustur
    Call Rapor_IzinliGunlerListesi_Olustur
    Call Rapor_NobetDegisimTalepleriOzeti_Olustur
    
    Debug.Print "? Raporlar oluşturuldu (5 yeni rapor)"
End Sub

' ============================================================================================
' RAPOR OLUŞTURMA FONKSİYONLARI
' ============================================================================================
Private Sub Report_GunlukNobetciListesi_Yap()
    ' Günlük nöbetçi listesi raporu
    Dim rName As String: rName = "rptGunlukNobetciListesi"
    Dim rpt As Report
    Dim ctl As Control
    Dim temp As String
    Dim x As Integer, y As Integer
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Günlük Nöbetçi Listesi"
    rpt.RecordSource = "qryBugununNobetcileri"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    ' Raporun yüklendiğinden emin ol (max 1 sn bekle)
    t0 = Timer
    Do While Not ReportIsLoaded(rName)
        DoEvents
        If Timer - t0 > 1 Then Exit Do
    Loop
    If ReportIsLoaded(rName) Then
        Set rpt = Reports(rName)
    Else
        LogRuntimeError "Rapor_BugunkuNobetciler_Olustur", 0, "Rapor yüklenemedi: " & rName
        Exit Sub
    End If
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    ' Başlık
    rpt.Section(0).Height = 1200
    Set ctl = CreateReportControl(rpt.Name, acLabel, acHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "GÜNLÜK NÖBETÇİ LİSTESİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acHeader, , , 500, 700, 3000, 300)
    ctl.Caption = "Tarih: " & Format(Date, "dd/mm/yyyy")
    ctl.FontSize = 12
    
    ' Detay alanı - Kolon başlıkları
    y = 100
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 500, y, 2500, 300)
    ctl.Caption = "Ad Soyad": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 500, y + 350, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAdSoyad"
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 3200, y, 1500, 300)
    ctl.Caption = "Rütbe": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 3200, y + 350, 1500, 350)
    ctl.ControlSource = "RutbeAdi": ctl.Name = "txtRutbe"
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 4900, y, 2000, 300)
    ctl.Caption = "Nöbet Tipi": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 4900, y + 350, 2000, 350)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    Set ctl = CreateReportControl(rpt.Name, acLabel, acDetail, , , 7100, y, 1500, 300)
    ctl.Caption = "Görev Yeri": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.Name, acTextBox, acDetail, , , 7100, y + 350, 1500, 350)
    ctl.ControlSource = "GörevYeri": ctl.Name = "txtGorevYeri"
    
    rpt.Section(2).Height = 900
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptGunlukNobetciListesi oluşturuldu"
End Sub

Private Sub Report_AylikNobetListesi_Yap()
    Dim rName As String: rName = "rptAylikNobetListesi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Aylık Nöbet Listesi"
    rpt.RecordSource = "qryAylikNobetDagilimi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    ' Başlık
    rpt.Section(0).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "AYLIK NÖBET LİSTESİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    ' Detay
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 800, 350)
    ctl.ControlSource = "Yil": ctl.Name = "txtYil"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 1400, y, 600, 350)
    ctl.ControlSource = "Ay": ctl.Name = "txtAy"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 2100, y, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 4700, y, 2000, 350)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 6800, y, 800, 350)
    ctl.ControlSource = "NobetSayisi": ctl.Name = "txtSayi"
    
    rpt.Section(2).Height = 600
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptAylikNobetListesi oluşturuldu"
End Sub

Private Sub Report_PersonelPerformans_Yap()
    Dim rName As String: rName = "rptPersonelPerformans"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Personel Performans Raporu"
    rpt.RecordSource = "qryPersonelNobetIstatistik"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "PERSONEL PERFORMANS RAPORU"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 3100, y, 1200, 350)
    ctl.ControlSource = "ToplamNobet": ctl.Name = "txtToplam"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 4400, y, 1200, 350)
    ctl.ControlSource = "HaftaSonuNobet": ctl.Name = "txtHS"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5700, y, 1200, 350)
    ctl.ControlSource = "HaftaIciNobet": ctl.Name = "txtHI"
    
    rpt.Section(2).Height = 600
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptPersonelPerformans oluşturuldu"
End Sub

Private Sub Report_OnayBekleyenIslemler_Yap()
    Dim rName As String: rName = "rptOnayBekleyenIslemler"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    Dim sql As String
    
    sql = "SELECT T.TalepID, P.Ad & ' ' & P.Soyad AS AdSoyad, " & _
          "T.EskiNobetTarihi, T.YeniNobetTarihi, NT.TipAdi, T.Aciklama, T.TalepTarihi " & _
          "FROM (tblNobetDegisimTalepleri T INNER JOIN tblPersonel P ON T.TalepEdenPersonelID = P.PersonelID) " & _
          "INNER JOIN tblNobetTipleri NT ON T.NobetTipiID = NT.NobetTipiID " & _
          "WHERE T.OnayDurumu = 'Bekliyor' ORDER BY T.TalepTarihi"
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Onay Bekleyen İşlemler"
    rpt.RecordSource = sql
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 800
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "ONAY BEKLEYEN İŞLEMLER"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 2000, 300)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 2600, y, 1200, 300)
    ctl.ControlSource = "EskiNobetTarihi": ctl.Name = "txtEski": ctl.Format = "dd/mm/yyyy"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 3900, y, 1200, 300)
    ctl.ControlSource = "YeniNobetTarihi": ctl.Name = "txtYeni": ctl.Format = "dd/mm/yyyy"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5200, y, 1500, 300)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    rpt.Section(2).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptOnayBekleyenIslemler oluşturuldu"
End Sub

Private Sub Report_NobetDagilimAnalizi_Yap()
    Dim rName As String: rName = "rptNobetDagilimAnalizi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Nöbet Dağılım Analizi"
    rpt.RecordSource = "qryPersonelNobetDagilimi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 800
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "NÖBET DAĞILIM ANALİZİ"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 2500, 300)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 3100, y, 1800, 300)
    ctl.ControlSource = "GörevYeri": ctl.Name = "txtGorev"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5000, y, 1500, 300)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 6600, y, 800, 300)
    ctl.ControlSource = "NobetSayisi": ctl.Name = "txtSayi"
    
    rpt.Section(2).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptNobetDagilimAnalizi oluşturuldu"
End Sub

Private Sub Report_PersonelNobetKarnesi_Yap()
    Dim rName As String: rName = "rptPersonelNobetKarnesi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Personel Nöbet Karnesi"
    rpt.RecordSource = "qryPersonelNobetGecmisi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 1200
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "PERSONEL NÖBET KARNESİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 700, 2000, 300)
    ctl.Caption = "Personel:"
    Set ctl = CreateReportControl(rName, acTextBox, 0, , , 2600, 700, 3000, 300)
    ctl.ControlSource = "=DLookUp(""Ad & ' ' & Soyad"",""tblPersonel"",""PersonelID="" & [Forms]![frmPersonelPerformansDetay]![cmbPersonel])"
    ctl.Name = "txtPersonelAdi"
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 1500, 300)
    ctl.ControlSource = "NobetTarihi": ctl.Name = "txtTarih": ctl.Format = "dd/mm/yyyy"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 2100, y, 2000, 300)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 4200, y, 1500, 300)
    ctl.ControlSource = "GunTipi": ctl.Name = "txtGunTipi"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5800, y, 1200, 300)
    ctl.ControlSource = "Durum": ctl.Name = "txtDurum"
    
    rpt.Section(2).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptPersonelNobetKarnesi oluşturuldu"
End Sub

Private Sub Report_NobetIstatistikleri_Yap()
    Dim rName As String: rName = "rptNobetIstatistikleri"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Nöbet İstatistikleri"
    rpt.RecordSource = "qryNobetAdaletiAnalizi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "NÖBET İSTATİSTİKLERİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 2000, 300)
    ctl.ControlSource = "AdSoyad": ctl.Name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 2600, y, 900, 300)
    ctl.ControlSource = "ToplamNobet": ctl.Name = "txtToplam"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 3600, y, 900, 300)
    ctl.ControlSource = "HaftaSonuSayisi": ctl.Name = "txtHS"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 4600, y, 900, 300)
    ctl.ControlSource = "HaftaIciSayisi": ctl.Name = "txtHI"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5600, y, 1000, 300)
    ctl.ControlSource = "ToplamPuan": ctl.Name = "txtPuan": ctl.Format = "0.00"
    
    rpt.Section(2).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptNobetIstatistikleri oluşturuldu"
End Sub

Private Sub Report_GrupDagilimi_Yap()
    Dim rName As String: rName = "rptGrupDagilimi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    Dim sql As String
    
    sql = "SELECT NT.TipAdi, P.GörevYeri, COUNT(DISTINCT G.PersonelID) AS PersonelSayisi " & _
          "FROM (tblNobetGruplari G INNER JOIN tblNobetTipleri NT ON G.NobetTipiID = NT.NobetTipiID) " & _
          "INNER JOIN tblPersonel P ON G.PersonelID = P.PersonelID " & _
          "WHERE G.Yil = YEAR(Date()) AND G.Ay = MONTH(Date()) " & _
          "GROUP BY NT.TipAdi, P.GörevYeri " & _
          "ORDER BY NT.TipAdi, P.GörevYeri"
    
    Set rpt = CreateReport
    temp = rpt.Name
    rpt.Caption = "Grup Dağılımı"
    rpt.RecordSource = sql
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(0).Height = 800
    Set ctl = CreateReportControl(rName, acLabel, 0, , , 500, 200, 6000, 400)
    ctl.Caption = "GRUP DAĞILIMI - " & Format(Date, "MMMM YYYY")
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 500, y, 3000, 300)
    ctl.ControlSource = "TipAdi": ctl.Name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 3600, y, 2000, 300)
    ctl.ControlSource = "GörevYeri": ctl.Name = "txtGorev"
    
    Set ctl = CreateReportControl(rName, acTextBox, 2, , , 5700, y, 1000, 300)
    ctl.ControlSource = "PersonelSayisi": ctl.Name = "txtSayi"
    
    rpt.Section(2).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptGrupDagilimi oluşturuldu"
End Sub

' ============================================================================================
' KURULUMU TAMAMLA
' ============================================================================================
Private Sub Kurulum_Tamamla()
    Debug.Print "Kurulum tamamlanıyor..."
    
    Call Kullanici_Rolleri_Olustur
    Call Sistem_Baslangic_Verileri_Yukle
    
    Dim db As DAO.Database
    Set db = CurrentDb
    db.Execute "INSERT INTO tblLog (IslemTarihi, KullaniciID, IslemTuru, Aciklama) VALUES (#" & Format(Now, "mm\/dd\/yyyy hh:nn:ss") & "#, 0, 'Kurulum', 'Sistem kurulumu tamamlandı - Merged Version')"
    Set db = Nothing
    
    Debug.Print "? Kurulum tamamlandı"
End Sub

Private Sub Kullanici_Rolleri_Olustur()
    Debug.Print "  Kullanıcı rolleri kontrol ediliyor..."
End Sub

Private Sub Sistem_Baslangic_Verileri_Yukle()
    Debug.Print "  Sistem başlangıç verileri yükleniyor..."
End Sub

' ============================================================================================
' ============================================================================================
' ARDIŞIK NÖBET KONTROLÜ - msu-nobet2.bas'tan
' ============================================================================================
' ============================================================================================
Private Sub Eksik_Alanlari_Tamamla()
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    
    Debug.Print "Eksik alanlar kontrol ediliyor..."
    
    ' GörevYeri alanı ekle (eğer yoksa)
    If Not Alan_Var_Mi("tblPersonel", "GörevYeri") Then
        db.Execute "ALTER TABLE tblPersonel ADD COLUMN GörevYeri TEXT(100)"
        Debug.Print "  ? tblPersonel.GörevYeri eklendi"
    End If
    
    Debug.Print "? Eksik alanlar tamamlandı"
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
' İNDEKSLER KUR (STUB KALDIRILDI - ZATENImplemented YUKARIDA)
' ============================================================================================

' ============================================================================================
' OTOMATİK NÖBET PLANLAMA ALGORİTMASI - PUBLIC FONKSİYON
' ============================================================================================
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
    Set rs = db.OpenRecordset("SELECT * FROM tblNobetTipleri WHERE NobetTipiID=" & tipID & " AND Aktif=True")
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
        " AND p.Aktif=True ORDER BY p.PersonelID")
    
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
                                       "VALUES (" & tipID & ", " & seciliPersonel & ", #" & Format(tarih, "mm\/dd\/yyyy") & "#, " & IIf(haftaSonu, -1, 0) & ", 'Planlandı', #" & Format(Date, "mm\/dd\/yyyy") & "#, " & Nz(gKullaniciID, 0) & ")"
                            ' Performans puanı hesapla ve kaydet
                            Dim puan As Double
                            puan = IIf(haftaSonu, 2#, 1#)
                            db.Execute "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, Puan, HesaplamaTarihi) " & _
                                       "VALUES (" & seciliPersonel & ", " & yil & ", " & ay & ", " & SqlNumber(puan) & ", #" & Format(Date, "mm\/dd\/yyyy") & "#)"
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

' ============================================================================================
' YARDIMCI FONKSİYONLAR - PLANLAMA İÇİN
' ============================================================================================
Private Function Nobette_Mi(PersonelID As Long, tarih As Date) As Boolean
    ' Personelin belirtilen tarihte herhangi bir nöbeti var mı?
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblNobetler WHERE PersonelID=" & PersonelID & _
                              " AND NobetTarihi=#" & Format(tarih, "mm\/dd\/yyyy") & "#")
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
                              " AND Tarih=#" & Format(tarih, "mm\/dd\/yyyy") & "#")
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

Private Function Tatil_Gunu_Mu(NobetTipiID As Long, tarih As Date) As Boolean
    ' Bu tarih bu nöbet tipi için tatil günü mü?
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblNobetGruplariIzinliGunler WHERE NobetTipiID=" & NobetTipiID & _
                              " AND Tarih=#" & Format(tarih, "mm\/dd\/yyyy") & "#")
    Tatil_Gunu_Mu = (rs!Sayi > 0)
    rs.Close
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
                              " AND NobetTarihi<#" & Format(tarih, "mm\/dd\/yyyy") & "#")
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

' ============================================================================================
' PERFORMANS PUANLARINI HESAPLA - PUBLIC FONKSİYON
' ============================================================================================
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
          "SUM(IIf(ResmiTatilMi=1,1,0)) AS ResmiTatilNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=0 AND HaftaSonuMu=0,1,0)) AS HaftaIciNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=0 AND HaftaSonuMu=1,1,0)) AS HaftaSonuNobetSayisi, " & _
          "SUM(IIf(ResmiTatilMi=1,3, IIf(HaftaSonuMu=1,2,1))) AS ToplamPuan, " & _
          "SUM(IIf(Durum='Onaylandı', IIf(ResmiTatilMi=1,3, IIf(HaftaSonuMu=1,2,1)),0)) AS OnaylananPuan, " & _
          "SUM(IIf(Durum='Planlandı', IIf(ResmiTatilMi=1,3, IIf(HaftaSonuMu=1,2,1)),0)) AS PlanlananPuan, " & _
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
                    Nz(rs!ToplamPuan, 0) & ", " & Nz(rs!HaftaIciNobetSayisi, 0) & ", " & Nz(rs!HaftaSonuNobetSayisi, 0) & ", " & _
                    Nz(rs!ResmiTatilNobetSayisi, 0) & ", " & Nz(rs!PlanlananNobetSayisi, 0) & ", " & Nz(rs!OnaylananNobetSayisi, 0) & ", " & _
                    Nz(rs!PlanlananPuan, 0) & ", " & Nz(rs!OnaylananPuan, 0) & ", " & _
                    IIf(sadeceOnaylanan, Nz(rs!OnaylananPuan, 0), Nz(rs!ToplamPuan, 0)) & ", Date())"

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

' ============================================================================================
' ÇAKIŞMA KONTROLÜ - PUBLIC FONKSİYON
' ============================================================================================
Public Function Cakisma_Kontrol_Et(Optional yil As Variant, Optional ay As Variant) As String
    ' Ardışık nöbetleri ve çakışmaları kontrol et
    ' Döndürür: Sorun raporu veya "OK"
    On Error GoTo Err_Handle
    
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sonuc As String
    Dim filtre As String
    
    Set db = CurrentDb
    sonuc = ""
    
    ' Yıl/ay filtresi oluştur
    If Not IsMissing(yil) And Not IsMissing(ay) Then
        filtre = " WHERE Year(NobetTarihi)=" & yil & " AND Month(NobetTarihi)=" & ay
    Else
        filtre = " WHERE NobetTarihi >= Date()"
    End If
    
    Debug.Print "Çakışma kontrolü başlıyor..."
    
    ' 1. Aynı gün aynı personele birden fazla nöbet atanmış mı?
    Set rs = db.OpenRecordset( _
        "SELECT PersonelID, NobetTarihi, COUNT(*) AS Sayi " & _
        "FROM tblNobetler" & filtre & _
        " GROUP BY PersonelID, NobetTarihi " & _
        "HAVING COUNT(*) > 1")
    
    If Not rs.EOF Then
        sonuc = sonuc & "UYARI: Aynı günde birden fazla nöbet:" & vbCrLf
        Do While Not rs.EOF
            sonuc = sonuc & "  - Personel " & rs!PersonelID & ", " & Format(rs!NobetTarihi, "dd/mm/yyyy") & " (" & rs!Sayi & " nöbet)" & vbCrLf
            rs.MoveNext
        Loop
    End If
    rs.Close
    Set rs = Nothing
    
    ' 2. Ardışık nöbet kontrolü (3 günden az arayla)
    Set rs = db.OpenRecordset( _
        "SELECT n1.PersonelID, n1.NobetTarihi AS Tarih1, n2.NobetTarihi AS Tarih2 " & _
        "FROM tblNobetler n1 INNER JOIN tblNobetler n2 ON n1.PersonelID = n2.PersonelID " & _
        "WHERE n2.NobetTarihi > n1.NobetTarihi AND n2.NobetTarihi < DateAdd('d', 3, n1.NobetTarihi)" & _
        IIf(Len(filtre) > 0, " AND " & Mid(filtre, 8), ""))
    
    If Not rs.EOF Then
        sonuc = sonuc & "UYARI: Ardışık nöbet (3 gün içinde):" & vbCrLf
        Do While Not rs.EOF
            sonuc = sonuc & "  - Personel " & rs!PersonelID & ": " & Format(rs!Tarih1, "dd/mm/yyyy") & " -> " & Format(rs!Tarih2, "dd/mm/yyyy") & vbCrLf
            rs.MoveNext
        Loop
    End If
    rs.Close
    Set rs = Nothing
    
    ' 3. İzinli günde nöbet var mı?
    Set rs = db.OpenRecordset( _
        "SELECT n.PersonelID, n.NobetTarihi, y.IzinTipi " & _
        "FROM tblNobetler n INNER JOIN tblYazilmayacaklar y ON n.PersonelID = y.PersonelID AND n.NobetTarihi = y.Tarih" & _
        filtre)
    
    If Not rs.EOF Then
        sonuc = sonuc & "HATA: İzinli günde nöbet:" & vbCrLf
        Do While Not rs.EOF
            sonuc = sonuc & "  - Personel " & rs!PersonelID & ", " & Format(rs!NobetTarihi, "dd/mm/yyyy") & " (" & rs!IzinTipi & ")" & vbCrLf
            rs.MoveNext
        Loop
    End If
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    
    If Len(sonuc) = 0 Then
        Cakisma_Kontrol_Et = "? Çakışma bulunamadı"
        Debug.Print "? Çakışma kontrolü tamamlandı - sorun yok"
    Else
        Cakisma_Kontrol_Et = sonuc
        Debug.Print "? Çakışma kontrolü tamamlandı - sorunlar bulundu"
    End If
    Exit Function
Err_Handle:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
    Cakisma_Kontrol_Et = "HATA: " & Err.Description
End Function

' ============================================================================================
' BİLDİRİM GÖNDER - PUBLIC FONKSİYON
' ============================================================================================
Public Sub Bildirim_Gonder(aliciPersonelID As Long, Baslik As String, Mesaj As String, tip As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "INSERT INTO tblBildirimler (KullaniciID, Baslik, Mesaj, BildirimTipi, Okundu, OlusturmaTarihi) " & _
               "VALUES (" & aliciPersonelID & ", '" & Baslik & "', '" & Mesaj & "', '" & tip & "', False, Now())"
    
    Set db = Nothing
End Sub

Public Sub Bildirim_ErtesiGunNobet()
    On Error GoTo Err_Handle
    If gPersonelID = 0 Then Exit Sub

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim t As Date
    Dim baslik As String
    Dim mesaj As String
    Dim tip As String

    t = DateAdd("d", 1, Date)
    baslik = "Nöbet Hatırlatma"
    mesaj = "Yarın (" & Format(t, "dd/mm/yyyy") & ") nöbetiniz var."
    tip = "Hatırlatma"

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT NobetID FROM tblNobetler WHERE PersonelID=" & gPersonelID & " AND NobetTarihi=#" & Format(t, "mm\/dd\/yyyy") & "#")

    If Not rs.EOF Then
        If DCount("*", "tblBildirimler", "KullaniciID=" & gPersonelID & " AND Baslik='" & Replace(baslik, "'", "''") & "' AND DateValue(OlusturmaTarihi)=Date()") = 0 Then
            Call Bildirim_Gonder(gPersonelID, baslik, mesaj, tip)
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

' ============================================================================================
' LOG KAYDI - PUBLIC FONKSİYON
' ============================================================================================
Public Sub Logla(KullaniciID As Long, islemTuru As String, Aciklama As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "INSERT INTO tblLog (IslemTarihi, KullaniciID, IslemTuru, Aciklama) " & _
               "VALUES ('" & Format(Now, "mm/dd/yyyy hh:nn:ss") & "', " & KullaniciID & ", '" & islemTuru & "', '" & Aciklama & "')"
    
    Set db = Nothing
End Sub

' ============================================================================================
' V2 - YENİ GELİŞMİŞ PLANLAMA SİSTEMİ FONKSİYONLARI
' ============================================================================================

' Resmi Tatil Kontrolü (tblResmiTatiller)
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
                                   "AND TatilTarihi=#" & Format(tarih, "mm\/dd\/yyyy") & "#")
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

' V2 - Gelişmiş Otomatik Nöbet Planlama (Weighted Round-Robin + Resmi Tatil + Dengeli Dağıtım)
Public Function Otomatik_Nobet_Planla_V2_Weighted(tipID As Long, yil As Integer, ay As Integer) As Boolean
    On Error GoTo Hata
    Dim db As DAO.Database, rs As DAO.Recordset, rsPersonel As DAO.Recordset, rsCheck As DAO.Recordset
    Dim tarih As Date, sonTarih As Date, gun As Integer, gunSayisi As Integer
    Dim DevamlıMı As Boolean, resmiTatilMi As Boolean
    Dim personelListesi() As PersonelAgirlik, personelSayisi As Integer, i As Integer
    Dim personelIndex As Integer, atandi As Boolean, deneme As Integer
    Dim haftaSonu As Boolean, seciliPersonel As Long, puan As Double
    
    Set db = CurrentDb
    Otomatik_Nobet_Planla_V2_Weighted = False
    
    Debug.Print "V2 Planlama başlıyor - Tip:" & tipID & " Yıl:" & yil & " Ay:" & ay
    
    ' 1. Nöbet tipi bilgileri (DevamlıMı alanı)
    Set rs = db.OpenRecordset("SELECT DevamlıMı FROM tblNobetTipleri WHERE NobetTipiID=" & tipID & " AND Aktif=-1")
    If rs.EOF Then
        MsgBox "Nöbet tipi bulunamadı!", vbExclamation
        rs.Close
        Set rs = Nothing
        Set db = Nothing
        Exit Function
    End If
    DevamlıMı = Nz(rs!DevamlıMı, False)
    rs.Close
    Set rs = Nothing
    
    ' 2. Personel listesini ağırlıklı al (Puan + Rütbe + Hafta sonu dengesi)
    ' JOIN yerine subquery kullan (Access uyumlu)
    Set rsPersonel = db.OpenRecordset( _
        "SELECT p.PersonelID, p.RutbeID, " & _
        "(SELECT Nz(SUM(puan.Puan),0) FROM tblPersonelNobetPuanlari puan " & _
        "WHERE puan.PersonelID=p.PersonelID AND puan.Yil=" & yil & " AND puan.Ay=" & ay & ") AS ToplamPuan, " & _
        "(SELECT COUNT(*) FROM tblNobetler n2 " & _
        "WHERE n2.PersonelID=p.PersonelID AND n2.HaftaSonuMu=-1 " & _
        "AND YEAR(n2.NobetTarihi)=" & yil & " AND MONTH(n2.NobetTarihi)=" & ay & ") AS HaftaSonuSayisi " & _
        "FROM tblPersonel p INNER JOIN tblNobetGruplari g ON p.PersonelID=g.PersonelID " & _
        "WHERE g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & " AND p.Aktif=-1 " & _
        "ORDER BY 3, p.RutbeID DESC, 4")
    
    If rsPersonel.RecordCount = 0 Then
        MsgBox "Atanmış personel yok!", vbExclamation
        rsPersonel.Close
        Set rsPersonel = Nothing
        Set rs = Nothing
        Set db = Nothing
        Exit Function
    End If
    
    ' Personel listesini ağırlıklı havuza al
    rsPersonel.MoveLast: rsPersonel.MoveFirst
    personelSayisi = rsPersonel.RecordCount
    ReDim personelListesi(1 To personelSayisi) As PersonelAgirlik
    
    i = 1
    Do While Not rsPersonel.EOF
        personelListesi(i).PersonelID = rsPersonel!PersonelID
        ' Ağırlık = (Düşük Puan×3) + (Yüksek Rütbe×2) + (Az Hafta Sonu×1)
        personelListesi(i).Agirlik = (100 - Nz(rsPersonel!ToplamPuan, 0)) * 3 + Nz(rsPersonel!RutbeID, 1) * 2 + (20 - Nz(rsPersonel!HaftaSonuSayisi, 0))
        i = i + 1
        rsPersonel.MoveNext
    Loop
    rsPersonel.Close
    Set rsPersonel = Nothing
    
    ' 3. Ay bilgileri
    tarih = DateSerial(yil, ay, 1)
    gunSayisi = Day(DateSerial(yil, ay + 1, 0))
    Debug.Print "  Personel: " & personelSayisi & ", Günler: " & gunSayisi & ", DevamlıMı: " & DevamlıMı
    
    ' 4. Her gün için atama (Weighted Round-Robin)
    personelIndex = 1
    For gun = 1 To gunSayisi
        tarih = DateSerial(yil, ay, gun)
        haftaSonu = (Weekday(tarih, 2) >= 6)
        resmiTatilMi = Resmi_Tatil_Mi(tarih)
        
        ' Grup tatil kontrolü (her zaman atla)
        If Tatil_Gunu_Mu(tipID, tarih) Then
            Debug.Print "    " & Format(tarih, "dd/mm/yyyy") & " - Grup tatil, atlanıyor"
            GoTo SonrakiGun
        End If
        
        ' Resmi tatil kontrolü (DevamlıMı=False ise atla)
        If resmiTatilMi And Not DevamlıMı Then
            Debug.Print "    " & Format(tarih, "dd/mm/yyyy") & " - Resmi tatil (DevamlıMı=False), atlanıyor"
            GoTo SonrakiGun
        End If
        
        ' 1 personel ata (ağırlıklı)
        atandi = False
        deneme = 0
        
        Do While Not atandi And deneme < (personelSayisi * 3)
            seciliPersonel = personelListesi(personelIndex).PersonelID
            
            If Not Nobette_Mi(seciliPersonel, tarih) Then
                If Not Izinli_Mi(seciliPersonel, tarih) Then
                    ' Ardışık kontrol (öncesi VE sonrası)
                    If Not Nobette_Mi(seciliPersonel, DateAdd("d", -1, tarih)) And _
                       Not Nobette_Mi(seciliPersonel, DateAdd("d", 1, tarih)) Then
                        
                        ' Puan hesapla (Hafta içi 1x, Hafta sonu 2x, Resmi tatil 3x)
                        If resmiTatilMi Then
                            puan = 3#
                        ElseIf haftaSonu Then
                            puan = 2#
                        Else
                            puan = 1#
                        End If
                        
                        ' Ata
                        db.Execute "INSERT INTO tblNobetler (NobetTipiID, PersonelID, NobetTarihi, HaftaSonuMu, ResmiTatilMi, Durum, KayitTarihi, KaydedenKullaniciID) " & _
                                   "VALUES (" & tipID & ", " & seciliPersonel & ", #" & Format(tarih, "mm\/dd\/yyyy") & "#, " & _
                                   IIf(haftaSonu, -1, 0) & ", " & IIf(resmiTatilMi, -1, 0) & ", 'Planlandı', #" & Format(Date, "mm\/dd\/yyyy") & "#, " & Nz(gKullaniciID, 0) & ")"
                        
                        ' Puan ekle (CHECK: tabloda kayıt var mı?)
                        Set rsCheck = db.OpenRecordset("SELECT PersonelID FROM tblPersonelNobetPuanlari WHERE PersonelID=" & seciliPersonel & " AND Yil=" & yil & " AND Ay=" & ay)
                        If rsCheck.EOF Then
                            rsCheck.Close
                            Set rsCheck = Nothing
                            ' Yeni kayıt
                            db.Execute "INSERT INTO tblPersonelNobetPuanlari (PersonelID, Yil, Ay, ToplamNobetSayisi, HaftaIciNobetSayisi, HaftaSonuNobetSayisi, ToplamPuan, ToplamHaftaIciPuan, ToplamHaftaSonuPuan, GuncellemeTarihi) " & _
                                       "VALUES (" & seciliPersonel & ", " & yil & ", " & ay & ", 1, " & IIf(haftaSonu, 0, 1) & ", " & IIf(haftaSonu, 1, 0) & ", " & SqlNumber(puan) & ", " & SqlNumber(IIf(haftaSonu, 0, puan)) & ", " & SqlNumber(IIf(haftaSonu, puan, 0)) & ", #" & Format(Date, "mm\/dd\/yyyy") & "#)"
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
                                       "GuncellemeTarihi = #" & Format(Date, "mm\/dd\/yyyy") & "# " & _
                                       "WHERE PersonelID=" & seciliPersonel & " AND Yil=" & yil & " AND Ay=" & ay
                        End If
                        
                        atandi = True
                        Debug.Print "    " & Format(tarih, "dd/mm/yyyy") & " - P" & seciliPersonel & " (Puan:" & puan & "x)"
                    End If
                End If
            End If
            
            ' Sonraki personel (round-robin)
            personelIndex = personelIndex + 1
            If personelIndex > personelSayisi Then personelIndex = 1
            deneme = deneme + 1
        Loop
        
        If Not atandi Then Debug.Print "    UYARI: " & Format(tarih, "dd/mm/yyyy") & " atanamadı!"
        
SonrakiGun:
    Next gun
    
    ' rsPersonel zaten Line 4101'de kapatıldı, tekrar kapatma!
    Set db = Nothing
    
    Otomatik_Nobet_Planla_V2_Weighted = True
    Debug.Print "? V2 Planlama tamamlandı"
    Exit Function
    
Hata:
    MsgBox "V2 Planlama hatası: " & Err.Description, vbCritical
    On Error Resume Next
    If Not rsPersonel Is Nothing Then rsPersonel.Close: Set rsPersonel = Nothing
    If Not rsCheck Is Nothing Then rsCheck.Close: Set rsCheck = Nothing
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
    Otomatik_Nobet_Planla_V2_Weighted = False
End Function

' V2 - Gelişmiş Nöbet Planlama Formu (Manuel Taşıma + Renk Kodlama + İstatistikler)
Private Sub Form_NobetPlanlamaV2_Yap()
    Dim fName As String: fName = "frmNobetPlanlamaV2"
    Dim fSubName As String: fSubName = "frmNobetListesiSub"
    Dim frm As Form, frmSub As Form, ctl As Control, temp As String
    
    ' 1. Önce Subform oluştur (Continuous)
    On Error Resume Next
    DoCmd.DeleteObject acForm, fSubName
    On Error GoTo 0
    
    Set frmSub = CreateForm
    temp = frmSub.Name
    frmSub.DefaultView = 2  ' Continuous
    frmSub.RecordSelectors = False
    frmSub.NavigationButtons = False
    ' Alanlar: NobetTarihi, GunAdi, Personel, Gun, Tatil, Durum
    Dim x As Long: x = 500
    Dim y As Long: y = 500
    Dim w As Long: w = 2200
    Dim h As Long: h = 400
    
    ' Doğru X koordinatlarıyla alanları oluştur
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x, y, w, h): ctl.Name = "NobetTarihi": ctl.ControlSource = "NobetTarihi": ctl.Format = "Short Date"
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x + 2300, y, 1500, h): ctl.Name = "GunAdi": ctl.ControlSource = "GunAdi" ' YENİ ALAN
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x + 3900, y, 3000, h): ctl.Name = "Personel": ctl.ControlSource = "Personel"
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x + 7000, y, 1000, h): ctl.Name = "Gun": ctl.ControlSource = "Gun"
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x + 8100, y, 1000, h): ctl.Name = "Tatil": ctl.ControlSource = "Tatil"
    Set ctl = CreateControl(frmSub.Name, acTextBox, acDetail, , , x + 9200, y, 1800, h): ctl.Name = "Durum": ctl.ControlSource = "Durum"
    
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fSubName, acForm, temp
    
    ' 2. Ana form oluştur
    Set frm = CreateForm
    temp = frm.Name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "V2 - GELİŞMİŞ NÖBET PLANLAMA (Ağırlıklı Algoritma)"
    frm.Width = 17000: frm.RecordSelectors = False: frm.NavigationButtons = False
    frm.Section(acDetail).Height = 9000: frm.AutoCenter = True
    
    ' Header
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 900: frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.Name, acLabel, acHeader, , , 200, 200, 6000, 500)
    ctl.Caption = "V2 - GELİŞMİŞ NÖBET PLANLAMA": ctl.FontSize = 18: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 500, 400, 2000, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 2600, 400, 4000, 350)
    ctl.Name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    
    ' Yıl/Ay
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 7000, 400, 800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 7900, 400, 1200, 350)
    ctl.Name = "cmbYil": ctl.RowSourceType = "Value List"
    ctl.RowSource = "2024;2025;2026;2027;2028"
    
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 9400, 400, 700, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 10200, 400, 1500, 350)
    ctl.Name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12"
    
    ' Action Buttons
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 500, 1000, 2500, 700)
    ctl.Name = "btnOtomatikPlanlaV2": ctl.Caption = "OTOMATİK PLANLA (V2 - AĞIRLIKLI)"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 3200, 1000, 2200, 700)
    ctl.Name = "btnListele": ctl.Caption = "LİSTELE"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 5600, 1000, 2200, 700)
    ctl.Name = "btnTasi": ctl.Caption = "TAŞI (Manuel)"
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.Name, acCommandButton, acDetail, , , 8000, 1000, 2000, 700)
    ctl.Name = "btnTemizle": ctl.Caption = "TEMİZLE"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    ' Subform: Nöbet Listesi (Sol Panel) - Daha geniş
    Set ctl = CreateControl(frm.Name, acSubform, acDetail, , , 500, 1900, 11000, 6500)
    ctl.Name = "subNobetler"
    ctl.SourceObject = "Form.frmNobetListesiSub"
    ctl.BorderStyle = 1
    
    ' İstatistik Panel (Sağ) - Sağa kaydırıldı
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 11700, 1900, 4500, 400)
    ctl.Caption = "PERSONEL İSTATİSTİKLERİ (Ağırlıklı Puan)"
    ctl.FontSize = 12: ctl.FontWeight = 700: ctl.BackColor = RGB(0, 96, 100)
    ctl.ForeColor = RGB(255, 255, 255)

    ' İstatistik tipi (Bu Ay / Genel)
    Set ctl = CreateControl(frm.Name, acComboBox, acDetail, , , 11700, 2300, 2200, 350)
    ctl.Name = "cmbIstatistikTip": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Bu Ay;Genel": ctl.BoundColumn = 1

    Set ctl = CreateControl(frm.Name, acListBox, acDetail, , , 11700, 2700, 4500, 5600)
    ctl.Name = "lstIstatistik": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = ""  ' Başlangıçta boş; Form_Load veya listeleme ile doldurulacak
    ctl.ColumnCount = 11: ctl.ColumnWidths = "0;3cm;0.8cm;0.8cm;0.8cm;0.8cm;0.8cm;0.9cm;1cm;1.1cm;1.2cm"
    Set ctl = CreateControl(frm.Name, acLabel, acDetail, , , 11700, 2450, 4500, 300)
    ctl.Caption = "Personel | Toplam | Haftaİçi | HaftaSonu | Resmi | Planlanan | Onaylanan | Plan.Puan | Onay.Puan | ToplamPuan"
    ctl.FontSize = 10: ctl.FontWeight = 700: ctl.BackColor = RGB(240, 240, 240)
    
    ' VBA Code
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbIstatistikTip) Then Me.cmbIstatistikTip = ""Bu Ay""" & vbCrLf
    strCode = strCode & "    If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        Call YukleIstatistikler" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnOtomatikPlanlaV2_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi, yıl ve ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf & vbCrLf
    strCode = strCode & "    If MsgBox(""V2 algoritma ile otomatik planlama yapılacak. Devam?"", vbQuestion + vbYesNo) = vbNo Then Exit Sub" & vbCrLf & vbCrLf
    strCode = strCode & "    If Otomatik_Nobet_Planla_V2_Weighted(Me.cmbNobetTipi, Me.cmbYil, Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""V2 Planlama başarılı!"", vbInformation" & vbCrLf
    strCode = strCode & "        Call btnListele_Click" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub btnListele_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then Exit Sub" & vbCrLf
    strCode = strCode & "    Me.subNobetler.Form.RecordSource = ""SELECT n.NobetID, NobetTarihi, Switch(Weekday(NobetTarihi, 2)=1, 'Pazartesi', Weekday(NobetTarihi, 2)=2, 'Salı', Weekday(NobetTarihi, 2)=3, 'Çarşamba', Weekday(NobetTarihi, 2)=4, 'Perşembe', Weekday(NobetTarihi, 2)=5, 'Cuma', Weekday(NobetTarihi, 2)=6, 'Cumartesi', Weekday(NobetTarihi, 2)=7, 'Pazar') AS GunAdi, Ad & ' ' & Soyad AS Personel, IIf(HaftaSonuMu=-1,'HS','HI') AS Gun, IIf(ResmiTatilMi=-1,'RT','') AS Tatil, Durum FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID WHERE n.NobetTipiID="" & Me.cmbNobetTipi & "" AND YEAR(NobetTarihi)="" & Me.cmbYil & "" AND MONTH(NobetTarihi)="" & Me.cmbAy & "" ORDER BY NobetTarihi"" " & vbCrLf
    strCode = strCode & "    Call Performans_Puanlarini_Hesapla(Me.cmbYil, Me.cmbAy)" & vbCrLf
    strCode = strCode & "    Call YukleIstatistikler" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub YukleIstatistikler()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then Exit Sub" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    Dim viewType As String" & vbCrLf
    strCode = strCode & "    viewType = IIf(IsNull(Me.cmbIstatistikTip), ""Bu Ay"", Me.cmbIstatistikTip)" & vbCrLf
    strCode = strCode & "    sql = ""SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS Personel, Nz(pu.ToplamNobetSayisi,0) AS ToplamNobetSayisi, Nz(pu.HaftaIciNobetSayisi,0) AS HaftaIciNobetSayisi, Nz(pu.HaftaSonuNobetSayisi,0) AS HaftaSonuNobetSayisi, Nz(pu.ResmiTatilNobetSayisi,0) AS ResmiTatilNobetSayisi, Nz(pu.PlanlananNobetSayisi,0) AS PlanlananNobetSayisi, Nz(pu.OnaylananNobetSayisi,0) AS OnaylananNobetSayisi, Nz(pu.PlanlananPuan,0) AS PlanlananPuan, Nz(pu.OnaylananPuan,0) AS OnaylananPuan, Nz(pu.ToplamPuan,0) AS ToplamPuan "" & _" & vbCrLf
    strCode = strCode & "              ""FROM tblPersonel p INNER JOIN tblNobetGruplari g ON p.PersonelID=g.PersonelID LEFT JOIN tblPersonelNobetPuanlari pu ON p.PersonelID=pu.PersonelID AND pu.Yil="" & Me.cmbYil & "" AND pu.Ay="" & Me.cmbAy & "" "" & _" & vbCrLf
    strCode = strCode & "              ""WHERE g.NobetTipiID="" & Me.cmbNobetTipi & "" AND g.Yil="" & Me.cmbYil & "" AND g.Ay="" & Me.cmbAy & "" AND p.Aktif=-1 ORDER BY ToplamPuan DESC""" & vbCrLf
    strCode = strCode & "    Debug.Print ""YukleIstatistikler SQL: "" & sql" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.RowSourceType = ""Table/Query""" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.RowSource = sql" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.ColumnCount = 11" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.Requery" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    MsgBox ""İstatistik yükleme hatası: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    
    strCode = strCode & "Private Sub btnTasi_Click()" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs1 As DAO.Recordset, rs2 As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim s1 As String, s2 As String, d1 As Date, d2 As Date" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then MsgBox ""Önce nöbet tipi ve yıl/ay seçin!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    ' Open modal form to perform manual swap" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmManuelTasi"", , , , , acDialog, Me.cmbNobetTipi & ""|"" & Me.cmbYil & ""|"" & Me.cmbAy" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTemizle_Click()" & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçili ay nöbetleri SİLİNECEK. Emin misiniz?"", vbCritical + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblNobetler WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND YEAR(NobetTarihi)="" & Me.cmbYil & "" AND MONTH(NobetTarihi)="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblPersonelNobetPuanlari WHERE Yil="" & Me.cmbYil & "" AND Ay="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    Set db = Nothing: MsgBox ""Temizlendi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Call btnListele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetPlanlamaV2 oluşturuldu (Weighted algorithm + Manuel taşıma)"
End Sub

' ============================================================================================
