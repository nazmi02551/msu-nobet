Attribute VB_Name = "mod_Helpers"
Option Compare Database
Option Explicit

' === MOD_HELPERS - 33 FONKSIYON ===

Public Sub Tercih_Formunu_Yenile()
    On Error Resume Next
    ' Önce eski formu sil
    DoCmd.Close acForm, "frmPersonelTercihGunler", acSaveNo
    DoCmd.DeleteObject acForm, "frmPersonelTercihGunler"
    On Error GoTo 0
    
    ' Yeniden oluştur
    Call Form_PersonelTercihGunler_Yap
    
    MsgBox "frmPersonelTercihGunler formu yeniden oluşturuldu!", vbInformation
End Sub

Public Sub LogRuntimeError(proc As String, errNum As Long, errDesc As String)
    On Error Resume Next
    Dim fnum As Integer: fnum = FreeFile
    Dim path As String
    path = CurrentProject.path & "\runtime-errors.log"
    Open path For Append As #fnum
    Print #fnum, Now & " | " & proc & " | Err=" & errNum & " | " & errDesc
    Close #fnum
    On Error GoTo 0
End Sub

Public Function ReportInAllReports(name As String) As Boolean
    On Error Resume Next
    Dim obj As AccessObject
    For Each obj In CurrentProject.AllReports
        If obj.name = name Then
            ReportInAllReports = True
            Exit Function
        End If
    Next
    ReportInAllReports = False
    On Error GoTo 0
End Function

Public Function ReportIsLoaded(rName As String) As Boolean
    On Error Resume Next
    Dim rpt As Object
    For Each rpt In Reports
        If rpt.name = rName Then
            ReportIsLoaded = True
            Exit Function
        End If
    Next
    ReportIsLoaded = False
    On Error GoTo 0
End Function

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
        dosya = CurrentProject.path & "\" & raporAdi & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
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
    dosyaAdi = CurrentProject.path & "\" & raporAdi & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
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

Private Sub Create_frmManuelTasi_Internal()
    Dim fName As String: fName = "frmManuelTasi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String

    Dim createdTemp As Boolean: createdTemp = False
    On Error GoTo ErrHandle
    Dim af As AccessObject
    For Each af In CurrentProject.AllForms
        If af.name = fName Then
            Debug.Print "frmManuelTasi zaten mevcut — kalıcı form kullanılacak."
            Exit Sub
        End If
    Next af

    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 1000, 1000, 7000, 500)
    ctl.name = "cmbKaynak"
    ctl.ColumnCount = 2
    ctl.BoundColumn = 1

    ' Hedef combobox
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 1000, 1700, 7000, 500)
    ctl.name = "cmbHedef"
    ctl.ColumnCount = 2
    ctl.BoundColumn = 1

    ' OK button
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 1000, 2400, 3000, 600)
    ctl.name = "btnOK": ctl.Caption = "TAŞI"

    ' Cancel button
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 4200, 2400, 3000, 600)
    ctl.name = "btnCancel": ctl.Caption = "İPTAL"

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

Private Sub Tum_Nesneleri_Temizle()
    On Error Resume Next
    Dim i As Integer
    
    Debug.Print "Mevcut nesneler temizleniyor..."
    
    ' Açık formları kapat
    For i = Forms.Count - 1 To 0 Step -1
        DoCmd.Close acForm, Forms(i).name, acSaveNo
        If Err.Number <> 0 Then
            LogRuntimeError "Tum_Nesneleri_Temizle_CloseForm", Err.Number, "i=" & i & " ErrDesc=" & Err.Description
            Err.Clear
        End If
    Next i
    
    ' Açık raporları kapat
    For i = Reports.Count - 1 To 0 Step -1
        DoCmd.Close acReport, Reports(i).name, acSaveNo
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

Public Sub Ensure_Default_Admin()
    On Error GoTo Err_Handle
    If DCount("*", "tblPersonel") > 0 Then Exit Sub

    Dim salt As String, hash As String
    salt = RandomSalt()
    hash = MD5Hash(salt & "1234" & salt)

    CurrentDb.Execute "INSERT INTO tblPersonel (TCNo, Ad, Soyad, RutbeID, GörevYeri, SifreHash, SifreSalt, YetkiTipi, Aktif, KayitTarihi) VALUES (" & _
                      "'10000000100', 'Admin', 'Admin', 10, 'Karargah', '" & hash & "', '" & salt & "', 'Admin', -1, '" & Format(Date, "yyyy-mm-dd") & "')"
    Exit Sub
Err_Handle:
    Debug.Print "Ensure_Default_Admin hata: " & Err.Number & " - " & Err.Description
End Sub

Public Function RaporVarMi(raporAdi As String) As Boolean
    On Error Resume Next
    RaporVarMi = (DCount("*", "MSysObjects", "Name='" & raporAdi & "' AND Type=-32764") > 0)
End Function

Public Function FormVarMi(formAdi As String) As Boolean
    On Error Resume Next
    FormVarMi = (DCount("*", "MSysObjects", "Name='" & formAdi & "' AND Type=-32768") > 0)
End Function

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

Private Sub Kurulum_Tamamla()
    Debug.Print "Kurulum tamamlanıyor..."
    
    Call Kullanici_Rolleri_Olustur
    Call Sistem_Baslangic_Verileri_Yukle
    
    Dim db As DAO.Database
    Set db = CurrentDb
    db.Execute "INSERT INTO tblLog (IslemTarihi, KullaniciID, IslemTuru, Aciklama) VALUES ('" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "', 0, 'Kurulum', 'Sistem kurulumu tamamlandı - Merged Version')"
    Set db = Nothing
    
    Debug.Print "? Kurulum tamamlandı"
End Sub

Private Sub Kullanici_Rolleri_Olustur()
    Debug.Print "  Kullanıcı rolleri kontrol ediliyor..."
End Sub

Private Sub Sistem_Baslangic_Verileri_Yukle()
    Debug.Print "  Sistem başlangıç verileri yükleniyor..."
End Sub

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
        If tdf.name = tabloAdi Then
            For Each fld In tdf.Fields
                If fld.name = alanAdi Then
                    Alan_Var_Mi = True
                    Exit For
                End If
            Next fld
            Exit For
        End If
    Next tdf
    
    Set db = Nothing
End Function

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

Public Sub Bildirim_Gonder(aliciPersonelID As Long, Baslik As String, Mesaj As String, tip As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "INSERT INTO tblBildirimler (KullaniciID, Baslik, Mesaj, BildirimTipi, Okundu, OlusturmaTarihi) " & _
               "VALUES (" & aliciPersonelID & ", '" & Baslik & "', '" & Mesaj & "', '" & tip & "', 0, Now())"
    
    Set db = Nothing
End Sub

Public Sub Logla(KullaniciID As Long, islemTuru As String, Aciklama As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "INSERT INTO tblLog (IslemTarihi, KullaniciID, IslemTuru, Aciklama) " & _
               "VALUES ('" & Format(Now, "yyyy-mm-dd hh:nn:ss") & "', " & KullaniciID & ", '" & islemTuru & "', '" & Aciklama & "')"
    
    Set db = Nothing
End Sub

Private Function Tercih_Etmiyor_Mu(PersonelID As Long, tarih As Date) As Boolean
    ' Personel bu tarihte nöbet istemez mi? ("İstemiyorum" tercihi var mı?)
    ' Tercih Durumu: Bekliyor veya NULL olanları kontrol et (henüz değerlendirilmemişler)
    ' NOT: Hem "İstemiyorum" hem "Istemiyorum" kontrol edilir (Türkçe karakter sorunu)
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sonuc As Boolean
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblPersonelTercihler " & _
                              "WHERE PersonelID=" & PersonelID & _
                              " AND Tarih=#" & Format(tarih, "yyyy-mm-dd") & "#" & _
                              " AND (TercihTipi='İstemiyorum' OR TercihTipi='Istemiyorum')" & _
                              " AND (Durum='Bekliyor' OR Durum IS NULL)")
    sonuc = (rs!Sayi > 0)
    If sonuc Then Debug.Print "    [TERCIH] P" & PersonelID & " tarih " & Format(tarih, "dd/mm/yyyy") & " istemiyor (Sayi=" & rs!Sayi & ")"
    Tercih_Etmiyor_Mu = sonuc
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Debug.Print "    [TERCIH HATA] Tercih_Etmiyor_Mu: " & Err.Description
    Tercih_Etmiyor_Mu = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Private Function Tercih_Ediyor_Mu(PersonelID As Long, tarih As Date) As Boolean
    ' Personel bu tarihte nöbet ister mi? ("Tercih Ederim" tercihi var mı?)
    ' Sadece Bekliyor durumundakileri kontrol et
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS Sayi FROM tblPersonelTercihler " & _
                              "WHERE PersonelID=" & PersonelID & _
                              " AND Tarih=#" & Format(tarih, "yyyy-mm-dd") & "#" & _
                              " AND TercihTipi='Tercih Ederim'" & _
                              " AND (Durum='Bekliyor' OR Durum IS NULL)")
    Tercih_Ediyor_Mu = (rs!Sayi > 0)
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Debug.Print "    [TERCIH HATA] Tercih_Ediyor_Mu: " & Err.Description
    Tercih_Ediyor_Mu = False
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function

Private Sub Tercih_Durumu_Guncelle(PersonelID As Long, tarih As Date, yeniDurum As String)
    ' Tercih durumunu güncelle (Kabul Edildi / Reddedildi)
    On Error Resume Next
    Dim db As DAO.Database
    Set db = CurrentDb
    
    db.Execute "UPDATE tblPersonelTercihler SET Durum='" & yeniDurum & "' " & _
               "WHERE PersonelID=" & PersonelID & _
               " AND Tarih=#" & Format(tarih, "yyyy-mm-dd") & "#" & _
               " AND (Durum='Bekliyor' OR Durum IS NULL)"
    
    Debug.Print "    [TERCIH] P" & PersonelID & " tarih " & Format(tarih, "dd/mm/yyyy") & " durum -> " & yeniDurum
    Set db = Nothing
End Sub

Private Function Tercih_Eden_PersonelID(tarih As Date, tipID As Long, yil As Integer, ay As Integer) As Long
    ' Bu tarihte nöbet tutmak isteyen personel var mı? (FIFO - OlusturmaTarihi sırasıyla)
    ' Sadece bu nöbet tipine atanmış ve uygun personelleri kontrol et
    On Error GoTo Err_Handle
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Set db = CurrentDb
    
    ' FIFO: OlusturmaTarihi'ne göre sırala, ilk uygun personeli döndür
    Set rs = db.OpenRecordset( _
        "SELECT t.PersonelID FROM tblPersonelTercihler t " & _
        "INNER JOIN tblNobetGruplari g ON t.PersonelID=g.PersonelID " & _
        "WHERE t.Tarih=#" & Format(tarih, "yyyy-mm-dd") & "# " & _
        "AND t.TercihTipi='Tercih Ederim' " & _
        "AND (t.Durum='Bekliyor' OR t.Durum IS NULL) " & _
        "AND g.NobetTipiID=" & tipID & " AND g.Yil=" & yil & " AND g.Ay=" & ay & " " & _
        "ORDER BY t.OlusturmaTarihi")
    
    If rs.EOF Then
        Tercih_Eden_PersonelID = 0
    Else
        Tercih_Eden_PersonelID = rs!PersonelID
    End If
    
    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function
Err_Handle:
    Tercih_Eden_PersonelID = 0
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close: Set rs = Nothing
    Set db = Nothing
End Function


