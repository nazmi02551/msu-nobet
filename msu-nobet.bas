' ========================================
' MSU NOBET SISTEMI - ANA MODUL
' Otomatik olusturuldu: 2026-01-08 01:22
' DIKKAT: Bu dosyayi manuel duzenlemeyin!
' Kaynak: modules/*.bas
' ========================================

Option Compare Database
Option Explicit

' ========================================
' MODUL: mod_Global.bas
' ========================================


' === GLOBAL DEGISKENLER ===
' ========================================
' MSU NOBET SISTEMI - ANA MODUL
' Otomatik olusturuldu: 2026-01-08 00:21
' DIKKAT: Bu dosyayi manuel duzenlemeyin!
' Kaynak: modules/*.bas
' ========================================
' ========================================
' MODUL: mod_Global.bas
' ========================================
' === GLOBAL DEGISKENLER ===
' ========================================
' MSU NOBET SISTEMI - ANA MODUL
' Otomatik olusturuldu: 2026-01-07 02:16
' DIKKAT: Bu dosyayi manuel duzenlemeyin!
' Kaynak: modules/*.bas
' ========================================
' ========================================
' MODUL: mod_Global.bas
' ========================================
' === GLOBAL DEGISKENLER ===
' ========================================
' MSU NOBET SISTEMI - ANA MODUL
' Otomatik olusturuldu: 2026-01-07 00:58
' DIKKAT: Bu dosyayi manuel duzenlemeyin!
' Kaynak: modules/*.bas
' ========================================
' ========================================
' MODUL: mod_Global.bas
' ========================================
' ============================================================================================
' GLOBAL DEĞİŞKENLER - Oturum Bilgileri
' ============================================================================================
Public gKullaniciID As Long
Public gPersonelID As Long
Public gKullaniciAdi As String
Public gAdSoyad As String
Public gRol As String
' ============================================================================================
' SABİTLER - Access Section Constants (Report/Form için)
' ============================================================================================
Public Const acReportHeader As Integer = 1
Public Const acReportFooter As Integer = 2
Public Const acPageHeader As Integer = 3
Public Const acPageFooter As Integer = 4
' ============================================================================================
' V2 - Type Tanımları (Weighted Planning için)
' ============================================================================================
Type PersonelAgirlik
    PersonelID As Long
    Agirlik As Double
End Type
' ========================================
' MODUL: mod_Helpers.bas
' ========================================
' === MOD_HELPERS - 33 FONKSIYON ===
' ========================================
' MODUL: mod_Helpers.bas
' ========================================
' === MOD_HELPERS - 33 FONKSIYON ===
' ========================================
' MODUL: mod_Helpers.bas
' ========================================
' === MOD_HELPERS - 33 FONKSIYON ===


' ========================================
' MODUL: mod_Helpers.bas
' ========================================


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



' ========================================
' MODUL: mod_Tables.bas
' ========================================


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



' ========================================
' MODUL: mod_Queries.bas
' ========================================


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



' ========================================
' MODUL: mod_Forms.bas
' ========================================


' === MOD_FORMS - 46 FONKSIYON ===

Private Sub Form_NobetDegisimAdminOnay_Yap()
    Dim fName As String: fName = "frmNobetDegisimAdminOnay"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 200, 10000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ADMIN ONAY)"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talepler Listesi
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 1000, 10000, 2500)
    ctl.name = "lstTalepler"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT t.TalepID, n.NobetTarihi, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=t.TalepEdenPersonelID) AS TalepEden, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=t.HedefPersonelID) AS TalepEdilen, t.Aciklama FROM tblNobetDegisimTalepleri t LEFT JOIN tblNobetler n ON t.TalepEdenNobetID=n.NobetID WHERE t.AdminOnayDurumu='Bekliyor' AND t.KarsiTarafOnayDurumu='Onaylandı' ORDER BY n.NobetTarihi"
    ctl.ColumnCount = 5: ctl.ColumnWidths = "0;2.5cm;2.5cm;2.5cm;2.5cm"
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 3700, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 2500, 3700, 7000, 350)
    ctl.name = "txtAciklama"
    ctl.Enabled = False
    ' Yeni Talep Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 4300, 2000, 600)
    ctl.name = "btnYeniTalepOlustur"
    ctl.Caption = "YENİ TALEP"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Onayla Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2500, 4300, 2000, 600)
    ctl.name = "btnOnayla"
    ctl.Caption = "ONAYLA"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Reddet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 4700, 4300, 2000, 600)
    ctl.name = "btnReddet"
    ctl.Caption = "REDDET"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 6900, 4300, 2000, 600)
    ctl.name = "btnKapat"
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
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmNobetDegisimTalepOlustur" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepOlustur""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnOnayla_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then MsgBox ""Talep seçiniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    Dim talepID As Long: talepID = Me.lstTalepler.Column(0)" & vbCrLf
    strCode = strCode & "    ' Talep bilgilerini al" & vbCrLf
    strCode = strCode & "    Dim rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(""SELECT t.TalepEdenPersonelID, t.HedefPersonelID, n.NobetTarihi, t.TalepEdenNobetID, t.HedefNobetID FROM tblNobetDegisimTalepleri t LEFT JOIN tblNobetler n ON t.TalepEdenNobetID=n.NobetID WHERE t.TalepID="" & talepID)" & vbCrLf
    strCode = strCode & "    If rs.EOF Then MsgBox ""Talep bulunamadı!"", vbCritical: rs.Close: Set rs = Nothing: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim pA As Long, pB As Long, nobetA As Long, nobetB As Long" & vbCrLf
    strCode = strCode & "    pA = rs!TalepEdenPersonelID: pB = rs!HedefPersonelID: nobetA = rs!TalepEdenNobetID: nobetB = rs!HedefNobetID" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing" & vbCrLf
    strCode = strCode & "    ' Nöbetleri değiştir (PersonelID swap)" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & pB & "" WHERE NobetID="" & nobetA" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetler SET PersonelID="" & pA & "" WHERE NobetID="" & nobetB" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET AdminOnayDurumu='Onaylandı', AdminOnaylayanID="" & gKullaniciID & "", AdminOnayTarihi=Now() WHERE TalepID="" & talepID" & vbCrLf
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
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET AdminOnayDurumu='Reddedildi', AdminOnaylayanID="" & gKullaniciID & "", AdminOnayTarihi=Now() WHERE TalepID="" & Me.lstTalepler.Column(0)""" & vbCrLf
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

Private Sub Form_NobetDegisimOnayla_Yap()
    Dim fName As String: fName = "frmNobetDegisimOnayla"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 200, 10000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ (ONAY/RED)"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talepler Listesi
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 1000, 10000, 2500)
    ctl.name = "lstTalepler"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT t.TalepID, n.NobetTarihi, (SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=t.TalepEdenPersonelID) AS TalepEden, t.Aciklama FROM tblNobetDegisimTalepleri t LEFT JOIN tblNobetler n ON t.TalepEdenNobetID=n.NobetID WHERE t.HedefPersonelID=" & gPersonelID & " AND t.KarsiTarafOnayDurumu='Bekliyor' ORDER BY n.NobetTarihi"
    ctl.ColumnCount = 4: ctl.ColumnWidths = "0;3cm;4cm;4cm"
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 3700, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 2500, 3700, 7000, 350)
    ctl.name = "txtAciklama"
    ctl.Enabled = False
    ' Onayla Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2500, 4300, 2000, 600)
    ctl.name = "btnOnayla"
    ctl.Caption = "ONAYLA"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Reddet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 4700, 4300, 2000, 600)
    ctl.name = "btnReddet"
    ctl.Caption = "REDDET"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 6900, 4300, 2000, 600)
    ctl.name = "btnKapat"
    ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnOnayla_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTalepler) Then MsgBox ""Talep seçiniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET KarsiTarafOnayDurumu='Onaylandı', KarsiTarafOnayTarihi=Now() WHERE TalepID="" & Me.lstTalepler.Column(0)" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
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
    strCode = strCode & "    db.Execute ""UPDATE tblNobetDegisimTalepleri SET KarsiTarafOnayDurumu='Reddedildi', KarsiTarafOnayTarihi=Now() WHERE TalepID="" & Me.lstTalepler.Column(0)" & vbCrLf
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

Private Sub Form_NobetDegisimTalepOlustur_Yap()
    Dim fName As String: fName = "frmNobetDegisimTalepOlustur"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 200, 8000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEBİ OLUŞTUR"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    ' Talep Edilen Tarih
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 800, 1000, 2000, 350)
    ctl.Caption = "Nöbet Tarihi:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3200, 1000, 2500, 350)
    ctl.name = "txtNobetTarihi"
    ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    ' Karşı Taraf (Personel)
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 800, 1600, 2000, 350)
    ctl.Caption = "Değişim Yapılacak Personel:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 3200, 1600, 4000, 350)
    ctl.name = "cmbPersonel"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT p.PersonelID, p.Ad & ' ' & p.Soyad FROM tblPersonel p INNER JOIN tblNobetGruplari ng ON p.PersonelID=ng.PersonelID WHERE p.Aktif=-1 AND p.PersonelID<> " & gPersonelID & " AND ng.Yil=Year(Date()) AND ng.Ay=Month(Date()) ORDER BY p.Ad, p.Soyad"
    ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 800, 2200, 2000, 350)
    ctl.Caption = "Açıklama:"
    ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3200, 2200, 4000, 350)
    ctl.name = "txtAciklama"
    ctl.ControlTipText = "İsteğe bağlı açıklama giriniz."
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 3200, 2800, 2000, 600)
    ctl.name = "btnKaydet"
    ctl.Caption = "TALEP OLUŞTUR"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 14: ctl.FontWeight = 700
    ' Kapat Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 5400, 2800, 1500, 600)
    ctl.name = "btnKapat"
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
    strCode = strCode & "    Dim talepEdenNobetID As Variant, hedefNobetID As Variant, nobetTipiID As Long" & vbCrLf
    strCode = strCode & "    ' Talep edenin bu tarihteki nöbetini bul" & vbCrLf
    strCode = strCode & "    talepEdenNobetID = DLookup(""NobetID"", ""tblNobetler"", ""PersonelID="" & gPersonelID & "" AND NobetTarihi='"" & Format(Me.txtNobetTarihi, ""yyyy-mm-dd"") & ""'"")" & vbCrLf
    strCode = strCode & "    If IsNull(talepEdenNobetID) Then MsgBox ""Bu tarihte nöbetiniz yok!"", vbExclamation: Set db = Nothing: Exit Sub" & vbCrLf
    strCode = strCode & "    ' Hedef personelin bu tarihteki nöbetini bul" & vbCrLf
    strCode = strCode & "    hedefNobetID = DLookup(""NobetID"", ""tblNobetler"", ""PersonelID="" & Me.cmbPersonel & "" AND NobetTarihi='"" & Format(Me.txtNobetTarihi, ""yyyy-mm-dd"") & ""'"")" & vbCrLf
    strCode = strCode & "    If IsNull(hedefNobetID) Then hedefNobetID = 0" & vbCrLf
    strCode = strCode & "    nobetTipiID = DLookup(""NobetTipiID"", ""tblNobetler"", ""NobetID="" & talepEdenNobetID)" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblNobetDegisimTalepleri (TalepEdenPersonelID, HedefPersonelID, TalepEdenNobetID, HedefNobetID, NobetTipiID, Aciklama, OnayDurumu, KarsiTarafOnayDurumu, AdminOnayDurumu, TalepTarihi) VALUES ("" & gPersonelID & "", "" & Me.cmbPersonel & "", "" & talepEdenNobetID & "", "" & hedefNobetID & "", "" & nobetTipiID & "", '"" & Nz(Me.txtAciklama, """") & ""', 'Bekliyor', 'Bekliyor', 'Bekliyor', Now())""" & vbCrLf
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
    Debug.Print "  ? frmNobetDegisimTalepOlustur oluşturuldu"
End Sub

Public Sub Ensure_frmNobetDegisimTalepOlustur()
    If Not FormVarMi("frmNobetDegisimTalepOlustur") Then
        Call Form_NobetDegisimTalepOlustur_Yap
    End If
End Sub

Public Sub Ensure_frmNobetDegisimTalepleri()
    If Not FormVarMi("frmNobetDegisimTalepleri") Then
        Call Form_NobetDegisimTalepleri_Yap
    End If
End Sub

Public Sub Ensure_frmKisiselNobetlerim()
    If Not FormVarMi("frmKisiselNobetlerim") Then
        Call Form_KisiselNobetlerim_Yap
    End If
End Sub

Public Sub Ensure_frmPersonelTercihGunler()
    If Not FormVarMi("frmPersonelTercihGunler") Then
        Call Form_PersonelTercihGunler_Yap
    End If
End Sub

Public Sub Ensure_frmPersonelIzin()
    If Not FormVarMi("frmPersonelIzin") Then
        Call Form_PersonelIzin_Yap_Tam
    End If
End Sub

Public Sub Ensure_frmNobetCakismaKontrol()
    If Not FormVarMi("frmNobetCakismaKontrol") Then
        Call Form_NobetCakismaKontrol_Yap
    End If
End Sub

Public Sub Ensure_frmTakvimGorunumu()
    If Not FormVarMi("frmTakvimGorunumu") Then
        Call Form_TakvimGorunumu_Yap
    End If
End Sub

Public Sub Ensure_frmRaporlar()
    If Not FormVarMi("frmRaporlar") Then
        Call Form_Raporlar_Yap_Tam
    End If
End Sub

Public Sub Ensure_frmBildirimler()
    If Not FormVarMi("frmBildirimler") Then
        Call Form_Bildirimler_Yap_Tam
    End If
End Sub

Public Sub Ensure_frmNobetOnaylama()
    If Not FormVarMi("frmNobetOnaylama") Then
        Call Form_NobetOnaylama_Yap
    End If
End Sub

Public Sub Ensure_frmResmiTatillerYonetimi()
    If Not FormVarMi("frmResmiTatillerYonetimi") Then
        Call Form_ResmiTatillerYonetimi_Yap
    End If
End Sub

Private Sub Form_Login_Yap()
    Dim fName As String: fName = "frmLogin"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , 1000, 500, 6000, 800)
    ctl.BackColor = RGB(0, 51, 102)
    ctl.BackStyle = 1
    ctl.BorderStyle = 0
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, 550, 6000, 700)
    ctl.Caption = "ASKERİ PERSONEL NÖBET TAKİP SİSTEMİ"
    ctl.FontSize = 16
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    ctl.TextAlign = 2
    ctl.BackStyle = 0
    
    ' Kullanıcı Adı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1500, 1800, 1500, 300)
    ctl.Caption = "TC Kimlik No:"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3100, 1800, 3500, 350)
    ctl.name = "txtTCNo"
    ctl.FontSize = 11
    ctl.InputMask = "00000000000"
    
    ' Şifre
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1500, 2400, 1500, 300)
    ctl.Caption = "Şifre:"
    ctl.FontSize = 11
    ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3100, 2400, 3500, 350)
    ctl.name = "txtSifre"
    ctl.FontSize = 11
    ctl.InputMask = "Password"
    
    ' Giriş Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2500, 3200, 3000, 600)
    ctl.name = "btnGiris"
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
    strCode = strCode & "    db.Execute ""UPDATE tblPersonel SET SonGirisTarihi = '"" & Format(Now, ""mm\/dd\/yyyy hh:nn:ss"") & ""' WHERE PersonelID = "" & rs!PersonelID" & vbCrLf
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
    temp = frm.name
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
    frm.Section(acDetail).Height = 9200
    frm.Section(acDetail).BackColor = RGB(245, 245, 245)
    
    ' Header/Footer section'larını oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 1000
    frm.Section(acHeader).BackColor = RGB(0, 51, 102)
    
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 150, 10000, 600)
    ctl.Caption = "NÖBET SİSTEMİ ANA MENÜ"
    ctl.FontSize = 20
    ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Hoşgeldin mesajı
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 750, 10000, 200)
    ctl.name = "lblHosgeldin"
    ctl.Caption = "Hoşgeldiniz"
    ctl.FontSize = 10
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Butonlar (3 sütun x 4 satır)
    Dim btnX As Long, btnY As Long, btnW As Long, btnH As Long, gap As Long
    btnW = 3500: btnH = 800: gap = 200
    
    ' 1. Satır
    btnX = 500: btnY = 500
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnDashboard": ctl.Caption = "DASHBOARD": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnPersonelYonetimi": ctl.Caption = "PERSONEL YÖNETİMİ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnNobetTipleri": ctl.Caption = "NÖBET TİPLERİ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 2. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnNobetGrubu": ctl.Caption = "NÖBET GRUBU ATAMA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnNobetOnaylama": ctl.Caption = "NÖBET ONAYLAMA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 87, 34): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnNobetPlanlamaV2": ctl.Caption = "NÖBET PLANLAMA V2 ?": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnTakvim": ctl.Caption = "TAKVİM GÖRÜNÜMÜ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 150, 136): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 3. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnKisiselNobetlerim": ctl.Caption = "KİŞİSEL NÖBETLERİM": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(103, 58, 183): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnTercihlerim": ctl.Caption = "TERCİHLERİM": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnIzinler": ctl.Caption = "İZİN/HASTALIK": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 193, 7): ctl.ForeColor = RGB(0, 0, 0)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnCakismaKontrol": ctl.Caption = "ÇAKIŞMA KONTROLÜ": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 4. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnDegisimTalepleri": ctl.Caption = "NÖBET DEĞİŞİM": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(233, 30, 99): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnRaporlar": ctl.Caption = "RAPORLAR": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(96, 125, 139): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnBildirimler": ctl.Caption = "BİLDİRİMLER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(63, 81, 181): ctl.ForeColor = RGB(255, 255, 255)
    
    ' 5. Satır
    btnX = 500: btnY = btnY + btnH + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnSistemAyarlari": ctl.Caption = "SİSTEM AYARLARI": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(121, 85, 72): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnResmiTatiller": ctl.Caption = "RESMİ TATİLLER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    
    btnX = btnX + btnW + gap
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, btnY, btnW, btnH)
    ctl.name = "btnCikis": ctl.Caption = "ÇIKIŞ": ctl.FontSize = 12: ctl.FontWeight = 700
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
    strCode = strCode & "            If ControlExists(Me, ""btnNobetPlanlamaV2"") Then Me.btnNobetPlanlamaV2.Visible = False" & vbCrLf
    strCode = strCode & "            If ControlExists(Me, ""btnDegisimTalepleri"") Then Me.btnDegisimTalepleri.Visible = False" & vbCrLf
    strCode = strCode & "            ' Personel için görünür butonlar: Dashboard, Kişisel Nöbetlerim, Tercihlerim, Takvim, İzinler, Raporlar, Bildirimler" & vbCrLf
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
    strCode = strCode & "Private Sub btnNobetOnaylama_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmNobetOnaylama" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetOnaylama""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    ' `btnNobetPlanlama_Click` handler removed (frmNobetPlanlama deprecated)
    strCode = strCode & "Private Sub btnNobetPlanlamaV2_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    ' frmManuelTasi oluşturulmaz; kurulumda oluşturulur" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetPlanlamaV2""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTakvim_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmTakvimGorunumu" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmTakvimGorunumu""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKisiselNobetlerim_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmKisiselNobetlerim" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmKisiselNobetlerim""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTercihlerim_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmPersonelTercihGunler" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelTercihGunler""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnIzinler_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmPersonelIzin" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelIzin""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnCakismaKontrol_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmNobetCakismaKontrol" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetCakismaKontrol""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnDegisimTalepleri_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmNobetDegisimTalepleri" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepleri""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnRaporlar_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmRaporlar" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmRaporlar""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnBildirimler_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmBildirimler" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmBildirimler""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnSistemAyarlari_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmSistemAyarlari""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnResmiTatiller_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Call Ensure_frmResmiTatillerYonetimi" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmResmiTatillerYonetimi""" & vbCrLf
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
    temp = frm.name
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
    
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "ADMIN DASHBOARD - REAL-TIME KONTROL PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' KPI Kartları (2 satır x 3 sütun)
    Dim kpiX As Long, kpiY As Long, kpiW As Long, kpiH As Long, kpiGap As Long
    kpiW = 3500: kpiH = 1500: kpiGap = 200: kpiX = 500: kpiY = 1000
    
    ' KPI 1: Aktif Personel
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(76, 175, 80): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "AKTİF PERSONEL": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtAktifPersonel"
    ctl.ControlSource = "=DCount(""PersonelID"",""tblPersonel"",""Aktif=-1"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(76, 175, 80)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 2: Bu Ayki Nöbet
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(33, 150, 243): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BU AYKI NÖBET": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtBuAyNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(33, 150, 243)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 3: Bugünkü Nöbet
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(255, 152, 0): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "BUGÜNKÜ NÖBET": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtBugunNobet"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""NobetTarihi=Date()"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(255, 152, 0)
    
    ' İkinci satır
    kpiX = 500: kpiY = kpiY + kpiH + kpiGap
    ' KPI 4: Onay Bekleyen
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(244, 67, 54): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ONAY BEKLEYEN": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtOnayBekleyen"
    ctl.ControlSource = "=DCount(""NobetID"",""tblNobetler"",""Durum='Planlandı'"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 42: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(244, 67, 54)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 5: Hafta Sonu Oranı
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(156, 39, 176): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "HAFTA SONU ORANI": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtHaftaSonuOrani"
    ctl.ControlSource = "=Format(DCount(""NobetID"",""tblNobetler"",""HaftaSonuMu=True And Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")/IIf(DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())"")>0,DCount(""NobetID"",""tblNobetler"",""Year(NobetTarihi)=Year(Date()) And Month(NobetTarihi)=Month(Date())""),1),""Percent"")"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 28: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(156, 39, 176)
    
    kpiX = kpiX + kpiW + kpiGap
    ' KPI 6: Adalet Puanı
    Set ctl = CreateControl(frm.name, acRectangle, acDetail, , , kpiX, kpiY, kpiW, kpiH)
    ctl.BackColor = RGB(0, 150, 136): ctl.BackStyle = 1: ctl.BorderStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kpiX + 100, kpiY + 100, kpiW - 200, 300)
    ctl.Caption = "ADALET PUANI": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kpiX + 100, kpiY + 500, kpiW - 200, 700)
    ctl.name = "txtAdaletPuani"
    ctl.ControlSource = "=Nz(DAvg(""ToplamPuan"",""qryNobetAdaletiAnalizi""),0)"
    ctl.Enabled = False: ctl.Locked = True: ctl.FontSize = 32: ctl.FontWeight = 700
    ctl.TextAlign = 2: ctl.BackColor = RGB(255, 255, 255): ctl.BorderStyle = 0
    ctl.ForeColor = RGB(0, 150, 136)
    
    ' Bugünkü Nöbetçiler Listesi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 5500, 6000, 400)
    ctl.Caption = "BUGÜNKÜ NÖBETÇİLER - REAL TIME"
    ctl.FontSize = 14: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 6000, 14000, 3500)
    ctl.name = "lstBugununNobetcileri"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT IIf(n.PersonelID IS NULL, 'RESMİ TATİL', p.Ad & ' ' & p.Soyad) AS Personel, t.TipAdi AS NobetTipi, Nz(p.Sinif,'') AS Sinif, Nz(p.GörevYeri,'') AS GörevYeri, n.Durum FROM ((tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID) INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID) WHERE n.NobetTarihi=Date() ORDER BY t.TipAdi, p.Ad"
    ctl.ColumnCount = 5: ctl.ColumnWidths = "3cm;2.5cm;1.5cm;3cm;2cm": ctl.BorderStyle = 1
    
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL YÖNETİMİ - GÖREV YERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' Arama Paneli
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, 500, 2000, 300)
    ctl.Caption = "TC ile Ara:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3000, 500, 3000, 350)
    ctl.name = "txtAraTCNo": ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 6100, 500, 2000, 400)
    ctl.name = "btnAra": ctl.Caption = "ARA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Form Alanları
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 1200: yGap = 500
    
    ' TC No
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "TC Kimlik No:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.name = "txtTCNo": ctl.ControlSource = "TCNo": ctl.InputMask = "00000000000"
    yPos = yPos + yGap
    
    ' Ad
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Ad:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "txtAd": ctl.ControlSource = "Ad"
    yPos = yPos + yGap
    
    ' Soyad
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Soyad:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "txtSoyad": ctl.ControlSource = "Soyad"
    yPos = yPos + yGap
    
    ' Rütbe
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Rütbe:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbRutbe": ctl.ControlSource = "RutbeID"
    ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT RutbeID, RutbeAdi FROM tblRutbe WHERE Aktif=-1 ORDER BY OncelikSirasi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Görev Yeri
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Görev Yeri:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "txtGorevYeri": ctl.ControlSource = "GörevYeri"
    yPos = yPos + yGap

    ' Yetki
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yetki:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbYetki": ctl.ControlSource = "YetkiTipi"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "Admin;Planlayıcı;Personel;Misafir"
    yPos = yPos + yGap
    
    ' Aktif
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Aktif:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.name = "chkAktif": ctl.ControlSource = "Aktif"
    
    ' Butonlar
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, 4500, 4000, 700)
    ctl.name = "btnKaydet": ctl.Caption = "KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(46, 125, 50): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, 5300, 4000, 600)
    ctl.name = "btnYeni": ctl.Caption = "YENİ KAYIT": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, 6000, 4000, 600)
    ctl.name = "btnSifreSifirla": ctl.Caption = "ŞİFRE SIFIRLA (1234)": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, 6700, 4000, 600)
    ctl.name = "btnKapat": ctl.Caption = "KAPAT": ctl.FontSize = 12: ctl.FontWeight = 700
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "NÖBET TİPLERİ GRUP KİŞİ SAYISI YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' Listbox - Tüm nöbet tipleri
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 300, 10000, 400)
    ctl.Caption = "NÖBET TİPLERİ VE GRUP KİŞİ SAYILARI (Çift tıklayarak düzenleyin)"
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 800, 10000, 5500)
    ctl.name = "lstNobetTipleri": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi, GrupKisiSayisi, ZorlukSeviyesi, IIF(Aktif,'Aktif','Pasif') AS Durum FROM tblNobetTipleri ORDER BY TipAdi"
    ctl.ColumnCount = 5: ctl.ColumnHeads = True
    ctl.ColumnWidths = "0;4000;2000;2000;1500"
    
    ' Düzenleme alanları
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 500: ctrlX = 2500: yPos = 6500
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "txtSeciliTipAdi": ctl.Enabled = False: ctl.Locked = True
    ctl.BackColor = RGB(240, 240, 240)
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX + 5500, yPos, 2000, 300)
    ctl.Caption = "Grup Kişi Sayısı:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX + 6500, yPos, 1500, 350)
    ctl.name = "txtGrupKisiSayisi": ctl.Format = "0"
    yPos = yPos + 500
    
    ' Butonlar
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 3000, 600)
    ctl.name = "btnGuncelle": ctl.Caption = "GÜNCELLE": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX + 3300, yPos, 3000, 600)
    ctl.name = "btnYenile": ctl.Caption = "YENİLE": ctl.FontSize = 12: ctl.FontWeight = 700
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET TİPLERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 500: yGap = 500
    
    ' Tip Adı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "txtTipAdi": ctl.ControlSource = "TipAdi": ctl.FontSize = 11
    yPos = yPos + yGap
    
    ' Zorluk Seviyesi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Zorluk Seviyesi (1-5):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.name = "cmbZorlukSeviyesi": ctl.ControlSource = "ZorlukSeviyesi"
    ctl.RowSourceType = "Value List": ctl.RowSource = "1;2;3;4;5"
    ctl.FontSize = 11
    yPos = yPos + yGap
    
    ' Grup Kişi Sayısı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Grup Kişi Sayısı:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2000, 350)
    ctl.name = "txtGrupKisiSayisi": ctl.ControlSource = "GrupKisiSayisi"
    ctl.FontSize = 11: ctl.Format = "0"
    yPos = yPos + yGap
    
    ' Resmi Tatilde Nöbet Var mı?
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Resmi Tatilde Nöbet Var:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.name = "chkResmiTatildeNobetVar": ctl.ControlSource = "ResmiTatildeNobetVar"
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , ctrlX + 400, yPos, 4000, 300)
    ctl.Caption = "(İşaretlenirse resmi tatillerde de nöbet planlanır)"
    ctl.FontSize = 9: ctl.ForeColor = RGB(120, 120, 120)
    yPos = yPos + yGap
    
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.name = "txtAciklama": ctl.ControlSource = "Aciklama"
    ctl.FontSize = 11: ctl.TextAlign = 1
    yPos = yPos + 900
    
    ' Aktif
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Aktif:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.name = "chkAktif": ctl.ControlSource = "Aktif"
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, 3500, 1900, 600)
    ctl.name = "btnKaydet": ctl.Caption = "KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Yeni Kayıt Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX + 2100, 3500, 1900, 600)
    ctl.name = "btnYeniKayit": ctl.Caption = "YENİ KAYIT": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Sil Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX + 4200, 3500, 1900, 600)
    ctl.name = "btnSil": ctl.Caption = "SİL": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Nöbet Tipi Seçimi için ComboBox (üstte)
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, 200, 1800, 300)
    ctl.Caption = "Mevcut Tipler:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, 200, 4000, 350)
    ctl.name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "PLANLANAN NÖBETLERİ ONAYLA - ADMIN PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)

    ' Filtre Alanları
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 300, 1500, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 2000, 300, 3000, 350)
    ctl.name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;3000": ctl.BoundColumn = 1

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 5500, 280, 1800, 400)
    ctl.name = "btnListele": ctl.Caption = "LİSTELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    ' Planlanan Nöbetler Listesi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 800, 6000, 400)
    ctl.Caption = "PLANLANAN NÖBETLER (ÇOKLU SEÇİM YAPABİLİRSİNİZ)"
    ctl.FontSize = 12: ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 1200, 12000, 5000)
    ctl.name = "lstPlanlananNobetler": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Table/Query": ctl.ColumnCount = 6
    ctl.ColumnWidths = "0;2000;1500;2000;1500;1000": ctl.ColumnHeads = True

    ' Butonlar
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 6500, 3000, 700)
    ctl.name = "btnOnayla": ctl.Caption = "SEÇİLİLERİ ONAYLA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 3700, 6500, 3000, 700)
    ctl.name = "btnReddet": ctl.Caption = "SEÇİLİLERİ REDDET": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 6900, 6500, 3000, 700)
    ctl.name = "btnTumunuOnayla": ctl.Caption = "TÜMÜNÜ ONAYLA": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(139, 195, 74): ctl.ForeColor = RGB(255, 255, 255)

    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnListele_Click()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Nöbet tipi seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Me.lstPlanlananNobetler.RowSource = " & _
                         """SELECT n.NobetID, Format(n.NobetTarihi,'dd/mm/yyyy') AS Tarih, " & _
                         "IIf(n.PersonelID IS NULL, n.Durum, p.Ad & ' ' & p.Soyad) AS Personel, " & _
                         "t.TipAdi, IIf(n.HaftaSonuMu,'Hafta Sonu','Hafta İçi') AS GunTipi, n.Durum " & _
                         "FROM (tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID) " & _
                         "INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID " & _
                         "WHERE n.Durum='Planlandı' AND n.NobetTipiID="" & Me.cmbNobetTipi & "" ORDER BY n.NobetTarihi""" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "NÖBET GRUBU ATAMA - AY BAZLI"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)

    ' Filtre Alanları
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 300, 1500, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 2000, 300, 3000, 350)
    ctl.name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;3000": ctl.BoundColumn = 1

    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 5500, 300, 800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 6300, 300, 1200, 350)
    ctl.name = "txtYil": ctl.Format = "0000": ctl.DefaultValue = "Year(Date())"

    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 7800, 300, 800, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 8600, 300, 1500, 350)
    ctl.name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12": ctl.DefaultValue = "Month(Date())"

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 10500, 280, 1800, 400)
    ctl.name = "btnFiltrele": ctl.Caption = "FİLTRELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)

    ' Sol ListBox - Atanmamış Personel
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 1000, 4000, 400)
    ctl.Caption = "ATANMAMIŞ PERSONEL": ctl.FontSize = 12: ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 1400, 5000, 5500)
    ctl.name = "lstAtanmamis": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Table/Query": ctl.ColumnCount = 3
    ctl.ColumnWidths = "0;2000;2500": ctl.BoundColumn = 1

    ' Orta Butonlar
    Dim btnX As Long: btnX = 5800
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, 2500, 1400, 600)
    ctl.name = "btnEkle": ctl.Caption = "EKLE >": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, 3300, 1400, 600)
    ctl.name = "btnCikar": ctl.Caption = "< ÇIKAR": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, 4200, 1400, 600)
    ctl.name = "btnTumunuEkle": ctl.Caption = "TÜMÜNÜ EKLE >>": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(139, 195, 74): ctl.ForeColor = RGB(255, 255, 255)

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, 5000, 1400, 600)
    ctl.name = "btnTumunuCikar": ctl.Caption = "<< TÜMÜNÜ ÇIKAR": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 87, 34): ctl.ForeColor = RGB(255, 255, 255)

    ' Sağ ListBox - Atanmış Personel
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 7500, 1000, 4000, 400)
    ctl.Caption = "ATANMIŞ PERSONEL (GRUPTA)": ctl.FontSize = 12: ctl.FontWeight = 700

    ' Grup limit bilgisi label'ı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 11800, 1050, 2500, 350)
    ctl.name = "lblGrupLimiti": ctl.Caption = ""
    ctl.FontSize = 10: ctl.FontWeight = 700: ctl.ForeColor = RGB(244, 67, 54)
    ctl.TextAlign = 3 ' Right align

    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 7500, 1400, 5000, 5500)
    ctl.name = "lstAtanmis": ctl.MultiSelect = 2 ' Extended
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
    strCode = strCode & "    Me.lstAtanmamis.RowSource = ""SELECT PersonelID, Ad, Soyad FROM tblPersonel WHERE Aktif=-1 AND PersonelID NOT IN (SELECT PersonelID FROM tblNobetGruplari WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND Yil="" & Me.txtYil & "" AND Ay="" & Me.cmbAy & "") ORDER BY Ad, Soyad""" & vbCrLf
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
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstAtanmamis.ItemsSelected.Count - 1" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay) VALUES ("" & Me.cmbNobetTipi & "", "" & Me.lstAtanmamis.ItemData(Me.lstAtanmamis.ItemsSelected(i)) & "", "" & Me.txtYil & "", "" & Me.cmbAy & "")""" & vbCrLf
    strCode = strCode & "    Next" & vbCrLf
    strCode = strCode & "    On Error GoTo 0" & vbCrLf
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
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    For i = 0 To Me.lstAtanmamis.ListCount - 1" & vbCrLf
    strCode = strCode & "        db.Execute ""INSERT INTO tblNobetGruplari (NobetTipiID, PersonelID, Yil, Ay) VALUES ("" & Me.cmbNobetTipi & "", "" & Me.lstAtanmamis.Column(0, i) & "", "" & Me.txtYil & "", "" & Me.cmbAy & "")""" & vbCrLf
    strCode = strCode & "    Next i" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.btnFiltrele.SetFocus" & vbCrLf
    strCode = strCode & "    Call btnFiltrele_Click" & vbCrLf
    strCode = strCode & "    MsgBox ""Tüm personel gruba eklendi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnTumunuCikar_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tip, Yıl ve Ay seçiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If MsgBox(""Tüm personel bu gruptan çıkarılacak. Emin misiniz?"", vbQuestion + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblNobetGruplari WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND Yil="" & Me.txtYil & "" AND Ay="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.btnFiltrele.SetFocus" & vbCrLf
    strCode = strCode & "    Call btnFiltrele_Click" & vbCrLf
    strCode = strCode & "    MsgBox ""Tüm personel gruptan çıkarıldı!"", vbInformation" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "MANUEL NÖBET PLANLAMA - TEK TEK ATAMA"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 500: yGap = 600
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Nöbet Tarihi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "txtNobetTarihi": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' Personel
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Hafta Sonu
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Hafta Sonu:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.name = "chkHaftaSonu"
    yPos = yPos + yGap
    
    ' Durum
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Durum:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "cmbDurum": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Planlandı;Onaylandı;Tamamlandı;İptal"
    ctl.DefaultValue = """Planlandı"""
    yPos = yPos + yGap + 300
    
    ' Ekle Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnEkle": ctl.Caption = "NÖBET EKLE": ctl.FontSize = 14: ctl.FontWeight = 700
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
    strCode = strCode & "            Me.cmbPersonel.RowSource = ""SELECT p.PersonelID, p.Ad & ' ' & p.Soyad AS AdSoyad FROM tblPersonel p INNER JOIN tblNobetGruplari ng ON p.PersonelID=ng.PersonelID WHERE ng.NobetTipiID="" & Me.cmbNobetTipi & "" AND ng.Yil="" & yil & "" AND ng.Ay="" & ay & "" AND p.Aktif=-1 ORDER BY p.Ad, p.Soyad""" & vbCrLf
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
    strCode = strCode & "             ""VALUES ("" & Me.cmbNobetTipi & "", "" & Me.cmbPersonel & "", '"" & Format(Me.txtNobetTarihi, ""yyyy-mm-dd"") & ""', "" & IIf(Me.chkHaftaSonu,-1,0) & "", '"" & Me.cmbDurum & ""')""" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "PERSONEL İZİN VE YAZILMAYACAK GÜNLER"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 550, 12000, 250)
    ctl.Caption = "Personel arama kutusuna yazarak filtreleyebilirsiniz. Tarih aralığı seçip kaydedin."
    ctl.FontSize = 10: ctl.ForeColor = RGB(220, 220, 220): ctl.BackStyle = 0

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 8500, 600, 3000, 600)
    ctl.name = "btnTemizle": ctl.Caption = "TEMİZLE"
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(0, 0, 0)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 8500, 1300, 3000, 600)
    ctl.name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Dim lblX As Long, ctrlX As Long, yPos As Long, yGap As Long
    lblX = 1000: ctrlX = 3000: yPos = 700: yGap = 700
    
    ' Arama Kutusu
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel Ara:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 5000, 350)
    ctl.name = "txtPersonelAra"
    ctl.ControlTipText = "Ad, soyad veya TCNo ile arama yapın. Yazarken filtrelenir."
    yPos = yPos + yGap
    
    ' Personel Seçimi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 5000, 350)
    ctl.name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad"
    ctl.ColumnCount = 3: ctl.ColumnWidths = "0;1500;3500": ctl.BoundColumn = 1
    yPos = yPos + yGap
    
    ' Başlangıç Tarihi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Başlangıç Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "txtBaslangic": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' Bitiş Tarihi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Bitiş Tarihi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "txtBitis": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    yPos = yPos + yGap
    
    ' İzin Tipi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "İzin Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 3000, 350)
    ctl.name = "cmbIzinTipi": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Yıllık İzin;Mazeret İzni;Hastalık İzni;Diğer"
    ctl.DefaultValue = """Yıllık İzin"""
    yPos = yPos + yGap
    
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Açıklama:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 6000, 800)
    ctl.name = "txtAciklama": ctl.FontSize = 11: ctl.TextAlign = 1
    yPos = yPos + 900
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 5000, 700)
    ctl.name = "btnKaydet": ctl.Caption = "İZİN KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(0, 137, 123): ctl.ForeColor = RGB(255, 255, 255)
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.Enabled = False" & vbCrLf
    strCode = strCode & "        Me.txtPersonelAra.Visible = False" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Me.cmbPersonel.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub txtPersonelAra_Change()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Dim strArama As String" & vbCrLf
    strCode = strCode & "    strArama = Me.txtPersonelAra" & vbCrLf
    strCode = strCode & "    If Len(strArama) > 0 Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.RowSource = ""SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=-1 AND (Ad LIKE '*"" & strArama & ""*' OR Soyad LIKE '*"" & strArama & ""*' OR TCNo LIKE '*"" & strArama & ""*') ORDER BY Ad, Soyad""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.RowSource = ""SELECT PersonelID, TCNo, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad""" & vbCrLf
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
    strCode = strCode & "                 ""VALUES ("" & Me.cmbPersonel & "", '"" & Format(tarih, ""yyyy-mm-dd"") & ""', '"" & Nz(Me.cmbIzinTipi,""Yıllık İzin"") & ""', '"" & Replace(Nz(Me.txtAciklama,""""), ""'"", ""''"") & ""')""" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "RESMİ TATİL GÜNLERİ YÖNETİMİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 3000: yPos = 500
    
    ' Nöbet Tipi Seçimi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX + 4500, yPos, 300, 300)
    ctl.name = "chkTumTipler"
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , ctrlX + 4900, yPos, 2000, 300)
    ctl.Caption = "Tüm Tipler": ctl.FontWeight = 700: ctl.FontSize = 10
    yPos = yPos + 600
    
    ' Yıl ve Ay
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 1200, 350)
    ctl.name = "txtYil": ctl.Format = "0000": ctl.DefaultValue = "Year(Date())"
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , ctrlX + 1500, yPos, 800, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX + 2300, yPos, 1500, 350)
    ctl.name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12": ctl.DefaultValue = "Month(Date())"
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX + 4100, yPos - 20, 2000, 400)
    ctl.name = "btnYukle": ctl.Caption = "GÜNLERİ YÜKLE": ctl.FontSize = 10: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 700
    
    ' Tatil Günleri ListBox
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 8000, 400)
    ctl.Caption = "TATİL GÜNLERİ - ÇOKLU SEÇİM YAPABİLİRSİNİZ"
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , lblX, yPos + 500, 8000, 4500)
    ctl.name = "lstTatilGunleri": ctl.MultiSelect = 2 ' Extended
    ctl.RowSourceType = "Value List": ctl.ColumnCount = 1
    yPos = yPos + 5200
    
    ' Kaydet Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 6000, 700)
    ctl.name = "btnKaydet": ctl.Caption = "SEÇİLİ GÜNLERİ KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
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
    strCode = strCode & "            Set rs = db.OpenRecordset(""SELECT NobetTipiID FROM tblNobetTipleri WHERE Aktif=-1"")" & vbCrLf
    strCode = strCode & "            While Not rs.EOF" & vbCrLf
    strCode = strCode & "                db.Execute ""INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Tarih) VALUES ("" & rs!NobetTipiID & "", '"" & Format(tarih, ""yyyy-mm-dd"") & ""')""" & vbCrLf
    strCode = strCode & "                rs.MoveNext" & vbCrLf
    strCode = strCode & "            Wend" & vbCrLf
    strCode = strCode & "            rs.Close" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            db.Execute ""INSERT INTO tblNobetGruplariIzinliGunler (NobetTipiID, Tarih) VALUES ("" & Me.cmbNobetTipi & "", '"" & Format(tarih, ""yyyy-mm-dd"") & ""')""" & vbCrLf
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

Private Sub Form_ResmiTatillerYonetimi_Yap()
    Dim fName As String: fName = "frmResmiTatillerYonetimi"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "RESMİ TATİLLER YÖNETİMİ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 14000
    frm.RecordSource = "tblResmiTatiller"
    frm.Section(acDetail).Height = 8500
    
    ' Header/Footer oluştur
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 900
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    frm.Section(acFooter).Height = 900
    
    ' Header - Başlık
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 500, 200, 8000, 400)
    ctl.Caption = "RESMİ TATİLLER YÖNETİMİ"
    ctl.FontSize = 16: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255)
    
    ' Detail Section - DataSheet Subform
    Dim subY As Long: subY = 300
    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 500, subY, 13000, 6000)
    ctl.name = "subResmiTatiller"
    ctl.SourceObject = "Table.tblResmiTatiller"
    ctl.BorderStyle = 1
    
    ' Footer - Action Buttons
    Dim btnY As Long: btnY = 200
    Dim btnX As Long: btnX = 500
    
    ' YENİ KAYIT butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acFooter, , , btnX, btnY, 2200, 600)
    ctl.name = "btnYeniKayit": ctl.Caption = "YENİ KAYIT"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 11: ctl.FontWeight = 700
    
    ' YENİ YILA KOPYALA butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acFooter, , , btnX + 2400, btnY, 3000, 600)
    ctl.name = "btnYeniYilaKopyala": ctl.Caption = "YENİ YILA KOPYALA"
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 11: ctl.FontWeight = 700
    
    ' SİL butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acFooter, , , btnX + 5600, btnY, 2000, 600)
    ctl.name = "btnSil": ctl.Caption = "SİL"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 11: ctl.FontWeight = 700
    
    ' KAPAT butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acFooter, , , btnX + 7800, btnY, 1800, 600)
    ctl.name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(96, 125, 139): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 11: ctl.FontWeight = 700
    
    ' VBA Code ekle
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    ' Subform'u yenile" & vbCrLf
    strCode = strCode & "    Me.subResmiTatiller.Requery" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYeniKayit_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yeni kayıt modu" & vbCrLf
    strCode = strCode & "    DoCmd.GoToRecord , , acNewRec" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnYeniYilaKopyala_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Yıl seçim input box" & vbCrLf
    strCode = strCode & "    Dim hedefYil As String" & vbCrLf
    strCode = strCode & "    hedefYil = InputBox(""Tatilleri hangi yıla kopyalamak istiyorsunuz?"", ""Yeni Yıl"", Year(Date) + 1)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If hedefYil = """" Then Exit Sub" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Not IsNumeric(hedefYil) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Geçerli bir yıl giriniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Fonksiyon çağrısı (msu-nobet.bas'ta Resmi_Tatiller_Yeni_Yil_Kopyala fonksiyonu olmalı)" & vbCrLf
    strCode = strCode & "    Resmi_Tatiller_Yeni_Yil_Kopyala CLng(hedefYil)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Subform'u yenile" & vbCrLf
    strCode = strCode & "    Me.subResmiTatiller.Requery" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Tatiller "" & hedefYil & "" yılına kopyalandı!"", vbInformation" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnSil_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If MsgBox(""Seçili kaydı silmek istediğinize emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
    strCode = strCode & "        DoCmd.RunCommand acCmdDeleteRecord" & vbCrLf
    strCode = strCode & "        Me.subResmiTatiller.Requery" & vbCrLf
    strCode = strCode & "        MsgBox ""Kayıt silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    If Err.Number = 2046 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Silinecek kayıt seçili değil!"", vbExclamation" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    ' VBA modülüne kodu ekle
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmResmiTatillerYonetimi oluşturuldu (Admin only)"
End Sub

Private Sub Form_Raporlar_Yap_Tam()
    Dim fName As String: fName = "frmRaporlar"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "RAPOR MERKEZİ - ÖNZLEME VE YAZDIR"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim yPos As Long: yPos = 800
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.name = "btnRapor1": ctl.Caption = "BUGÜNKÜ NÖBETÇİLER": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.name = "btnRapor2": ctl.Caption = "AYLIK NÖBET LİSTESİ": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.name = "btnRapor3": ctl.Caption = "PERSONEL PERFORMANS RAPORU": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.name = "btnRapor4": ctl.Caption = "ONAY BEKLEYEN İŞLEMLER": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
    ctl.name = "btnRapor5": ctl.Caption = "NÖBET DAĞILIM ANALİZİ": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    
    Dim strCode As String
    strCode = "Private Sub btnRapor1_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    Dim rptName As String: rptName = ""rptBugunkuNobetciler""" & vbCrLf
    strCode = strCode & "    If Not RaporVarMi(rptName) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Rapor bulunamadı: "" & rptName, vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport rptName, acViewPreview" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Rapor açılamadı: "" & Err.Description, vbCritical" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "BİLDİRİMLER - SİSTEM MESAJLARI"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(33, 33, 33)
    
    Set ctl = CreateControl(frm.name, acCheckBox, acHeader, , , 300, 700, 300, 300)
    ctl.name = "chkSadeceOkunmamis"
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 700, 700, 2000, 300)
    ctl.Caption = "Sadece Okunmamış": ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acHeader, , , 3000, 680, 2500, 350)
    ctl.name = "btnFiltrele": ctl.Caption = "FİLTRELE": ctl.FontSize = 11: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 500, 300, 12000, 7500)
    ctl.name = "subBildirimler": ctl.SourceObject = "Table.tblBildirimler"
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 8000, 3000, 600)
    ctl.name = "btnOkunduIsaretle": ctl.Caption = "OKUNDU İŞARETLE": ctl.FontSize = 12: ctl.FontWeight = 700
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "SİSTEM AYARLARI - YÖNETİM PANELİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 4000: yPos = 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Otomatik Yedekleme:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acCheckBox, acDetail, , , ctrlX, yPos, 300, 300)
    ctl.name = "chkOtoYedek": ctl.ControlSource = "OtomatikYedekleme"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Yedekleme Saklama Süresi (Gün):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.name = "txtYedekSure": ctl.ControlSource = "YedekSaklamaSuresi": ctl.Format = "0"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Bildirim Gönderim Süresi (Gün):": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.name = "txtBildirimSure": ctl.ControlSource = "BildirimGonderimSuresi": ctl.Format = "0"
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 2800, 300)
    ctl.Caption = "Max Ardışık Nöbet:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 1500, 350)
    ctl.name = "txtMaxArdisik": ctl.ControlSource = "MaxArdisikNobet": ctl.Format = "0"
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnKaydet": ctl.Caption = "AYARLARI KAYDET": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(69, 90, 100): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 900
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnYedekAl": ctl.Caption = "MANUEL YEDEK AL": ctl.FontSize = 14: ctl.FontWeight = 700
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "TAKVİM GÖRÜNÜMÜ - AYLIK/HAFTALIK/GÜNLÜK"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acOptionGroup, acHeader, , , 300, 700, 8000, 400)
    ctl.name = "opgGorunum"
    Set ctl = CreateControl(frm.name, acOptionButton, acHeader, "opgGorunum", , 500, 750, 300, 300)
    ctl.name = "optAylik": ctl.OptionValue = 1
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 900, 750, 1500, 300)
    ctl.Caption = "Aylık": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.name, acOptionButton, acHeader, "opgGorunum", , 2500, 750, 300, 300)
    ctl.name = "optHaftalik": ctl.OptionValue = 2
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 2900, 750, 1500, 300)
    ctl.Caption = "Haftalık": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.name, acOptionButton, acHeader, "opgGorunum", , 4500, 750, 300, 300)
    ctl.name = "optGunluk": ctl.OptionValue = 3
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 4900, 750, 1500, 300)
    ctl.Caption = "Günlük": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acCommandButton, acHeader, , , 9000, 720, 2000, 400)
    ctl.name = "btnGoster": ctl.Caption = "GÖSTER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 500, 500, 14000, 9500)
    ctl.name = "subTakvim"
    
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 200, 12000, 500)
    ctl.Caption = "NÖBET DEĞİŞİM TALEPLERİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 400, 2500, 600)
    ctl.name = "btnYeniTalep": ctl.Caption = "YENİ TALEP"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 3200, 400, 2500, 600)
    ctl.name = "btnYenile": ctl.Caption = "YENİLE"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 5900, 400, 2500, 600)
    ctl.name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700

    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 500, 1200, 15000, 8000)
    ctl.name = "subDegisimTalepleri"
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 12000, 500)
    ctl.Caption = "RAPOR MERKEZİ - FİLTRELE, ÖNİZLE, PDF"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ' Filtreler
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 500, 1200, 350): ctl.Caption = "Yıl:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 1800, 500, 1200, 350): ctl.name = "cmbYil": ctl.RowSourceType = "Value List": ctl.RowSource = "2024;2025;2026;2027;2028"
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 3200, 500, 800, 350): ctl.Caption = "Ay:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 4100, 500, 1000, 350): ctl.name = "cmbAy": ctl.RowSourceType = "Value List": ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12"
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 5300, 500, 1500, 350): ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 7000, 500, 3000, 350): ctl.name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query": ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi": ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 10200, 500, 1200, 350): ctl.Caption = "Personel:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 11500, 500, 3500, 350): ctl.name = "cmbPersonel": ctl.RowSourceType = "Table/Query": ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad": ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    ' Rapor butonları ve PDF
    yPos = 1200
    raporlar = Array( _
        Array("BUGÜNKÜ NÖBETÇİLER", "rptBugunkuNobetciler"), _
        Array("AYLIK NÖBET LİSTESİ", "rptAylikNobetListesi"), _
        Array("PERSONEL NÖBET KARNESİ", "rptPersonelNobetKarnesi"), _
        Array("İZİNLİ GÜNLER", "rptIzinliGunlerListesi"), _
        Array("NÖBET DEĞİŞİM TALEPLERİ", "rptNobetDegisimTalepleriOzeti"), _
        Array("HAFTA SONU DAĞILIMI", "rptHaftaSonuDagilimi"), _
        Array("YILLIK NÖBET ÖZETİ", "rptYillikNobetOzeti") _
    )
    For i = 0 To UBound(raporlar)
        Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2000, yPos, 7000, 700)
        ctl.name = "btnRapor" & (i + 1): ctl.Caption = raporlar(i)(0): ctl.FontSize = 14: ctl.FontWeight = 700
        ctl.BackColor = RGB(33 + i * 40, 150, 243 - i * 40): ctl.ForeColor = RGB(255, 255, 255)
        Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 9500, yPos, 2000, 700)
        ctl.name = "btnPDF" & (i + 1): ctl.Caption = "PDF'ye Aktar": ctl.FontSize = 12: ctl.FontWeight = 600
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 8000, 500)
    ctl.Caption = "NÖBET ÇİZELGE YAZDIRMA VE EXPORT"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim lblX As Long, ctrlX As Long, yPos As Long
    lblX = 1000: ctrlX = 3000: yPos = 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , ctrlX, yPos, 4000, 350)
    ctl.name = "cmbNobetTipi"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;4000": ctl.BoundColumn = 1
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Başlangıç:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "txtBaslangic": ctl.Format = """dd/mm/yyyy""": ctl.ShowDatePicker = 1
    yPos = yPos + 600
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , lblX, yPos, 1800, 300)
    ctl.Caption = "Bitiş:": ctl.FontWeight = 700: ctl.FontSize = 11
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , ctrlX, yPos, 2500, 350)
    ctl.name = "txtBitis": ctl.Format = """dd/mm/yyyy""": ctl.ShowDatePicker = 1
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnOnizle": ctl.Caption = "ÖNİZLEME": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnYazdir": ctl.Caption = "YAZDIR": ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    yPos = yPos + 800
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , ctrlX, yPos, 4000, 700)
    ctl.name = "btnExcel": ctl.Caption = "EXCEL'E AKTAR": ctl.FontSize = 14: ctl.FontWeight = 700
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
    strCode = strCode & "    strSQL = ""SELECT * FROM tblNobetler WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND NobetTarihi Between '"" & Format(Me.txtBaslangic,""yyyy-mm-dd"") & ""' AND '"" & Format(Me.txtBitis,""yyyy-mm-dd"") & ""'""" & vbCrLf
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
    temp = frm.name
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
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 100, 10000, 500)
    ctl.Caption = "PERSONEL PERFORMANS VE ADALET ANALİZİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 700, 1500, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    Set ctl = CreateControl(frm.name, acComboBox, acHeader, , , 1800, 700, 5000, 350)
    ctl.name = "cmbPersonel"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS AdSoyad FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad"
    ctl.ColumnCount = 2: ctl.ColumnWidths = "0;5000": ctl.BoundColumn = 1
    
    Set ctl = CreateControl(frm.name, acCommandButton, acHeader, , , 7200, 680, 2000, 400)
    ctl.name = "btnGoster": ctl.Caption = "GÖSTER": ctl.FontSize = 12: ctl.FontWeight = 700
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Performans Metrikleri Paneli
    Dim yPos As Long: yPos = 500
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 6000, 400)
    ctl.Caption = "PERFORMANS METRİKLERİ": ctl.FontSize = 12: ctl.FontWeight = 700
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Toplam Nöbet Sayısı:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.name = "txtToplamNobet": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Hafta Sonu Nöbet:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.name = "txtHaftaSonu": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Hafta İçi Nöbet:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.name = "txtHaftaIci": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 3000, 300)
    ctl.Caption = "Toplam Puan:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 4000, yPos, 2000, 350)
    ctl.name = "txtToplamPuan": ctl.Enabled = False: ctl.Locked = True
    yPos = yPos + 700
    
    ' Nöbet Geçmişi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 6000, 400)
    ctl.Caption = "NÖBET GEÇMİŞİ": ctl.FontSize = 12: ctl.FontWeight = 700
    yPos = yPos + 500
    
    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 1000, yPos, 12000, 4000)
    ctl.name = "subGecmis": ctl.SourceObject = "Query.qryPersonelNobetGecmisi"
    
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

Private Sub Report_GunlukNobetciListesi_Yap()
    ' Günlük nöbetçi listesi raporu
    Dim rName As String: rName = "rptGunlukNobetciListesi"
    Dim rpt As Report
    Dim ctl As Control
    Dim temp As String
    Dim x As Integer, y As Integer
    Dim t0 As Single
    
    Set rpt = CreateReport
    temp = rpt.name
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
    rpt.Section(acReportHeader).Height = 1200
    Set ctl = CreateReportControl(rpt.name, acLabel, acHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "GÜNLÜK NÖBETÇİ LİSTESİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Set ctl = CreateReportControl(rpt.name, acLabel, acHeader, , , 500, 700, 3000, 300)
    ctl.Caption = "Tarih: " & Format(Date, "dd/mm/yyyy")
    ctl.FontSize = 12
    
    ' Detay alanı - Kolon başlıkları
    y = 100
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 500, y, 2500, 300)
    ctl.Caption = "Ad Soyad": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 500, y + 350, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.name = "txtAdSoyad"
    
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 3200, y, 1500, 300)
    ctl.Caption = "Rütbe": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 3200, y + 350, 1500, 350)
    ctl.ControlSource = "RutbeAdi": ctl.name = "txtRutbe"
    
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 4900, y, 2000, 300)
    ctl.Caption = "Nöbet Tipi": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 4900, y + 350, 2000, 350)
    ctl.ControlSource = "TipAdi": ctl.name = "txtTip"
    
    Set ctl = CreateReportControl(rpt.name, acLabel, acDetail, , , 7100, y, 1500, 300)
    ctl.Caption = "Görev Yeri": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rpt.name, acTextBox, acDetail, , , 7100, y + 350, 1500, 350)
    ctl.ControlSource = "GörevYeri": ctl.name = "txtGorevYeri"
    
    rpt.Section(acDetail).Height = 900
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptGunlukNobetciListesi oluşturuldu"
End Sub

Private Sub Report_AylikNobetListesi_Yap()
    Dim rName As String: rName = "rptAylikNobetListesi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Aylık Nöbet Listesi"
    rpt.RecordSource = "qryAylikNobetDagilimi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)

    ' Report Header/Footer section'larını GARANTİLİ aç
    On Error Resume Next
    DoCmd.RunCommand acCmdReportHdrFtr
    On Error GoTo 0

    ' Başlık (Report Header)
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 15000, 400)
    ctl.Caption = "AYLIK NÖBET LİSTESİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2

    ' Detay (Detail)
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 800, 350)
    ctl.ControlSource = "Yil": ctl.name = "txtYil"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 1400, y, 600, 350)
    ctl.ControlSource = "Ay": ctl.name = "txtAy"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 2100, y, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.name = "txtAd"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 4700, y, 2000, 350)
    ctl.ControlSource = "TipAdi": ctl.name = "txtTip"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 6800, y, 800, 350)
    ctl.ControlSource = "NobetSayisi": ctl.name = "txtSayi"

    rpt.Section(acDetail).Height = 600

    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptAylikNobetListesi oluşturuldu"
End Sub

Private Sub Report_PersonelPerformans_Yap()
    Dim rName As String: rName = "rptPersonelPerformans"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Personel Performans Raporu"
    rpt.RecordSource = "qryPersonelNobetIstatistik"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
        On Error Resume Next
        DoCmd.RunCommand acCmdReportHdrFtr
        On Error GoTo 0

    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "PERSONEL PERFORMANS RAPORU"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 2500, 350)
    ctl.ControlSource = "AdSoyad": ctl.name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3100, y, 1200, 350)
    ctl.ControlSource = "ToplamNobet": ctl.name = "txtToplam"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 4400, y, 1200, 350)
    ctl.ControlSource = "HaftaSonuNobet": ctl.name = "txtHS"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5700, y, 1200, 350)
    ctl.ControlSource = "HaftaIciNobet": ctl.name = "txtHI"
    
    rpt.Section(acDetail).Height = 600
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptPersonelPerformans oluşturuldu"
End Sub

Private Sub Report_OnayBekleyenIslemler_Yap()
    Dim rName As String: rName = "rptOnayBekleyenIslemler"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    Dim sql As String
    
    sql = "SELECT T.TalepID, " & _
          "(SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=T.TalepEdenPersonelID) AS TalepEden, " & _
          "(SELECT Ad & ' ' & Soyad FROM tblPersonel WHERE PersonelID=T.HedefPersonelID) AS Hedef, " & _
          "(SELECT NobetTarihi FROM tblNobetler WHERE NobetID=T.TalepEdenNobetID) AS TalepEdenNobet, " & _
          "(SELECT NobetTarihi FROM tblNobetler WHERE NobetID=T.HedefNobetID) AS HedefNobet, " & _
          "T.Aciklama, T.TalepTarihi, T.OnayDurumu, T.KarsiTarafOnayDurumu, T.AdminOnayDurumu " & _
          "FROM tblNobetDegisimTalepleri T " & _
          "WHERE T.OnayDurumu='Bekliyor' OR T.KarsiTarafOnayDurumu='Bekliyor' OR T.AdminOnayDurumu='Bekliyor' " & _
          "ORDER BY T.TalepTarihi DESC"
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Onay Bekleyen İşlemler"
    rpt.RecordSource = sql
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(acReportHeader).Height = 1000
        On Error Resume Next
        DoCmd.RunCommand acCmdReportHdrFtr
        On Error GoTo 0

    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 17000, 500)
    ctl.Caption = "ONAY BEKLEYEN NÖBET DEĞİŞİM TALEPLERİ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.TextAlign = 2
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    
    ' Kolon başlıkları
    Dim y As Integer: y = 50
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 300, y, 2500, 300)
    ctl.Caption = "Talep Eden": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 300, y + 350, 2500, 350)
    ctl.ControlSource = "TalepEden": ctl.name = "txtTalepEden"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 2900, y, 2500, 300)
    ctl.Caption = "Hedef Kişi": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 2900, y + 350, 2500, 350)
    ctl.ControlSource = "Hedef": ctl.name = "txtHedef"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 5500, y, 2000, 300)
    ctl.Caption = "Talep Eden Nöbet": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5500, y + 350, 2000, 350)
    ctl.ControlSource = "TalepEdenNobet": ctl.name = "txtTalepNobet": ctl.Format = "dd/mm/yyyy"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 7600, y, 2000, 300)
    ctl.Caption = "Hedef Nöbet": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 7600, y + 350, 2000, 350)
    ctl.ControlSource = "HedefNobet": ctl.name = "txtHedefNobet": ctl.Format = "dd/mm/yyyy"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 9700, y, 1500, 300)
    ctl.Caption = "Karşı Onay": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 9700, y + 350, 1500, 350)
    ctl.ControlSource = "KarsiTarafOnayDurumu": ctl.name = "txtKarsi"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 11300, y, 1500, 300)
    ctl.Caption = "Admin Onay": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 11300, y + 350, 1500, 350)
    ctl.ControlSource = "AdminOnayDurumu": ctl.name = "txtAdmin"
    
    Set ctl = CreateReportControl(rName, acLabel, acDetail, , , 12900, y, 2000, 300)
    ctl.Caption = "Talep Tarihi": ctl.FontWeight = 700
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 12900, y + 350, 2000, 350)
    ctl.ControlSource = "TalepTarihi": ctl.name = "txtTarih": ctl.Format = "dd/mm/yyyy"
    
    rpt.Section(acDetail).Height = 900
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptOnayBekleyenIslemler oluşturuldu"
End Sub

Private Sub Report_NobetDagilimAnalizi_Yap()
    Dim rName As String: rName = "rptNobetDagilimAnalizi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Nöbet Dağılım Analizi"
    rpt.RecordSource = "qryPersonelNobetDagilimi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
        On Error Resume Next
        DoCmd.RunCommand acCmdReportHdrFtr
        On Error GoTo 0

    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(acReportHeader).Height = 800
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "NÖBET DAĞILIM ANALİZİ"
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 2500, 300)
    ctl.ControlSource = "AdSoyad": ctl.name = "txtAd"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3100, y, 1800, 300)
    ctl.ControlSource = "GörevYeri": ctl.name = "txtGorev"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5000, y, 1500, 300)
    ctl.ControlSource = "TipAdi": ctl.name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 6600, y, 800, 300)
    ctl.ControlSource = "NobetSayisi": ctl.name = "txtSayi"
    
    rpt.Section(acDetail).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptNobetDagilimAnalizi oluşturuldu"
End Sub

Private Sub Report_PersonelNobetKarnesi_Yap()
    Dim rName As String: rName = "rptPersonelNobetKarnesi"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Personel Nöbet Karnesi"
    rpt.RecordSource = "qryPersonelNobetGecmisi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)

    ' Report Header/Footer section'larını aktif et
    On Error Resume Next
    DoCmd.RunCommand acCmdReportHdrFtr
    On Error GoTo 0

    rpt.Section(acReportHeader).Height = 1200
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "PERSONEL NÖBET KARNESİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2

    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 700, 2000, 300)
    ctl.Caption = "Personel:"
    Set ctl = CreateReportControl(rName, acTextBox, acReportHeader, , , 2600, 700, 3000, 300)
    ctl.ControlSource = "=DLookUp(""Ad & ' ' & Soyad"",""tblPersonel"",""PersonelID="" & [Forms]![frmPersonelPerformansDetay]![cmbPersonel])"
    ctl.name = "txtPersonelAdi"

    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 1500, 300)
    ctl.ControlSource = "NobetTarihi": ctl.name = "txtTarih": ctl.Format = "dd/mm/yyyy"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 2100, y, 2000, 300)
    ctl.ControlSource = "TipAdi": ctl.name = "txtTip"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 4200, y, 1500, 300)
    ctl.ControlSource = "GunTipi": ctl.name = "txtGunTipi"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5800, y, 1200, 300)
    ctl.ControlSource = "Durum": ctl.name = "txtDurum"

    rpt.Section(acDetail).Height = 500

    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptPersonelNobetKarnesi oluşturuldu"
End Sub

Private Sub Report_NobetIstatistikleri_Yap()
    Dim rName As String: rName = "rptNobetIstatistikleri"
    Dim rpt As Report
    Dim temp As String
    Dim ctl As Control
    
    Set rpt = CreateReport
    temp = rpt.name
    rpt.Caption = "Nöbet İstatistikleri"
    rpt.RecordSource = "qryNobetAdaletiAnalizi"
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)

    ' Report Header/Footer section'larını aktif et
    On Error Resume Next
    DoCmd.RunCommand acCmdReportHdrFtr
    On Error GoTo 0

    rpt.Section(acReportHeader).Height = 1000
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "NÖBET İSTATİSTİKLERİ"
    ctl.FontSize = 16: ctl.FontWeight = 700: ctl.TextAlign = 2

    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 2000, 300)
    ctl.ControlSource = "AdSoyad": ctl.name = "txtAd"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 2600, y, 900, 300)
    ctl.ControlSource = "ToplamNobet": ctl.name = "txtToplam"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3600, y, 900, 300)
    ctl.ControlSource = "HaftaSonuSayisi": ctl.name = "txtHS"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 4600, y, 900, 300)
    ctl.ControlSource = "HaftaIciSayisi": ctl.name = "txtHI"

    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5600, y, 1000, 300)
    ctl.ControlSource = "ToplamPuan": ctl.name = "txtPuan": ctl.Format = "0.00"

    rpt.Section(acDetail).Height = 500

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
    temp = rpt.name
    rpt.Caption = "Grup Dağılımı"
    rpt.RecordSource = sql
    DoCmd.Save acReport, temp
    DoCmd.Close acReport, temp
    DoCmd.Rename rName, acReport, temp
    DoCmd.OpenReport rName, acDesign
    Set rpt = Reports(rName)
    
    ' Report Header/Footer section'larını aktif et
    DoCmd.RunCommand acCmdReportHdrFtr
    
    rpt.Section(acReportHeader).Height = 800
    Set ctl = CreateReportControl(rName, acLabel, acReportHeader, , , 500, 200, 6000, 400)
    ctl.Caption = "GRUP DAĞILIMI - " & Format(Date, "MMMM YYYY")
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.TextAlign = 2
    
    Dim y As Integer: y = 100
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 500, y, 3000, 300)
    ctl.ControlSource = "TipAdi": ctl.name = "txtTip"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 3600, y, 2000, 300)
    ctl.ControlSource = "GörevYeri": ctl.name = "txtGorev"
    
    Set ctl = CreateReportControl(rName, acTextBox, acDetail, , , 5700, y, 1000, 300)
    ctl.ControlSource = "PersonelSayisi": ctl.name = "txtSayi"
    
    rpt.Section(acDetail).Height = 500
    
    DoCmd.Close acReport, rName, acSaveYes
    Debug.Print "  ? rptGrupDagilimi oluşturuldu"
End Sub

Private Sub Form_NobetPlanlamaV2_Yap()
    Dim fName As String: fName = "frmNobetPlanlamaV2"
    Dim fSubName As String: fSubName = "frmNobetListesiSub"
    Dim frm As Form, frmSub As Form, ctl As Control, temp As String
    
    ' 1. Önce Subform oluştur (Continuous)
    On Error Resume Next
    DoCmd.DeleteObject acForm, fSubName
    On Error GoTo 0
    
    Set frmSub = CreateForm
    temp = frmSub.name
    frmSub.DefaultView = 2  ' Continuous
    frmSub.RecordSelectors = False
    frmSub.NavigationButtons = False
    ' Alanlar: NobetTarihi, GunAdi, Personel, Gun, Tatil, Durum
    Dim x As Long: x = 500
    Dim y As Long: y = 500
    Dim w As Long: w = 2200
    Dim h As Long: h = 400
    
    ' Doğru X koordinatlarıyla alanları oluştur
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x, y, w, h): ctl.name = "NobetTarihi": ctl.ControlSource = "NobetTarihi": ctl.Format = "Short Date"
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x + 2300, y, 1500, h): ctl.name = "GunAdi": ctl.ControlSource = "GunAdi" ' YENİ ALAN
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x + 3900, y, 3000, h): ctl.name = "Personel": ctl.ControlSource = "Personel"
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x + 7000, y, 1000, h): ctl.name = "Gun": ctl.ControlSource = "Gun"
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x + 8100, y, 1000, h): ctl.name = "Tatil": ctl.ControlSource = "Tatil"
    Set ctl = CreateControl(frmSub.name, acTextBox, acDetail, , , x + 9200, y, 1800, h): ctl.name = "Durum": ctl.ControlSource = "Durum"
    
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fSubName, acForm, temp
    
    ' 2. Ana form oluştur
    Set frm = CreateForm
    temp = frm.name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "V2 - GELİŞMİŞ NÖBET PLANLAMA (Ağırlıklı Algoritma)"
    frm.Width = 17000: frm.RecordSelectors = False: frm.NavigationButtons = False
    frm.AutoCenter = True
    
    ' Header/Footer sections oluştur (ÖNCE)
    DoCmd.RunCommand acCmdFormHdrFtr
    
    ' Section properties ayarla (SONRA)
    frm.Section(acDetail).Height = 9000
    frm.Section(acHeader).Height = 900: frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 200, 200, 6000, 500)
    ctl.Caption = "V2 - GELİŞMİŞ NÖBET PLANLAMA": ctl.FontSize = 18: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackStyle = 0
    
    ' Nöbet Tipi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 400, 2000, 300)
    ctl.Caption = "Nöbet Tipi:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 2600, 400, 4000, 350)
    ctl.name = "cmbNobetTipi": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT NobetTipiID, TipAdi FROM tblNobetTipleri WHERE Aktif=-1 ORDER BY TipAdi"
    ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    
    ' Yıl/Ay
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 7000, 400, 800, 300)
    ctl.Caption = "Yıl:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 7900, 400, 1200, 350)
    ctl.name = "cmbYil": ctl.RowSourceType = "Value List"
    ctl.RowSource = "2024;2025;2026;2027;2028"
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 9400, 400, 700, 300)
    ctl.Caption = "Ay:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 10200, 400, 1500, 350)
    ctl.name = "cmbAy": ctl.RowSourceType = "Value List"
    ctl.RowSource = "1;2;3;4;5;6;7;8;9;10;11;12"
    
    ' Action Buttons
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 1000, 2500, 700)
    ctl.name = "btnOtomatikPlanlaV2": ctl.Caption = "OTOMATİK PLANLA (V2 - AĞIRLIKLI)"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 3200, 1000, 2200, 700)
    ctl.name = "btnListele": ctl.Caption = "LİSTELE"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 5600, 1000, 2200, 700)
    ctl.name = "btnTasi": ctl.Caption = "TAŞI (Manuel)"
    ctl.BackColor = RGB(255, 152, 0): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 8000, 1000, 2000, 700)
    ctl.name = "btnTemizle": ctl.Caption = "TEMİZLE"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    ' Subform: Nöbet Listesi (Sol Panel) - Daha geniş
    Set ctl = CreateControl(frm.name, acSubform, acDetail, , , 500, 1900, 11000, 6500)
    ctl.name = "subNobetler"
    ctl.SourceObject = "Form.frmNobetListesiSub"
    ctl.BorderStyle = 1
    
    ' İstatistik Panel (Sağ) - Sağa kaydırıldı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 11700, 1900, 4500, 400)
    ctl.Caption = "PERSONEL İSTATİSTİKLERİ (Ağırlıklı Puan)"
    ctl.FontSize = 12: ctl.FontWeight = 700: ctl.BackColor = RGB(0, 96, 100)
    ctl.ForeColor = RGB(255, 255, 255)

    ' İstatistik tipi (Genel / Bu Ay) - Genel default
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 11700, 2300, 2200, 350)
    ctl.name = "cmbIstatistikTip": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Genel;Bu Ay": ctl.BoundColumn = 1: ctl.DefaultValue = """Genel"""

    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 11700, 2700, 4800, 5600)
    ctl.name = "lstIstatistik": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = ""  ' Başlangıçta boş; Form_Load veya listeleme ile doldurulacak
    ctl.ColumnCount = 7: ctl.ColumnWidths = "0;3.5cm;1cm;1cm;1cm;1cm;1cm"
    ctl.ColumnHeads = True  ' Sutun baslikları SQL'den gelir
    
    ' VBA Code
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbIstatistikTip) Then Me.cmbIstatistikTip = ""Bu Ay""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub cmbIstatistikTip_AfterUpdate()" & vbCrLf
    strCode = strCode & "    Call YukleIstatistikler" & vbCrLf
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
    strCode = strCode & "    Me.subNobetler.Form.RecordSource = ""SELECT n.NobetID, NobetTarihi, " & _
                         "Switch(Weekday(NobetTarihi, 2)=1, 'Pazartesi', Weekday(NobetTarihi, 2)=2, 'Salı', " & _
                         "Weekday(NobetTarihi, 2)=3, 'Çarşamba', Weekday(NobetTarihi, 2)=4, 'Perşembe', " & _
                         "Weekday(NobetTarihi, 2)=5, 'Cuma', Weekday(NobetTarihi, 2)=6, 'Cumartesi', " & _
                         "Weekday(NobetTarihi, 2)=7, 'Pazar') AS GunAdi, " & _
                         "IIf(n.PersonelID IS NULL, n.Durum, p.Ad & ' ' & p.Soyad) AS Personel, " & _
                         "IIf(HaftaSonuMu=-1,'HS','HI') AS Gun, " & _
                         "IIf(ResmiTatilMi=-1,'RT','') AS Tatil, n.Durum " & _
                         "FROM tblNobetler n LEFT JOIN tblPersonel p ON n.PersonelID=p.PersonelID " & _
                         "WHERE n.NobetTipiID="" & Me.cmbNobetTipi & "" " & _
                         "AND YEAR(NobetTarihi)="" & Me.cmbYil & "" " & _
                         "AND MONTH(NobetTarihi)="" & Me.cmbAy & "" ORDER BY NobetTarihi"" " & vbCrLf
    strCode = strCode & "    Call Performans_Puanlarini_Hesapla(Me.cmbYil, Me.cmbAy)" & vbCrLf
    strCode = strCode & "    Call YukleIstatistikler" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf

    strCode = strCode & "Private Sub YukleIstatistikler()" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then Exit Sub" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' tblNobetGruplari'ndan baslayarak LEFT JOIN ile nobetlere baglan" & vbCrLf
    strCode = strCode & "    ' Boylece nobet olmasa bile gruba atanmis personel gorulur" & vbCrLf
    strCode = strCode & "    If Nz(Me.cmbIstatistikTip, ""Genel"") = ""Bu Ay"" Then" & vbCrLf
    strCode = strCode & "        ' Bu Ay: Secili ay/yil grubu + o aydaki nobetler" & vbCrLf
    strCode = strCode & "        sql = ""SELECT g.PersonelID, "" & _" & vbCrLf
    strCode = strCode & "              ""p.Ad & ' ' & p.Soyad & ' (' & Nz(r.RutbeAdi,'') & ')' AS Personel, "" & _" & vbCrLf
    strCode = strCode & "              ""COUNT(n.NobetID) AS Toplam, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(n.HaftaSonuMu=0 AND n.ResmiTatilMi=0,1,0)) AS HI, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(n.HaftaSonuMu=-1,1,0)) AS HS, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(n.ResmiTatilMi=-1,1,0)) AS RT, "" & _" & vbCrLf
    strCode = strCode & "              ""Nz(SUM(IIf(n.ResmiTatilMi=-1,3,IIf(n.HaftaSonuMu=-1,2,1))),0) AS Puan "" & _" & vbCrLf
    strCode = strCode & "              ""FROM ((tblNobetGruplari g "" & _" & vbCrLf
    strCode = strCode & "              ""INNER JOIN tblPersonel p ON g.PersonelID=p.PersonelID) "" & _" & vbCrLf
    strCode = strCode & "              ""LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID) "" & _" & vbCrLf
    strCode = strCode & "              ""LEFT JOIN tblNobetler n ON g.PersonelID=n.PersonelID "" & _" & vbCrLf
    strCode = strCode & "              ""AND n.NobetTipiID=g.NobetTipiID "" & _" & vbCrLf
    strCode = strCode & "              ""AND Year(n.NobetTarihi)=g.Yil AND Month(n.NobetTarihi)=g.Ay "" & _" & vbCrLf
    strCode = strCode & "              ""WHERE g.NobetTipiID="" & Me.cmbNobetTipi & "" "" & _" & vbCrLf
    strCode = strCode & "              ""AND g.Yil="" & Me.cmbYil & "" AND g.Ay="" & Me.cmbAy & "" "" & _" & vbCrLf
    strCode = strCode & "              ""GROUP BY g.PersonelID, p.Ad, p.Soyad, r.RutbeAdi "" & _" & vbCrLf
    strCode = strCode & "              ""ORDER BY 7 DESC""" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        ' Genel: Secili nobet tipindeki tum nobetler (gruptan bagimsiz)" & vbCrLf
    strCode = strCode & "        sql = ""SELECT n.PersonelID, "" & _" & vbCrLf
    strCode = strCode & "              ""p.Ad & ' ' & p.Soyad & ' (' & Nz(r.RutbeAdi,'') & ')' AS Personel, "" & _" & vbCrLf
    strCode = strCode & "              ""COUNT(*) AS Toplam, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(HaftaSonuMu=0 AND ResmiTatilMi=0,1,0)) AS HI, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(HaftaSonuMu=-1,1,0)) AS HS, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(ResmiTatilMi=-1,1,0)) AS RT, "" & _" & vbCrLf
    strCode = strCode & "              ""SUM(IIf(ResmiTatilMi=-1,3,IIf(HaftaSonuMu=-1,2,1))) AS Puan "" & _" & vbCrLf
    strCode = strCode & "              ""FROM (tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID) "" & _" & vbCrLf
    strCode = strCode & "              ""LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID "" & _" & vbCrLf
    strCode = strCode & "              ""WHERE n.NobetTipiID="" & Me.cmbNobetTipi & "" "" & _" & vbCrLf
    strCode = strCode & "              ""GROUP BY n.PersonelID, p.Ad, p.Soyad, r.RutbeAdi "" & _" & vbCrLf
    strCode = strCode & "              ""ORDER BY 7 DESC""" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Debug.Print ""YukleIstatistikler SQL: "" & sql" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.RowSource = sql" & vbCrLf
    strCode = strCode & "    Me.lstIstatistik.Requery" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    Debug.Print ""Istatistik hatasi: "" & Err.Description" & vbCrLf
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
    strCode = strCode & "    If MsgBox(""Seçili ay nöbetleri SİLİNECEK ve puanlar yeniden hesaplanacak. Emin misiniz?"", vbCritical + vbYesNo) = vbNo Then Exit Sub" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database: Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblNobetler WHERE NobetTipiID="" & Me.cmbNobetTipi & "" AND YEAR(NobetTarihi)="" & Me.cmbYil & "" AND MONTH(NobetTarihi)="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    db.Execute ""DELETE FROM tblPersonelNobetPuanlari WHERE Yil="" & Me.cmbYil & "" AND Ay="" & Me.cmbAy" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    ' Genel puanları yeniden hesapla (silinen nöbetlerin puanları düşsün)" & vbCrLf
    strCode = strCode & "    Call Tum_Genel_Puanlari_Yeniden_Hesapla" & vbCrLf
    strCode = strCode & "    MsgBox ""Temizlendi ve puanlar güncellendi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Call btnListele_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetPlanlamaV2 oluşturuldu (Weighted algorithm + Manuel taşıma)"
End Sub

Private Sub Form_PersonelTercihGunler_Yap()
    Dim fName As String: fName = "frmPersonelTercihGunler"
    Dim frm As Form, ctl As Control, temp As String
    
    Set frm = CreateForm
    temp = frm.name
    DoCmd.Save acForm, temp: DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET TERCİHLERİM"
    frm.Width = 14000: frm.AutoCenter = True
    frm.RecordSelectors = False: frm.NavigationButtons = False
    frm.RecordSource = ""
    
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acDetail).Height = 7500
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(156, 39, 176)
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 200, 200, 10000, 500)
    ctl.Caption = "NÖBET TERCİHLERİM"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    ctl.BackStyle = 0
    
    ' --- GİRİŞ ALANI ---
    ' Bilgi etiketi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 200, 12500, 350)
    ctl.name = "lblBilgi"
    ctl.Caption = "* Sadece gelecek ay için tercih girebilirsiniz. Aynı tarihe tek tercih girilebilir."
    ctl.FontSize = 9: ctl.ForeColor = RGB(100, 100, 100): ctl.FontItalic = True
    
    ' Personel (Admin/Planlayıcı için)
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 650, 1800, 300)
    ctl.Caption = "Personel:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 2400, 650, 4500, 350)
    ctl.name = "cmbPersonel": ctl.RowSourceType = "Table/Query"
    ctl.RowSource = "SELECT PersonelID, Ad & ' ' & Soyad AS Personel FROM tblPersonel WHERE Aktif=-1 ORDER BY Ad, Soyad"
    ctl.ColumnCount = 2: ctl.BoundColumn = 1: ctl.ColumnWidths = "0;4cm"
    
    ' Tarih
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 1100, 1800, 300)
    ctl.Caption = "Tarih:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 2400, 1100, 2200, 350)
    ctl.name = "txtTarih": ctl.Format = "Short Date"
    ctl.InputMask = "00/00/0000;0;_"
    
    ' Tercih Tipi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 5000, 1100, 1800, 300)
    ctl.Caption = "Tercih:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 6900, 1100, 2500, 350)
    ctl.name = "cmbTercihTipi": ctl.RowSourceType = "Value List"
    ctl.RowSource = "Tercih Ederim;İstemiyorum"
    ctl.DefaultValue = """İstemiyorum"""
    
    ' Açıklama
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 1550, 1800, 300)
    ctl.Caption = "Açıklama:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 2400, 1550, 7000, 350)
    ctl.name = "txtAciklama"
    
    ' Butonlar
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 500, 2100, 2200, 550)
    ctl.name = "btnKaydet": ctl.Caption = "?? KAYDET"
    ctl.BackColor = RGB(76, 175, 80): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 2800, 2100, 2200, 550)
    ctl.name = "btnTemizle": ctl.Caption = "?? TEMİZLE"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 5100, 2100, 2200, 550)
    ctl.name = "btnSil": ctl.Caption = "??? SİL"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    ' --- TERCİH LİSTESİ ---
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 500, 2800, 3000, 300)
    ctl.Caption = "TERCİH LİSTESİ": ctl.FontWeight = 700: ctl.FontSize = 11
    
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 500, 3150, 13000, 4000)
    ctl.name = "lstTercihler": ctl.RowSourceType = "Table/Query"
    ctl.ColumnCount = 7
    ctl.ColumnWidths = "0;3cm;2.5cm;2.5cm;3cm;3cm;0"
    ctl.ColumnHeads = True
    ' Varsayılan olarak tüm tercihleri göster
    ctl.RowSource = "SELECT t.TercihID, p.Ad & ' ' & p.Soyad AS Personel, Format(t.Tarih, 'dd/mm/yyyy') AS Tarih, t.TercihTipi, IIf(t.Durum='Kabul Edildi', 'Kabul', IIf(t.Durum='Reddedildi', 'Red', 'Bekliyor')) AS Sonuc, t.Aciklama, t.Durum FROM tblPersonelTercihler t INNER JOIN tblPersonel p ON t.PersonelID=p.PersonelID ORDER BY t.OlusturmaTarihi DESC"
    
    ' VBA Kodu
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Gelecek ay için varsayılan tarih" & vbCrLf
    strCode = strCode & "    Me.txtTarih = DateSerial(Year(Date), Month(Date) + 1, 1)" & vbCrLf
    strCode = strCode & "    Me.cmbTercihTipi = ""Istemiyorum""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Listeyi doldur" & vbCrLf
    strCode = strCode & "    Call TercihListesiYukle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel = gPersonelID" & vbCrLf
    strCode = strCode & "        Me.cmbPersonel.Enabled = False" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub TercihListesiYukle()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    Dim sql As String" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Her zaman tum tercihleri goster (7 sutun sabit)" & vbCrLf
    strCode = strCode & "    sql = ""SELECT t.TercihID, p.Ad & ' ' & p.Soyad AS Personel, "" & _" & vbCrLf
    strCode = strCode & "          ""Format(t.Tarih, 'dd/mm/yyyy') AS Tarih, t.TercihTipi, "" & _" & vbCrLf
    strCode = strCode & "          ""IIf(t.Durum='Kabul Edildi', 'Kabul', IIf(t.Durum='Reddedildi', 'Red', 'Bekliyor')) AS Sonuc, "" & _" & vbCrLf
    strCode = strCode & "          ""t.Aciklama, t.Durum "" & _" & vbCrLf
    strCode = strCode & "          ""FROM tblPersonelTercihler t INNER JOIN tblPersonel p ON t.PersonelID=p.PersonelID """ & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Personel rolu ise sadece kendi tercihlerini filtrele" & vbCrLf
    strCode = strCode & "    If gRol = ""Personel"" And gPersonelID > 0 Then" & vbCrLf
    strCode = strCode & "        sql = sql & ""WHERE t.PersonelID="" & gPersonelID & "" """ & vbCrLf
    strCode = strCode & "    ElseIf Not IsNull(Me.cmbPersonel) And Me.cmbPersonel > 0 Then" & vbCrLf
    strCode = strCode & "        sql = sql & ""WHERE t.PersonelID="" & Me.cmbPersonel & "" """ & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    sql = sql & ""ORDER BY t.Tarih DESC""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Me.lstTercihler.RowSource = sql" & vbCrLf
    strCode = strCode & "    Me.lstTercihler.Requery" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Liste yukleme hatasi: "" & Err.Description, vbExclamation" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub cmbPersonel_AfterUpdate()" & vbCrLf
    strCode = strCode & "    Call TercihListesiYukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnKaydet_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Validasyon" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbPersonel) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Personel seciniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.txtTarih) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tarih giriniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    If IsNull(Me.cmbTercihTipi) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Tercih tipi seciniz!"", vbExclamation: Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Gelecek ay kontrolu" & vbCrLf
    strCode = strCode & "    Dim gelecekAyBasi As Date, gelecekAySonu As Date" & vbCrLf
    strCode = strCode & "    gelecekAyBasi = DateSerial(Year(Date), Month(Date) + 1, 1)" & vbCrLf
    strCode = strCode & "    gelecekAySonu = DateSerial(Year(Date), Month(Date) + 2, 0)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If Me.txtTarih < gelecekAyBasi Or Me.txtTarih > gelecekAySonu Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Sadece gelecek ay ("" & Format(gelecekAyBasi, ""mmmm yyyy"") & "") icin tercih girebilirsiniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Planlama yapilmis mi kontrolu" & vbCrLf
    strCode = strCode & "    Dim planlamaVar As Long" & vbCrLf
    strCode = strCode & "    planlamaVar = DCount(""*"", ""tblNobetler"", ""Year(NobetTarihi)="" & Year(Me.txtTarih) & "" AND Month(NobetTarihi)="" & Month(Me.txtTarih))" & vbCrLf
    strCode = strCode & "    If planlamaVar > 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu ay icin nobet planlamasi yapilmis!"" & vbCrLf & ""Tercih girisi yapamazsiniz."", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Ayni tarih kontrolu (tekil tercih)" & vbCrLf
    strCode = strCode & "    If DCount(""*"", ""tblPersonelTercihler"", ""PersonelID="" & Me.cmbPersonel & "" AND Tarih=#"" & Format(Me.txtTarih, ""yyyy-mm-dd"") & ""#"") > 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Bu tarih icin zaten tercih girilmis! Degistirmek icin once silin."", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Tercih Ederim cakisma kontrolu - ayni grupta baskasi secmis mi?" & vbCrLf
    strCode = strCode & "    If Me.cmbTercihTipi = ""Tercih Ederim"" Then" & vbCrLf
    strCode = strCode & "        Dim varMi As Long" & vbCrLf
    strCode = strCode & "        Dim tercihKriter As String" & vbCrLf
    strCode = strCode & "        ' Ayni nobet grubunda (ayni ay) bu tarihi baskasi secmis mi?" & vbCrLf
    strCode = strCode & "        tercihKriter = ""TercihTipi='Tercih Ederim' AND Tarih=#"" & Format(Me.txtTarih, ""yyyy-mm-dd"") & ""#""" & vbCrLf
    strCode = strCode & "        tercihKriter = tercihKriter & "" AND PersonelID IN (SELECT PersonelID FROM tblNobetGruplari WHERE ""  " & vbCrLf
    strCode = strCode & "        tercihKriter = tercihKriter & ""NobetTipiID IN (SELECT NobetTipiID FROM tblNobetGruplari WHERE PersonelID="" & Me.cmbPersonel & "" AND Yil="" & Year(Me.txtTarih) & "" AND Ay="" & Month(Me.txtTarih) & "") ""  " & vbCrLf
    strCode = strCode & "        tercihKriter = tercihKriter & ""AND Yil="" & Year(Me.txtTarih) & "" AND Ay="" & Month(Me.txtTarih) & "")""" & vbCrLf
    strCode = strCode & "        varMi = DCount(""*"", ""tblPersonelTercihler"", tercihKriter)" & vbCrLf
    strCode = strCode & "        If varMi > 0 Then" & vbCrLf
    strCode = strCode & "            MsgBox ""Bu tarih ayni nobet grubunda baskasi tarafindan zaten secilmis!"" & vbCrLf & ""Farkli bir gun secin."", vbExclamation" & vbCrLf
    strCode = strCode & "            Exit Sub" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Kaydet - tarih # ile" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, sql As String" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    sql = ""INSERT INTO tblPersonelTercihler (PersonelID, Tarih, TercihTipi, Aciklama, OlusturmaTarihi, Durum) "" & _" & vbCrLf
    strCode = strCode & "          ""VALUES ("" & Me.cmbPersonel & "", #"" & Format(Me.txtTarih, ""yyyy-mm-dd"") & ""#, "" & _" & vbCrLf
    strCode = strCode & "          ""'"" & Me.cmbTercihTipi & ""', '"" & Replace(Nz(Me.txtAciklama, """"), ""'"", ""''"") & ""', "" & _" & vbCrLf
    strCode = strCode & "          ""#"" & Format(Now, ""yyyy-mm-dd hh:nn:ss"") & ""#, 'Bekliyor')""" & vbCrLf
    strCode = strCode & "    db.Execute sql" & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    MsgBox ""Tercih kaydedildi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Call TercihListesiYukle" & vbCrLf
    strCode = strCode & "    Call btnTemizle_Click" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnTemizle_Click()" & vbCrLf
    strCode = strCode & "    Me.txtTarih = DateSerial(Year(Date), Month(Date) + 1, 1)" & vbCrLf
    strCode = strCode & "    Me.txtAciklama = Null" & vbCrLf
    strCode = strCode & "    Me.cmbTercihTipi = ""Istemiyorum""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub btnSil_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    If IsNull(Me.lstTercihler) Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Silmek icin listeden bir tercih seciniz!"", vbExclamation" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    If MsgBox(""Secili tercih silinecek. Emin misiniz?"", vbQuestion + vbYesNo) = vbYes Then" & vbCrLf
    strCode = strCode & "        CurrentDb.Execute ""DELETE FROM tblPersonelTercihler WHERE TercihID="" & Me.lstTercihler.Column(0)" & vbCrLf
    strCode = strCode & "        Call TercihListesiYukle" & vbCrLf
    strCode = strCode & "        MsgBox ""Tercih silindi!"", vbInformation" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    strCode = strCode & "Private Sub lstTercihler_DblClick(Cancel As Integer)" & vbCrLf
    strCode = strCode & "    ' Cift tiklama ile silme" & vbCrLf
    strCode = strCode & "    Call btnSil_Click" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmPersonelTercihGunler oluşturuldu (Yeni tercih sistemi)"
End Sub

Private Sub Form_KisiselNobetlerim_Yap()
    ' Personel için kişisel nöbet özet ekranı - V3 (Tam istatistikler + Bildirimler)
    Dim fName As String: fName = "frmKisiselNobetlerim"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    On Error Resume Next
    DoCmd.DeleteObject acForm, fName
    On Error GoTo 0
    
    Set frm = CreateForm
    temp = frm.name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "KİŞİSEL NÖBETLERİM"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 15000
    frm.Section(acDetail).Height = 9500
    
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(103, 58, 183)
    
    ' Header: Başlık
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 150, 6000, 500)
    ctl.Caption = "KİŞİSEL NÖBET BİLGİLERİM"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    ' Header: Personel Adı (sağda)
    Set ctl = CreateControl(frm.name, acTextBox, acHeader, , , 9000, 150, 5500, 500)
    ctl.name = "txtPersonelAdi": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700
    ctl.ForeColor = RGB(255, 255, 255): ctl.BackColor = RGB(103, 58, 183)
    ctl.BackStyle = 0: ctl.BorderStyle = 0
    ctl.TextAlign = 3
    
    Dim yPos As Long: yPos = 200
    Dim kartX As Long, kartW As Long, kartH As Long, kartGap As Long
    kartW = 1700: kartH = 700: kartGap = 100
    
    ' ========== SATIR 1: Bu Dönem İstatistikleri (5 kart) ==========
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 200, yPos, 3000, 300)
    ctl.Caption = "BU DÖNEM": ctl.FontSize = 11: ctl.FontWeight = 700: ctl.ForeColor = RGB(103, 58, 183)
    yPos = yPos + 350
    kartX = 200
    
    ' Kart 1: Son Nöbet
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "SON NÖBETİM": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtSonNobet": ctl.Enabled = False
    ctl.FontSize = 11: ctl.FontWeight = 700: ctl.BackColor = RGB(232, 245, 233): ctl.TextAlign = 2
    
    ' Kart 2: Sonraki Nöbet
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "SONRAKİ NÖBETİM": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtSonrakiNobet": ctl.Enabled = False
    ctl.FontSize = 11: ctl.FontWeight = 700: ctl.BackColor = RGB(227, 242, 253): ctl.TextAlign = 2
    
    ' Kart 3: Bu Ay Toplam
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "BU AY TOPLAM": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtBuAyToplam": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(255, 243, 224): ctl.TextAlign = 2
    
    ' Kart 4: Bu Ay HI
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "BU AY HI": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtBuAyHI": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(225, 245, 254): ctl.TextAlign = 2
    
    ' Kart 5: Bu Ay HS
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "BU AY HS": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtBuAyHS": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(255, 248, 225): ctl.TextAlign = 2
    
    ' Kart 6: Bu Ay RT
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "BU AY RT": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtBuAyRT": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(252, 228, 236): ctl.TextAlign = 2
    
    ' Kart 7: Bu Yıl Toplam
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "BU YIL": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtBuYilToplam": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(243, 229, 245): ctl.TextAlign = 2
    
    yPos = yPos + 750
    
    ' ========== SATIR 2: Genel İstatistikler (4 kart) ==========
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 200, yPos, 3000, 300)
    ctl.Caption = "GENEL": ctl.FontSize = 11: ctl.FontWeight = 700: ctl.ForeColor = RGB(0, 150, 136)
    yPos = yPos + 350
    kartX = 200
    
    ' Kart G1: Genel Toplam
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "TOPLAM NÖBET": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtGenelToplam": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(232, 234, 246): ctl.TextAlign = 2
    
    ' Kart G2: Genel HI
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "TOPLAM HI": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtGenelHI": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(225, 245, 254): ctl.TextAlign = 2
    
    ' Kart G3: Genel HS
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "TOPLAM HS": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtGenelHS": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(255, 248, 225): ctl.TextAlign = 2
    
    ' Kart G4: Genel RT
    kartX = kartX + kartW + kartGap
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , kartX, yPos, kartW, 220)
    ctl.Caption = "TOPLAM RT": ctl.FontSize = 8: ctl.FontWeight = 700: ctl.ForeColor = RGB(100, 100, 100)
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , kartX, yPos + 230, kartW, 400)
    ctl.name = "txtGenelRT": ctl.Enabled = False
    ctl.FontSize = 14: ctl.FontWeight = 700: ctl.BackColor = RGB(252, 228, 236): ctl.TextAlign = 2
    
    yPos = yPos + 750
    
    ' ========== NÖBET LİSTESİ ==========
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 200, yPos, 4000, 350)
    ctl.Caption = "NÖBETLERİM": ctl.FontSize = 12: ctl.FontWeight = 700
    
    ' Filtre Combo
    Set ctl = CreateControl(frm.name, acComboBox, acDetail, , , 4500, yPos, 2200, 350)
    ctl.name = "cmbFiltre"
    ctl.RowSourceType = "Value List"
    ctl.RowSource = "Son 3 Ay;Bu Ay;Bu Yıl;Tümü"
    
    yPos = yPos + 450
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 200, yPos, 9000, 4800)
    ctl.name = "lstNobetler"
    ctl.ColumnCount = 6
    ctl.ColumnWidths = "1600;1400;2200;900;700;1400"
    ctl.ColumnHeads = True
    ctl.RowSourceType = "Value List"
    
    ' ========== BİLDİRİMLER BÖLÜMÜ (Sağ Taraf) ==========
    Dim bildX As Long: bildX = 9500
    Dim bildY As Long: bildY = yPos - 450
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , bildX, bildY, 5000, 350)
    ctl.Caption = "BİLDİRİMLER": ctl.FontSize = 12: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 87, 34)
    
    bildY = bildY + 450
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , bildX, bildY, 5000, 2500)
    ctl.name = "lstBildirimler"
    ctl.ColumnCount = 2
    ctl.ColumnWidths = "1500;3400"
    ctl.RowSourceType = "Value List"
    ctl.FontSize = 9
    
    ' ========== BUTONLAR (Bildirim altında) ==========
    Dim btnX As Long, btnW As Long, btnH As Long
    btnX = bildX: btnW = 2400: btnH = 550
    bildY = bildY + 2650
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, bildY, btnW, btnH)
    ctl.name = "btnTercihGir": ctl.Caption = "TERCİHLERİM"
    ctl.BackColor = RGB(0, 150, 136): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 10: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX + btnW + 100, bildY, btnW, btnH)
    ctl.name = "btnDegisimTalebi": ctl.Caption = "DEĞİŞİM TALEBİ"
    ctl.BackColor = RGB(156, 39, 176): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 10: ctl.FontWeight = 700
    
    bildY = bildY + btnH + 100
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX, bildY, btnW, btnH)
    ctl.name = "btnYazdir": ctl.Caption = "YAZDIR"
    ctl.BackColor = RGB(33, 150, 243): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 10: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , btnX + btnW + 100, bildY, btnW, btnH)
    ctl.name = "btnKapat": ctl.Caption = "KAPAT"
    ctl.BackColor = RGB(158, 158, 158): ctl.ForeColor = RGB(255, 255, 255)
    ctl.FontSize = 10: ctl.FontWeight = 700
    
    ' ========== VBA KODU ==========
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    
    ' Form_Load - Basit ve güvenli
    strCode = strCode & "Private Sub Form_Load()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    If gPersonelID = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""Lütfen önce giriş yapınız!"", vbExclamation" & vbCrLf
    strCode = strCode & "        DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "        Exit Sub" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    ' Personel bilgisi: Sınıf - Rütbe Ad Soyad" & vbCrLf
    strCode = strCode & "    Dim pBilgi As String" & vbCrLf
    strCode = strCode & "    pBilgi = Nz(DLookup(""Nz(Sinif,'') & ' - ' & Nz((SELECT RutbeAdi FROM tblRutbe WHERE RutbeID=tblPersonel.RutbeID),'') & ' ' & Ad & ' ' & Soyad"", ""tblPersonel"", ""PersonelID="" & gPersonelID), gKullaniciAdi)" & vbCrLf
    strCode = strCode & "    Me.txtPersonelAdi = pBilgi" & vbCrLf
    strCode = strCode & "    Me.cmbFiltre = ""Son 3 Ay""" & vbCrLf
    strCode = strCode & "    Me.TimerInterval = 100" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' Timer ile gecikmeli yükleme (donmayı önler)
    strCode = strCode & "Private Sub Form_Timer()" & vbCrLf
    strCode = strCode & "    Me.TimerInterval = 0" & vbCrLf
    strCode = strCode & "    Call Verileri_Yukle" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' Verileri_Yukle - Tüm verileri yükler
    strCode = strCode & "Private Sub Verileri_Yukle()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim pID As Long, sql As String" & vbCrLf
    strCode = strCode & "    Dim v As Variant" & vbCrLf
    strCode = strCode & "    pID = gPersonelID" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Personel bilgisi düzgün al: Sınıf - Rütbe Ad Soyad" & vbCrLf
    strCode = strCode & "    sql = ""SELECT p.Sinif, r.RutbeAdi, p.Ad, p.Soyad FROM tblPersonel p LEFT JOIN tblRutbe r ON p.RutbeID=r.RutbeID WHERE p.PersonelID="" & pID" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "        Me.txtPersonelAdi = Nz(rs!Sinif, """") & "" - "" & Nz(rs!RutbeAdi, """") & "" "" & rs!Ad & "" "" & rs!Soyad" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Son nöbet" & vbCrLf
    strCode = strCode & "    v = DMax(""NobetTarihi"", ""tblNobetler"", ""PersonelID="" & pID & "" AND NobetTarihi<=Date()"")" & vbCrLf
    strCode = strCode & "    Me.txtSonNobet = IIf(IsNull(v), ""Yok"", Format(v, ""dd.mm.yy""))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Sonraki nöbet" & vbCrLf
    strCode = strCode & "    v = DMin(""NobetTarihi"", ""tblNobetler"", ""PersonelID="" & pID & "" AND NobetTarihi>Date()"")" & vbCrLf
    strCode = strCode & "    Me.txtSonrakiNobet = IIf(IsNull(v), ""Yok"", Format(v, ""dd.mm.yy""))" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Bu ay istatistikleri - frmNobetPlanlamaV2 mantığı ile" & vbCrLf
    strCode = strCode & "    Dim yil As Integer, ay As Integer" & vbCrLf
    strCode = strCode & "    yil = Year(Date): ay = Month(Date)" & vbCrLf
    strCode = strCode & "    sql = ""SELECT COUNT(*) AS Toplam, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(HaftaSonuMu=0 AND ResmiTatilMi=0,1,0)) AS HI, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(HaftaSonuMu=-1,1,0)) AS HS, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(ResmiTatilMi=-1,1,0)) AS RT "" & _" & vbCrLf
    strCode = strCode & "          ""FROM tblNobetler WHERE PersonelID="" & pID & "" AND Year(NobetTarihi)="" & yil & "" AND Month(NobetTarihi)="" & ay" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "        Me.txtBuAyToplam = Nz(rs!Toplam, 0)" & vbCrLf
    strCode = strCode & "        Me.txtBuAyHI = Nz(rs!HI, 0)" & vbCrLf
    strCode = strCode & "        Me.txtBuAyHS = Nz(rs!HS, 0)" & vbCrLf
    strCode = strCode & "        Me.txtBuAyRT = Nz(rs!RT, 0)" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Bu yıl toplam" & vbCrLf
    strCode = strCode & "    Me.txtBuYilToplam = Nz(DCount(""*"", ""tblNobetler"", ""PersonelID="" & pID & "" AND Year(NobetTarihi)="" & yil), 0)" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Genel istatistikler" & vbCrLf
    strCode = strCode & "    sql = ""SELECT COUNT(*) AS Toplam, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(HaftaSonuMu=0 AND ResmiTatilMi=0,1,0)) AS HI, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(HaftaSonuMu=-1,1,0)) AS HS, "" & _" & vbCrLf
    strCode = strCode & "          ""SUM(IIf(ResmiTatilMi=-1,1,0)) AS RT "" & _" & vbCrLf
    strCode = strCode & "          ""FROM tblNobetler WHERE PersonelID="" & pID" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)" & vbCrLf
    strCode = strCode & "    If Not rs.EOF Then" & vbCrLf
    strCode = strCode & "        Me.txtGenelToplam = Nz(rs!Toplam, 0)" & vbCrLf
    strCode = strCode & "        Me.txtGenelHI = Nz(rs!HI, 0)" & vbCrLf
    strCode = strCode & "        Me.txtGenelHS = Nz(rs!HS, 0)" & vbCrLf
    strCode = strCode & "        Me.txtGenelRT = Nz(rs!RT, 0)" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    rs.Close" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Bildirimler - yaklaşan nöbetleri göster" & vbCrLf
    strCode = strCode & "    Call Bildirimleri_Yukle" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Nöbet listesi" & vbCrLf
    strCode = strCode & "    Call Nobetleri_Listele" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Set db = Nothing" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' Bildirimleri_Yukle - Yaklaşan nöbetler
    strCode = strCode & "Private Sub Bildirimleri_Yukle()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim sql As String, lstVal As String" & vbCrLf
    strCode = strCode & "    Dim gunFark As Long" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' Gelecek 30 gün içindeki nöbetleri al" & vbCrLf
    strCode = strCode & "    sql = ""SELECT n.NobetTarihi, t.TipAdi FROM tblNobetler n "" & _" & vbCrLf
    strCode = strCode & "          ""INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID "" & _" & vbCrLf
    strCode = strCode & "          ""WHERE n.PersonelID="" & gPersonelID & "" AND n.NobetTarihi > Date() "" & _" & vbCrLf
    strCode = strCode & "          ""AND n.NobetTarihi <= DateAdd('d',30,Date()) ORDER BY n.NobetTarihi""" & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)" & vbCrLf
    strCode = strCode & "    lstVal = """"" & vbCrLf
    strCode = strCode & "    Do While Not rs.EOF" & vbCrLf
    strCode = strCode & "        gunFark = DateDiff(""d"", Date, rs!NobetTarihi)" & vbCrLf
    strCode = strCode & "        If lstVal <> """" Then lstVal = lstVal & "";""" & vbCrLf
    strCode = strCode & "        If gunFark = 1 Then" & vbCrLf
    strCode = strCode & "            lstVal = lstVal & ""YARIN"" & "";"" & rs!TipAdi & "" nöbetiniz var!""" & vbCrLf
    strCode = strCode & "        ElseIf gunFark <= 3 Then" & vbCrLf
    strCode = strCode & "            lstVal = lstVal & gunFark & "" GÜN"" & "";"" & rs!TipAdi & "" nöbetiniz var ("" & Format(rs!NobetTarihi, ""dd.mm"") & "")""" & vbCrLf
    strCode = strCode & "        Else" & vbCrLf
    strCode = strCode & "            lstVal = lstVal & gunFark & "" gün"" & "";"" & rs!TipAdi & "" ("" & Format(rs!NobetTarihi, ""dd.mm"") & "")""" & vbCrLf
    strCode = strCode & "        End If" & vbCrLf
    strCode = strCode & "        rs.MoveNext" & vbCrLf
    strCode = strCode & "    Loop" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing: Set db = Nothing" & vbCrLf
    strCode = strCode & "    If lstVal = """" Then lstVal = "";Yaklaşan nöbet yok""" & vbCrLf
    strCode = strCode & "    Me.lstBildirimler.RowSource = lstVal" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' cmbFiltre_AfterUpdate
    strCode = strCode & "Private Sub cmbFiltre_AfterUpdate()" & vbCrLf
    strCode = strCode & "    Call Nobetleri_Listele" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' Nobetleri_Listele - frmNobetPlanlamaV2 mantığı ile HaftaSonuMu ve ResmiTatilMi kullanımı
    strCode = strCode & "Private Sub Nobetleri_Listele()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim sql As String, filtre As String, lstVal As String" & vbCrLf
    strCode = strCode & "    Dim sayac As Integer" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Select Case Nz(Me.cmbFiltre, ""Son 3 Ay"")" & vbCrLf
    strCode = strCode & "        Case ""Tümü"": filtre = """"" & vbCrLf
    strCode = strCode & "        Case ""Bu Ay"": filtre = "" AND Year(n.NobetTarihi)="" & Year(Date) & "" AND Month(n.NobetTarihi)="" & Month(Date)" & vbCrLf
    strCode = strCode & "        Case ""Bu Yıl"": filtre = "" AND Year(n.NobetTarihi)="" & Year(Date)" & vbCrLf
    strCode = strCode & "        Case Else: filtre = "" AND n.NobetTarihi>=DateAdd('m',-3,Date())""" & vbCrLf
    strCode = strCode & "    End Select" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    ' frmNobetPlanlamaV2 ile aynı mantık: HaftaSonuMu ve ResmiTatilMi alanları" & vbCrLf
    strCode = strCode & "    sql = ""SELECT n.NobetTarihi, t.TipAdi, n.HaftaSonuMu, n.ResmiTatilMi, n.Durum "" & _" & vbCrLf
    strCode = strCode & "          ""FROM tblNobetler n INNER JOIN tblNobetTipleri t ON n.NobetTipiID=t.NobetTipiID "" & _" & vbCrLf
    strCode = strCode & "          ""WHERE n.PersonelID="" & gPersonelID & filtre & "" ORDER BY n.NobetTarihi DESC""" & vbCrLf
    strCode = strCode & "    " & vbCrLf
    strCode = strCode & "    Set rs = db.OpenRecordset(sql, dbOpenSnapshot)" & vbCrLf
    strCode = strCode & "    lstVal = ""Tarih;Gün;Nöbet Tipi;Tip;RT;Durum""" & vbCrLf
    strCode = strCode & "    sayac = 0" & vbCrLf
    strCode = strCode & "    Do While Not rs.EOF And sayac < 200" & vbCrLf
    strCode = strCode & "        Dim tarih As Date, gun As String, tip As String, rt As String" & vbCrLf
    strCode = strCode & "        tarih = rs!NobetTarihi" & vbCrLf
    strCode = strCode & "        gun = Format(tarih, ""ddd"")" & vbCrLf
    strCode = strCode & "        ' HaftaSonuMu alanından HS/HI belirle (frmNobetPlanlamaV2 mantığı)" & vbCrLf
    strCode = strCode & "        tip = IIf(rs!HaftaSonuMu = -1, ""HS"", ""HI"")" & vbCrLf
    strCode = strCode & "        ' ResmiTatilMi alanından RT belirle (frmNobetPlanlamaV2 mantığı)" & vbCrLf
    strCode = strCode & "        rt = IIf(rs!ResmiTatilMi = -1, ""RT"", """")" & vbCrLf
    strCode = strCode & "        lstVal = lstVal & "";"" & Format(tarih, ""dd.mm.yy"") & "";"" & gun & "";"" & Nz(rs!TipAdi, """") & "";"" & tip & "";"" & rt & "";"" & Nz(rs!Durum, """")" & vbCrLf
    strCode = strCode & "        rs.MoveNext" & vbCrLf
    strCode = strCode & "        sayac = sayac + 1" & vbCrLf
    strCode = strCode & "    Loop" & vbCrLf
    strCode = strCode & "    rs.Close: Set rs = Nothing: Set db = Nothing" & vbCrLf
    strCode = strCode & "    Me.lstNobetler.RowSource = lstVal" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    
    ' Buton Click'ler
    strCode = strCode & "Private Sub btnTercihGir_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmPersonelTercihGunler""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnDegisimTalebi_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    DoCmd.OpenForm ""frmNobetDegisimTalepOlustur""" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnYazdir_Click()" & vbCrLf
    strCode = strCode & "    On Error Resume Next" & vbCrLf
    strCode = strCode & "    DoCmd.OpenReport ""rptPersonelNobetKarnesi"", acPreview, , ""PersonelID="" & gPersonelID" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKapat_Click()" & vbCrLf
    strCode = strCode & "    DoCmd.Close acForm, Me.Name" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ✓ frmKisiselNobetlerim (V3) oluşturuldu"
End Sub

Private Sub Form_NobetCakismaKontrol_Yap()
    ' Nöbet çakışmalarını tespit eden form
    Dim fName As String: fName = "frmNobetCakismaKontrol"
    Dim frm As Form
    Dim ctl As Control
    Dim temp As String
    
    Set frm = CreateForm
    temp = frm.name
    DoCmd.Save acForm, temp
    DoCmd.Close acForm, temp
    DoCmd.Rename fName, acForm, temp
    DoCmd.OpenForm fName, acDesign
    Set frm = Forms(fName)
    
    frm.Caption = "NÖBET ÇAKIŞMA KONTROLÜ"
    frm.AutoCenter = True
    frm.NavigationButtons = False
    frm.RecordSelectors = False
    frm.Width = 12000
    frm.Section(acDetail).Height = 7000
    
    DoCmd.RunCommand acCmdFormHdrFtr
    frm.Section(acHeader).Height = 800
    frm.Section(acHeader).BackColor = RGB(244, 67, 54)
    
    Set ctl = CreateControl(frm.name, acLabel, acHeader, , , 300, 150, 10000, 500)
    ctl.Caption = "NÖBET ÇAKIŞMA KONTROLÜ"
    ctl.FontSize = 18: ctl.FontWeight = 700: ctl.ForeColor = RGB(255, 255, 255)
    
    Dim yPos As Long: yPos = 500
    
    ' Tarih Aralığı
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 1800, 300)
    ctl.Caption = "Başlangıç:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 3000, yPos, 2000, 350)
    ctl.name = "txtBaslangic": ctl.Format = "Short Date": ctl.DefaultValue = "Date()"
    
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 5200, yPos, 1200, 300)
    ctl.Caption = "Bitiş:": ctl.FontWeight = 700
    Set ctl = CreateControl(frm.name, acTextBox, acDetail, , , 6500, yPos, 2000, 350)
    ctl.name = "txtBitis": ctl.Format = "Short Date": ctl.DefaultValue = "DateAdd('m', 1, Date())"
    
    yPos = yPos + 600
    
    ' Kontrol Butonu
    Set ctl = CreateControl(frm.name, acCommandButton, acDetail, , , 3000, yPos, 4000, 700)
    ctl.name = "btnKontrol": ctl.Caption = "ÇAKIŞMALARI KONTROL ET"
    ctl.BackColor = RGB(244, 67, 54): ctl.ForeColor = RGB(255, 255, 255): ctl.FontSize = 14: ctl.FontWeight = 700
    
    yPos = yPos + 900
    
    ' Sonuç Listesi
    Set ctl = CreateControl(frm.name, acLabel, acDetail, , , 1000, yPos, 8000, 300)
    ctl.Caption = "TESPIT EDİLEN ÇAKIŞMALAR"
    ctl.FontSize = 12: ctl.FontWeight = 700
    
    Set ctl = CreateControl(frm.name, acListBox, acDetail, , , 1000, yPos + 400, 10000, 4500)
    ctl.name = "lstCakismalar": ctl.RowSourceType = "Table/Query"
    ctl.ColumnCount = 4: ctl.ColumnWidths = "2.5cm;4cm;2.5cm;6cm"
    
    ' VBA
    Dim strCode As String
    strCode = "Option Explicit" & vbCrLf & vbCrLf
    strCode = strCode & "Private Sub btnKontrol_Click()" & vbCrLf
    strCode = strCode & "    On Error GoTo Err_Handle" & vbCrLf
    strCode = strCode & "    Dim db As DAO.Database, rs As DAO.Recordset" & vbCrLf
    strCode = strCode & "    Dim sql As String, sonuc As String" & vbCrLf
    strCode = strCode & "    Set db = CurrentDb" & vbCrLf
    strCode = strCode & "    sonuc = """"" & vbCrLf & vbCrLf
    strCode = strCode & "    ' 1. Aynı gün aynı personele 2 nöbet çakışması" & vbCrLf
    strCode = strCode & "    sql = ""SELECT n.NobetTarihi, p.Ad & ' ' & p.Soyad AS Personel, COUNT(*) AS NobetSayisi "" & _" & vbCrLf
    strCode = strCode & "          ""FROM tblNobetler n INNER JOIN tblPersonel p ON n.PersonelID=p.PersonelID "" & _" & vbCrLf
    strCode = strCode & "          ""WHERE n.NobetTarihi BETWEEN '"" & Format(Me.txtBaslangic, ""yyyy-mm-dd"") & ""' "" & _" & vbCrLf
    strCode = strCode & "          ""AND '"" & Format(Me.txtBitis, ""yyyy-mm-dd"") & ""' "" & _" & vbCrLf
    strCode = strCode & "          ""GROUP BY n.NobetTarihi, p.Ad & ' ' & p.Soyad "" & _" & vbCrLf
    strCode = strCode & "          ""HAVING COUNT(*) > 1""" & vbCrLf
    strCode = strCode & "    Me.lstCakismalar.RowSource = sql" & vbCrLf
    strCode = strCode & "    If Me.lstCakismalar.ListCount = 0 Then" & vbCrLf
    strCode = strCode & "        MsgBox ""? Çakışma tespit edilmedi!"", vbInformation" & vbCrLf
    strCode = strCode & "    Else" & vbCrLf
    strCode = strCode & "        MsgBox ""? "" & Me.lstCakismalar.ListCount & "" adet çakışma tespit edildi!"", vbExclamation" & vbCrLf
    strCode = strCode & "    End If" & vbCrLf
    strCode = strCode & "    Exit Sub" & vbCrLf
    strCode = strCode & "Err_Handle:" & vbCrLf
    strCode = strCode & "    MsgBox ""Hata: "" & Err.Description, vbCritical" & vbCrLf
    strCode = strCode & "End Sub" & vbCrLf
    
    Dim mdl As Module
    Set mdl = frm.Module
    mdl.InsertText strCode
    
    DoCmd.Close acForm, fName, acSaveYes
    Debug.Print "  ? frmNobetCakismaKontrol oluşturuldu"
End Sub



' ========================================
' MODUL: mod_Reports.bas
' ========================================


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



' ========================================
' MODUL: mod_Business.bas
' ========================================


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



' ========================================
' MODUL: mod_Main.bas
' ========================================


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



