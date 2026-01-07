Attribute VB_Name = "mod_Forms"
Option Compare Database
Option Explicit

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


