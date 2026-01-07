# VBA Syntax Scan Report

**Generated:** 2026-01-05 10:53:50
**Input:** msu-nobet.bas

## Summary

- Critical: 3
- Warn: 0

## Findings

### CRITICAL - DUPLICATE_GLOBAL_DECL (Line 29)

**Code:**
```vb
Public Const acReportFooter As Integer = 2
```

**Suggestion:** Ayni global isim birden fazla kez declare edilmis olabilir: Const

### CRITICAL - DUPLICATE_GLOBAL_DECL (Line 30)

**Code:**
```vb
Public Const acPageHeader As Integer = 3
```

**Suggestion:** Ayni global isim birden fazla kez declare edilmis olabilir: Const

### CRITICAL - DUPLICATE_GLOBAL_DECL (Line 31)

**Code:**
```vb
Public Const acPageFooter As Integer = 4
```

**Suggestion:** Ayni global isim birden fazla kez declare edilmis olabilir: Const

### INFO - POTENTIAL_MISSING_END_IF (Line 277)

**Code:**
```vb
strCode = strCode & "    If Not IsNull(Me.OpenArgs) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1580)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtNobetTarihi) Or IsNull(Me.cmbPersonel) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1584)

**Code:**
```vb
strCode = strCode & "    If Me.cmbPersonel = gPersonelID Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1588)

**Code:**
```vb
strCode = strCode & "    If Me.txtNobetTarihi < Date Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1760)

**Code:**
```vb
strCode = strCode & "    If Nz(Me.txtTCNo, """") = """" Or Nz(Me.txtSifre, """") = """" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1767)

**Code:**
```vb
strCode = strCode & "    If rs.EOF Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1771)

**Code:**
```vb
strCode = strCode & "    If Not rs!Aktif Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1775)

**Code:**
```vb
strCode = strCode & "    If IsNull(rs!SifreHash) Or IsNull(rs!SifreSalt) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1782)

**Code:**
```vb
strCode = strCode & "    If hash <> rs!SifreHash Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1947)

**Code:**
```vb
strCode = strCode & "    If Len(Nz(gRol, """")) = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 1986)

**Code:**
```vb
strCode = strCode & "    If gRol = ""Admin"" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2340)

**Code:**
```vb
strCode = strCode & "    If Len(strTC) < 3 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2347)

**Code:**
```vb
strCode = strCode & "    If rs.NoMatch Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2378)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtTCNo) Or Len(Me.txtTCNo) <> 11 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2386)

**Code:**
```vb
strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2474)

**Code:**
```vb
strCode = strCode & "    If Not IsNull(Me.lstNobetTipleri) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2478)

**Code:**
```vb
strCode = strCode & "        If Not rs.EOF Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2488)

**Code:**
```vb
strCode = strCode & "    If Len(Me.txtSeciliTipAdi.Tag) = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2492)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtGrupKisiSayisi) Or Me.txtGrupKisiSayisi < 1 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2633)

**Code:**
```vb
strCode = strCode & "    If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2637)

**Code:**
```vb
strCode = strCode & "        If Not rs.NoMatch Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2656)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtTipAdi) Or Len(Trim(Me.txtTipAdi)) = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2660)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbZorlukSeviyesi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2664)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtGrupKisiSayisi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2667)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.chkAktif) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2680)

**Code:**
```vb
strCode = strCode & "    If Me.NewRecord Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2684)

**Code:**
```vb
strCode = strCode & "    If MsgBox(""Bu nöbet tipini silmek istediğinizden emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2697)

**Code:**
```vb
strCode = strCode & "    If Not Me.NewRecord Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2777)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2784)

**Code:**
```vb
strCode = strCode & "    If Me.lstPlanlananNobetler.ItemsSelected.Count = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2799)

**Code:**
```vb
strCode = strCode & "    If Me.lstPlanlananNobetler.ItemsSelected.Count = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2927)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2945)

**Code:**
```vb
strCode = strCode & "    If grupLimit > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2947)

**Code:**
```vb
strCode = strCode & "        If mevcutSayi >= grupLimit Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2957)

**Code:**
```vb
strCode = strCode & "    If Me.lstAtanmamis.ItemsSelected.Count = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2971)

**Code:**
```vb
strCode = strCode & "    If grupLimit > 0 And (mevcutSayi + eklenecekSayi) > grupLimit Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 2995)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3009)

**Code:**
```vb
strCode = strCode & "    If grupLimit > 0 And (mevcutSayi + toplamSayi) > grupLimit Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3034)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3148)

**Code:**
```vb
strCode = strCode & "    If Not IsNull(Me.txtNobetTarihi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3150)

**Code:**
```vb
strCode = strCode & "        If Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3161)

**Code:**
```vb
strCode = strCode & "    If Not IsNull(Me.txtNobetTarihi) And Not IsNull(Me.cmbNobetTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3167)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbPersonel) Or IsNull(Me.txtNobetTarihi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3180)

**Code:**
```vb
strCode = strCode & "    If Err.Number = 3022 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3299)

**Code:**
```vb
strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3310)

**Code:**
```vb
strCode = strCode & "    If Len(strArama) > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3327)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbPersonel) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3331)

**Code:**
```vb
strCode = strCode & "    If Me.txtBitis < Me.txtBaslangic Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3442)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3458)

**Code:**
```vb
strCode = strCode & "    If Me.lstTatilGunleri.ItemsSelected.Count = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3462)

**Code:**
```vb
strCode = strCode & "    If Not Me.chkTumTipler And IsNull(Me.cmbNobetTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3471)

**Code:**
```vb
strCode = strCode & "        If Me.chkTumTipler Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3594)

**Code:**
```vb
strCode = strCode & "    If Not IsNumeric(hedefYil) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3615)

**Code:**
```vb
strCode = strCode & "    If MsgBox(""Seçili kaydı silmek istediğinize emin misiniz?"", vbYesNo + vbQuestion) = vbYes Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3623)

**Code:**
```vb
strCode = strCode & "    If Err.Number = 2046 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3701)

**Code:**
```vb
strCode = strCode & "    If Not RaporVarMi(rptName) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 3783)

**Code:**
```vb
strCode = strCode & "    If Me.chkSadeceOkunmamis Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4184)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4191)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.txtBaslangic) Or IsNull(Me.txtBitis) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4292)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbPersonel) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4891)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbNobetTipi) Or IsNull(Me.cmbYil) Or IsNull(Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4896)

**Code:**
```vb
strCode = strCode & "    If Otomatik_Nobet_Planla_V2_Weighted(Me.cmbNobetTipi, Me.cmbYil, Me.cmbAy) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 4916)

**Code:**
```vb
strCode = strCode & "    If Nz(Me.cmbIstatistikTip, ""Genel"") = ""Bu Ay"" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5089)

**Code:**
```vb
strCode = strCode & "    If gRol = ""Personel"" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5107)

**Code:**
```vb
strCode = strCode & "    If gRol = ""Personel"" And gPersonelID > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5130)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbPersonel) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5133)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.txtTarih) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5136)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.cmbTercihTipi) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5145)

**Code:**
```vb
strCode = strCode & "    If Me.txtTarih < gelecekAyBasi Or Me.txtTarih > gelecekAySonu Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5153)

**Code:**
```vb
strCode = strCode & "    If planlamaVar > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5159)

**Code:**
```vb
strCode = strCode & "    If DCount(""*"", ""tblPersonelTercihler"", ""PersonelID="" & Me.cmbPersonel & "" AND Tarih=#"" & Format(Me.txtTarih, ""yyyy-mm-dd"") & ""#"") > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5165)

**Code:**
```vb
strCode = strCode & "    If Me.cmbTercihTipi = ""Tercih Ederim"" Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5174)

**Code:**
```vb
strCode = strCode & "        If varMi > 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5206)

**Code:**
```vb
strCode = strCode & "    If IsNull(Me.lstTercihler) Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5211)

**Code:**
```vb
strCode = strCode & "    If MsgBox(""Secili tercih silinecek. Emin misiniz?"", vbQuestion + vbYesNo) = vbYes Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.

### INFO - POTENTIAL_MISSING_END_IF (Line 5448)

**Code:**
```vb
strCode = strCode & "    If Me.lstCakismalar.ListCount = 0 Then" & vbCrLf
```

**Suggestion:** strCode icinde multi-line If...Then var. Sonrasinda End If oldugundan emin olun.


