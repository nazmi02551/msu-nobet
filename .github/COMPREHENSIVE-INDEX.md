# MSU Nobet - Kapsamli Indeks

**Olusturulma:** 02 Ocak 2026 16:32
**Kaynak:** msu-nobet.bas
**Toplam Satir:** 6546

## Istatistikler

- Toplam Satir: 6546
- Tablolar: 15
- Formlar: 27
- Raporlar: 8
- Sorgular: 0
- Fonksiyonlar: 99
- Global Degiskenler: 5

## Global Degiskenler

- `gKullaniciID` (Satir 4) - Tip: Long
- `gPersonelID` (Satir 5) - Tip: Long
- `gKullaniciAdi` (Satir 6) - Tip: String
- `gAdSoyad` (Satir 7) - Tip: String
- `gRol` (Satir 8) - Tip: String

## Tablolar (15 adet)

- `tblRutbe` (Satir 1145)
- `tblPersonel` (Satir 1165)
- `tblNobetTipleri` (Satir 1178)
- `tblNobetGruplari` (Satir 1188)
- `tblNobetler` (Satir 1199)
- `tblNobetDegisimTalepleri` (Satir 1210)
- `tblYazilmayacaklar` (Satir 1224)
- `tblNobetGruplariIzinliGunler` (Satir 1234)
- `tblPersonelNobetIstemedigiGunler` (Satir 1243)
- `tblPersonelNobetPuanlari` (Satir 1253)
- `tblBildirimler` (Satir 1266)
- `tblSistemAyarlari` (Satir 1276)
- `tblLog` (Satir 1295)
- `tblPersonelAktifPasif` (Satir 1305)
- `tblResmiTatiller` (Satir 1316)

## Kurulum

- `Nobet_Sistemi_Kur()` - Satir 863

## Formlar (27 adet)

- `Form_NobetDegisimAdminOnay_Yap()` → `frmNobetDegisimAdminOnay` (Satir 366)
- `Form_NobetDegisimOnayla_Yap()` → `frmNobetDegisimOnayla` (Satir 489)
- `Form_NobetDegisimTalepOlustur_Yap()` → `frmNobetDegisimTalepOlustur` (Satir 732)
- `Form_Login_Yap()` → `frmLogin` (Satir 1980)
- `Form_AnaMenu_Yap()` → `frmAnaMenu` (Satir 2102)
- `Form_AdminDashboard_Yap()` → `frmAdminDashboard` (Satir 2366)
- `Form_PersonelYonetimi_Yap()` → `frmPersonelYonetimi` (Satir 2511)
- `Form_NobetTipleriGrupKisiSayisi_Yap()` → `frmNobetTipleriGrupKisiSayisi` (Satir 2694)
- `Form_NobetTipleriYonetimi_Yap()` → `frmNobetTipleriYonetimi` (Satir 2812)
- `Form_NobetOnaylama_Yap()` → `frmNobetOnaylama` (Satir 3003)
- `Form_NobetGrubuAtama_Yap()` → `frmNobetGrubuAtama` (Satir 3123)
- `Form_ManuelNobetPlanlama_Yap()` → `frmManuelNobetPlanlama` (Satir 3358)
- `Form_PersonelIzin_Yap_Tam()` → `frmPersonelIzin` (Satir 3488)
- `Form_TatilGunleri_Yap_Tam()` → `frmTatilGunleri` (Satir 3650)
- `Form_ResmiTatillerYonetimi_Yap()` → `frmResmiTatillerYonetimi` (Satir 3789)
- `Form_Raporlar_Yap_Tam()` → `frmRaporlar` (Satir 3936)
- `Form_Bildirimler_Yap_Tam()` → `frmBildirimler` (Satir 4024)
- `Form_SistemAyarlari_Yap_Tam()` → `frmSistemAyarlari` (Satir 4098)
- `Form_TakvimGorunumu_Yap()` → `frmTakvimGorunumu` (Satir 4184)
- `Form_NobetDegisimTalepleri_Yap()` → `frmNobetDegisimTalepleri` (Satir 4259)
- `Form_Raporlar_FiltreliPDF_Yap()` → `frmRaporlar_FiltreliPDF` (Satir 4329)
- `Form_NobetCizelgeYazdirma_Yap()` → `frmNobetCizelgeYazdirma` (Satir 4409)
- `Form_PersonelPerformansDetay_Yap()` → `frmPersonelPerformansDetay` (Satir 4505)
- `Form_NobetPlanlamaV2_Yap()` → `frmNobetPlanlamaV2` (Satir 5828)
- `Form_PersonelTercihGunler_Yap()` → `frmPersonelTercihGunler` (Satir 6035)
- `Form_KisiselNobetlerim_Yap()` → `frmKisiselNobetlerim` (Satir 6190)
- `Form_NobetCakismaKontrol_Yap()` → `frmNobetCakismaKontrol` (Satir 6448)

## Raporlar (8 adet)

- `Report_GunlukNobetciListesi_Yap()` → `rptGunlukNobetciListesi` (Satir 4635)
- `Report_AylikNobetListesi_Yap()` → `rptAylikNobetListesi` (Satir 4705)
- `Report_PersonelPerformans_Yap()` → `rptPersonelPerformans` (Satir 4760)
- `Report_OnayBekleyenIslemler_Yap()` → `rptOnayBekleyenIslemler` (Satir 4803)
- `Report_NobetDagilimAnalizi_Yap()` → `rptNobetDagilimAnalizi` (Satir 4853)
- `Report_PersonelNobetKarnesi_Yap()` → `rptPersonelNobetKarnesi` (Satir 4896)
- `Report_NobetIstatistikleri_Yap()` → `rptNobetIstatistikleri` (Satir 4945)
- `Report_GrupDagilimi_Yap()` → `rptGrupDagilimi` (Satir 4991)

## Sorgular (0 adet)

*(Programatik sorgu olusturma fonksiyonu yok - sorgular runtime'da tanimli)*

## Is Mantigi

- `MD5Hash()` - Satir 1450
- `Otomatik_Nobet_Planla_Guncel()` - Satir 5116
- `Nobette_Mi()` - Satir 5247
- `Izinli_Mi()` - Satir 5268
- `Tatil_Gunu_Mu()` - Satir 5289
- `Otomatik_Nobet_Planla_V2_Weighted()` - Satir 5654

