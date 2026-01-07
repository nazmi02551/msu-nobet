Option Compare Database
Option Explicit

Public Sub Sadece_Raporlari_Yeniden_Olustur()
    Debug.Print "Raporlar yeniden oluşturuluyor..."
    Call Raporlari_Kur_Nobet_Tam
    Debug.Print "Raporlar oluşturuldu!"
    MsgBox "Raporlar başarıyla oluşturuldu!", vbInformation
End Sub
