Attribute VB_Name = "Module5"
Sub showformForStartDate()
Dim solMesafe As Double, ustMesafe As Double
    Dim hucGelislik As Double
    
    ' Önce tarih alanýna (F3) veya butonun olduðu yere odaklanalým
    ThisWorkbook.Sheets("Fatura Modülü").Range("F3").Select
    
    ' Aktif hücrenin (F3) koordinatlarýný alýyoruz
    With ActiveCell
        solMesafe = .Left
        ustMesafe = .Top
        hucGelislik = .Width
    End With
    
    ' Formun açýlýþ pozisyon ayarlarýný yapýyoruz
    With Tarih
        ' 1. Ekranýn ortasýnda açýlma kuralýný iptal et (Manuel yap)
        .StartUpPosition = 0
        
        ' 2. Excel penceresinin içindeki konumuna göre tam saðýna yerleþtir
        ' (Hücrenin sol baþlangýcý + hücre geniþliði + Excel'in kendi sol boþluðu)
        .Left = Application.Left + solMesafe + hucGelislik + 30
        .Top = Application.Top + ustMesafe + 60 ' Biraz aþaðý hizalama payý
        
        ' Formu göster
        .Show
    End With

    
End Sub
