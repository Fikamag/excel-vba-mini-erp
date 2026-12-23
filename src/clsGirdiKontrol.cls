VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsGirdiKontrol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Public WithEvents SayiTextBox As MSForms.TextBox
Attribute SayiTextBox.VB_VarHelpID = -1
Public WithEvents TarihTextBox As MSForms.TextBox
Attribute TarihTextBox.VB_VarHelpID = -1

' ?? Sadece Sayý ve Tek Bir Virgül Girilmesini Saðlayan Kural
Private Sub SayiTextBox_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case 48 To 57 ' 0-9 Arasý Rakamlar
            ' Sýkýntý yok, izin ver
        Case 44, 46 ' Virgül (44) veya Nokta (46)
            ' Kullanýcý nokta basarsa otomatik virgüle çevir (Excel Türkçede virgül sever)
            If KeyAscii = 46 Then KeyAscii = 44
            
            ' Eðer zaten içeride bir virgül varsa ikinciye izin verme
            If InStr(1, SayiTextBox.Text, ",") > 0 Then
                KeyAscii = 0
            End If
        Case 8 ' Backspace (Silme Tuþu)
            ' Ýzin ver
        Case Else
            ' Diðer tüm harf ve sembolleri engelle
            KeyAscii = 0
    End Select
End Sub

' ?? Tarih Formatýný (GG.AA.YYYY) ve Sadece Sayý Girilmesini Saðlayan Kural
Private Sub TarihTextBox_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case 48 To 57 ' 0-9 Arasý Rakamlar
            Dim txt As String
            txt = TarihTextBox.Text
            
            ' Kullanýcý yazdýkça noktalarý otomatik koyma sihirbazý (GG.AA.YYYY)
            If Len(txt) = 2 Or Len(txt) = 5 Then
                TarihTextBox.Text = txt & "."
            End If
            
            ' Tarih 10 karakteri (GG.AA.YYYY) geçemesin
            If Len(TarihTextBox.Text) >= 10 Then
                KeyAscii = 0
            End If
        Case 8 ' Backspace
            ' Ýzin ver
        Case Else
            ' Harfleri engelle
            KeyAscii = 0
    End Select
End Sub
