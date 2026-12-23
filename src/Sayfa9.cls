VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa9"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri (B2:B11) deðiþtiðinde tetiklenir
    If Not Intersect(Target, Range("B2:B11, E2:E3")) Is Nothing Then
        
        Dim wsHam As Worksheet, wsRapor As Worksheet
        Dim tblRapor As ListObject
        Dim sonSatirHam As Long, x As Long
        
        ' Kriter Deðiþkenleri
        Dim kAd As String, kBelge As String, kGrup As String, kAltGrup As String
        Dim kOz1 As String, kOz2 As String, kOz3 As String, kSehir As String
        Dim kMin As Double, kMax As Double
        
        ' Hücre Deðiþkenleri
        Dim hAd As String, hTc As String, hVno As String, hGrup As String, hAltGrup As String
        Dim hOz1 As String, hOz2 As String, hOz3 As String, hIl As String, hIlce As String
        Dim hBakiye As Double
        
        Set wsRapor = ThisWorkbook.Sheets("Cari_Raporla")
        Set wsHam = ThisWorkbook.Sheets("Cari Kartlar")
        Set tblRapor = wsRapor.ListObjects("RaporCariTablosu")
        
        kAd = UCase(Trim(wsRapor.Range("B2").Text))
        kBelge = Trim(wsRapor.Range("B3").Text) ' TC veya Vergi No için ortak kutu
        kGrup = UCase(Trim(wsRapor.Range("B4").Text))
        kAltGrup = UCase(Trim(wsRapor.Range("B5").Text))
        kOz1 = UCase(Trim(wsRapor.Range("B6").Text))
        kOz2 = UCase(Trim(wsRapor.Range("B7").Text))
        kOz3 = UCase(Trim(wsRapor.Range("B8").Text))
        kSehir = UCase(Trim(wsRapor.Range("B9").Text))
        
        If Trim(wsRapor.Range("E2").Value) <> "" Then kMin = CDbl(wsRapor.Range("E2").Value) Else kMin = -999999
        If Trim(wsRapor.Range("E3").Value) <> "" Then kMax = CDbl(wsRapor.Range("E3").Value) Else kMax = 999999
        
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        If Not tblRapor.DataBodyRange Is Nothing Then tblRapor.DataBodyRange.Delete
        
        sonSatirHam = wsHam.Cells(wsHam.Rows.Count, "A").End(xlUp).Row
        
        If sonSatirHam >= 2 Then
            For x = 2 To sonSatirHam
                ' Sütun düzeni (A=1, B=2...)
                hAd = UCase(Trim(wsHam.Cells(x, 1).Text))        ' A: Cari Adý-Soyadý
                hBakiye = Val(wsHam.Cells(x, 4).Text)            ' D: Bakiye
                hTc = Trim(wsHam.Cells(x, 7).Text)               ' G: TC Kimlik No
                hVno = Trim(wsHam.Cells(x, 8).Text)              ' H: Vergi No
                hGrup = UCase(Trim(wsHam.Cells(x, 9).Text))      ' I: Grubu
                hAltGrup = UCase(Trim(wsHam.Cells(x, 10).Text))  ' J: Alt Grubu
                hOz1 = UCase(Trim(wsHam.Cells(x, 11).Text))      ' K: Özel Kod 1
                hOz2 = UCase(Trim(wsHam.Cells(x, 12).Text))      ' L: Özel Kod 2
                hOz3 = UCase(Trim(wsHam.Cells(x, 13).Text))      ' M: Özel Kod 3
                hIl = UCase(Trim(wsHam.Cells(x, 18).Text))       ' R: Ýl
                hIlce = UCase(Trim(wsHam.Cells(x, 19).Text))     ' S: Ýlçe
                
                ' ?? TEMÝZLENMÝÞ GÜVENLÝ FÝLTRE KOÞULU
                If (kAd = "" Or InStr(1, hAd, kAd) > 0) And _
                   (kBelge = "" Or InStr(1, hTc, kBelge) > 0 Or InStr(1, hVno, kBelge) > 0) And _
                   (kGrup = "" Or InStr(1, hGrup, kGrup) > 0) And _
                   (kAltGrup = "" Or InStr(1, hAltGrup, kAltGrup) > 0) And _
                   (kOz1 = "" Or InStr(1, hOz1, kOz1) > 0) And _
                   (kOz2 = "" Or InStr(1, hOz2, kOz2) > 0) And _
                   (kOz3 = "" Or InStr(1, hOz3, kOz3) > 0) And _
                   (kSehir = "" Or InStr(1, hIl, kSehir) > 0 Or InStr(1, hIlce, kSehir) > 0) And _
                   (hBakiye >= kMin And hBakiye <= kMax) Then
                    
                    Dim yeniCariSatir As ListRow
                    Set yeniCariSatir = tblRapor.ListRows.Add
                    
                    yeniCariSatir.Range(1, 1).Value = wsHam.Cells(x, 1).Text   ' Cari Adý-Soyadý
                    yeniCariSatir.Range(1, 2).Value = wsHam.Cells(x, 2).Text   ' Toplam Borç
                    yeniCariSatir.Range(1, 3).Value = wsHam.Cells(x, 3).Text   ' Toplam Alacak
                    yeniCariSatir.Range(1, 4).Value = wsHam.Cells(x, 4).Text   ' Bakiye
                    yeniCariSatir.Range(1, 5).Value = wsHam.Cells(x, 5).Text   ' CARÝ KODU
                    yeniCariSatir.Range(1, 6).Value = wsHam.Cells(x, 6).Text   ' CARÝ ÜNVANI
                    yeniCariSatir.Range(1, 7).Value = wsHam.Cells(x, 7).Text   ' TC KÝMLÝK NO
                    yeniCariSatir.Range(1, 8).Value = wsHam.Cells(x, 8).Text   ' VERGÝ NO
                    yeniCariSatir.Range(1, 9).Value = wsHam.Cells(x, 9).Text   ' GRUBU
                    yeniCariSatir.Range(1, 10).Value = wsHam.Cells(x, 10).Text ' ALT GRUBU
                    yeniCariSatir.Range(1, 11).Value = wsHam.Cells(x, 11).Text ' ÖZEL KOD 1
                    yeniCariSatir.Range(1, 12).Value = wsHam.Cells(x, 12).Text ' ÖZEL KOD 2
                    yeniCariSatir.Range(1, 13).Value = wsHam.Cells(x, 13).Text ' ÖZEL KOD 3
                    yeniCariSatir.Range(1, 14).Value = wsHam.Cells(x, 14).Text ' TELEFONU
                    yeniCariSatir.Range(1, 15).Value = wsHam.Cells(x, 15).Text ' ADRESÝ
                    yeniCariSatir.Range(1, 16).Value = wsHam.Cells(x, 16).Text ' E-MAÝL
                    yeniCariSatir.Range(1, 17).Value = wsHam.Cells(x, 17).Text ' ÝLÝ
                    yeniCariSatir.Range(1, 18).Value = wsHam.Cells(x, 18).Text ' ÝLÇESÝ
                End If
            Next x
        End If
        
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub

