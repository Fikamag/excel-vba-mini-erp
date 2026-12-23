VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True


Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri (B2:B9) deðiþtiðinde tetiklenir
    If Not Intersect(Target, Range("B2:B9")) Is Nothing Then
        
        Dim wsHam As Worksheet, wsRapor As Worksheet
        Dim tblRapor As ListObject
        Dim sonSatirHam As Long, x As Long
        
        ' Kriter Deðiþkenleri
        Dim kAd As String, kGrup As String, kAltGrup As String
        Dim kOz1 As String, kOz2 As String, kOz3 As String
        Dim kMin As Double, kMax As Double
        
        ' Hücreden Okunacak Deðiþkenler
        Dim hAd As String, hGrup As String, hAltGrup As String
        Dim hOz1 As String, hOz2 As String, hOz3 As String
        Dim hMiktar As Double
        
        Set wsRapor = ThisWorkbook.Sheets("Stok_Raporla")
        Set wsHam = ThisWorkbook.Sheets("Stok Kartlarý")
        Set tblRapor = wsRapor.ListObjects("RaporStokTablosu")
        
        ' Kriterleri hafýzaya alýyoruz
        kAd = UCase(Trim(wsRapor.Range("B2").Text))
        kGrup = UCase(Trim(wsRapor.Range("B3").Text))
        kAltGrup = UCase(Trim(wsRapor.Range("B4").Text))
        kOz1 = UCase(Trim(wsRapor.Range("B5").Text))
        kOz2 = UCase(Trim(wsRapor.Range("B6").Text))
        kOz3 = UCase(Trim(wsRapor.Range("B7").Text))
        
        If Trim(wsRapor.Range("B8").Value) <> "" Then kMin = CDbl(wsRapor.Range("B8").Value) Else kMin = -999999
        If Trim(wsRapor.Range("B9").Value) <> "" Then kMax = CDbl(wsRapor.Range("B9").Value) Else kMax = 999999
        
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        ' Eski raporu formülleri bozmadan sil
        If Not tblRapor.DataBodyRange Is Nothing Then tblRapor.DataBodyRange.Delete
        
        sonSatirHam = wsHam.Cells(wsHam.Rows.Count, "A").End(xlUp).Row
        
        If sonSatirHam >= 2 Then
            For x = 2 To sonSatirHam
                ' Resimdeki gerçek sütun indekslerine göre eþleme (A=1, B=2...)
                hAd = UCase(Trim(wsHam.Cells(x, 2).Text))       ' B: Ürün Adý
                hMiktar = Val(wsHam.Cells(x, 5).Text)           ' E: Kalan Stok
                hGrup = UCase(Trim(wsHam.Cells(x, 9).Text))     ' I: Grubu
                hAltGrup = UCase(Trim(wsHam.Cells(x, 10).Text)) ' J: Alt Grubu
                hOz1 = UCase(Trim(wsHam.Cells(x, 11).Text))     ' K: Özel Kod 1
                hOz2 = UCase(Trim(wsHam.Cells(x, 12).Text))     ' L: Özel Kod 2
                hOz3 = UCase(Trim(wsHam.Cells(x, 13).Text))     ' M: Özel Kod 3
                
                ' ?? JÝLET GÝBÝ ÇOKLU FÝLTRE FÝLTRESÝ (HEPSÝ "AND" ÝLE BAÐLI)
                If (kAd = "" Or InStr(1, hAd, kAd) > 0) And _
                   (kGrup = "" Or InStr(1, hGrup, kGrup) > 0) And _
                   (kAltGrup = "" Or InStr(1, hAltGrup, kAltGrup) > 0) And _
                   (kOz1 = "" Or InStr(1, hOz1, kOz1) > 0) And _
                   (kOz2 = "" Or InStr(1, hOz2, kOz2) > 0) And _
                   (kOz3 = "" Or InStr(1, hOz3, kOz3) > 0) And _
                   (hMiktar >= kMin And hMiktar <= kMax) Then
                    
                    ' Tüm þartlar okeyse satýrý ekle ve tüm veriyi kopyala
                    Dim yeniSatir As ListRow
                    Set yeniSatir = tblRapor.ListRows.Add
                    
                    ' Resimdeki tüm sütunlarý eksiksiz döküyoruz kankam
                    yeniSatir.Range(1, 1).Value = wsHam.Cells(x, 1).Text   ' Barkodu
                    yeniSatir.Range(1, 2).Value = wsHam.Cells(x, 2).Text   ' Ürün Adý
                    yeniSatir.Range(1, 3).Value = wsHam.Cells(x, 3).Text   ' Giriþ Adedi
                    yeniSatir.Range(1, 4).Value = wsHam.Cells(x, 4).Text   ' Çýkýþ Adedi
                    yeniSatir.Range(1, 5).Value = wsHam.Cells(x, 5).Text   ' Kalan Stok
                    yeniSatir.Range(1, 6).Value = wsHam.Cells(x, 6).Text   ' Stok Kodu
                    yeniSatir.Range(1, 7).Value = wsHam.Cells(x, 7).Text   ' Alýþ Fiyatý
                    yeniSatir.Range(1, 8).Value = wsHam.Cells(x, 8).Text   ' Satýþ Fiyatý
                    yeniSatir.Range(1, 9).Value = wsHam.Cells(x, 9).Text   ' Grubu
                    yeniSatir.Range(1, 10).Value = wsHam.Cells(x, 10).Text ' Alt Grubu
                    yeniSatir.Range(1, 11).Value = wsHam.Cells(x, 11).Text ' Özel Kod 1
                    yeniSatir.Range(1, 12).Value = wsHam.Cells(x, 12).Text ' Özel Kod 2
                    yeniSatir.Range(1, 13).Value = wsHam.Cells(x, 13).Text ' Özel Kod 3
                    yeniSatir.Range(1, 14).Value = wsHam.Cells(x, 14).Text ' Birimi
                    yeniSatir.Range(1, 15).Value = wsHam.Cells(x, 15).Text ' KDV Oraný
                End If
            Next x
        End If
        
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub

