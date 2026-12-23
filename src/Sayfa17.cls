VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa17"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri (B2:B17) deðiþtiðinde makro otomatik tetiklenir
    If Not Intersect(Target, Range("B2:B17, E2:E8")) Is Nothing Then
        
        Dim wsRapor As Worksheet, wsFatura As Worksheet, wsCari As Worksheet
        Dim sonSatirFat As Long, sonSatirCari As Long, x As Long, y As Long
        Dim raporSonSatir As Long, yeniSatir As Long
        
        ' ?? PANELDEKÝ FÝLTRE KRÝTERLERÝ
        Dim kBasTarih As Date, kBitisTarih As Date
        Dim kFatNo As String, kCariAd As String, kAlisSatis As String, kTcNo As String, kVergiNo As String
        Dim kOdendi As String, kOdemeTur As String, kGrup As String, kAltGrup As String
        Dim kOz1 As String, kOz2 As String, kOz3 As String, kIl As String, kIlce As String
        
        ' ?? SEÇÝLEN VERÝ DEÐÝÞKENLERÝ
        Dim fFatNo As String, fCariKod As String, fCariAd As String, fTarih As Date
        Dim fMiktar As Double, fGenelToplam As Double, fOdendi As String, fOdemeTur As String
        Dim fAlisSatis As String, fVergiDairesi As String, fTcNo As String, fVergiNo As String
        Dim fAdresi As String, fMaili As String
        
        Dim cGrup As String, cAltGrup As String, cOz1 As String, cOz2 As String, cOz3 As String, cIl As String, cIlce As String
        Dim cariEslestiMi As Boolean
        
        ' ?? SAYFA TANIMLAMALARI
        Set wsRapor = ThisWorkbook.Sheets("Dinamik_Fatura_Raporu")
        Set wsFatura = ThisWorkbook.Sheets("Fatura Rapor")
        Set wsCari = ThisWorkbook.Sheets("Cari Kartlar")
        
        ' Tarih Güvenlik Kontrolleri
        If IsDate(wsRapor.Range("B2").Value) Then kBasTarih = CDate(wsRapor.Range("B2").Value) Else kBasTarih = CDate("1.01.1900")
        If IsDate(wsRapor.Range("B3").Value) Then kBitisTarih = CDate(wsRapor.Range("B3").Value) Else kBitisTarih = CDate("31.12.2100")
        
        ' Filtreleri Büyük Harfe Çevirerek Hafýzaya Alma
        kFatNo = UCase(Trim(wsRapor.Range("B4").Text))
        kCariAd = UCase(Trim(wsRapor.Range("B5").Text))
        kAlisSatis = UCase(Trim(wsRapor.Range("B6").Text))
        kTcNo = UCase(Trim(wsRapor.Range("B7").Text))
        kVergiNo = UCase(Trim(wsRapor.Range("B8").Text))
        kOdendi = UCase(Trim(wsRapor.Range("B9").Text))
        kOdemeTur = UCase(Trim(wsRapor.Range("B10").Text))
        kGrup = UCase(Trim(wsRapor.Range("E2").Text))
        kAltGrup = UCase(Trim(wsRapor.Range("E3").Text))
        kOz1 = UCase(Trim(wsRapor.Range("E4").Text))
        kOz2 = UCase(Trim(wsRapor.Range("E5").Text))
        kOz3 = UCase(Trim(wsRapor.Range("E6").Text))
        kIl = UCase(Trim(wsRapor.Range("E7").Text))
        kIlce = UCase(Trim(wsRapor.Range("E8").Text))
        
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        ' ??? ESKÝ RAPORU TEMÝZLE (20. satýrdaki þablon baþlýðýný korur, 21 ve altýný siler)
        raporSonSatir = wsRapor.Cells(wsRapor.Rows.Count, "A").End(xlUp).Row
        If raporSonSatir >= 21 Then
            wsRapor.Rows("21:" & raporSonSatir).ClearContents
        End If
        
        sonSatirFat = wsFatura.Cells(wsFatura.Rows.Count, "A").End(xlUp).Row
        sonSatirCari = wsCari.Cells(wsCari.Rows.Count, "A").End(xlUp).Row
        
        yeniSatir = 21 ' Veriler tam baþlýðýn altýndan (21. satýr) yazýlmaya baþlar
        
        ' ?? ANA DÖNGÜ (Fatura Raporu Sayfasýný Tarama)
        If sonSatirFat >= 3 Then
            For x = 3 To sonSatirFat
                
                ' Fatura kaynak verilerini oku
                fFatNo = UCase(Trim(wsFatura.Cells(x, 1).Text))
                fCariKod = Trim(wsFatura.Cells(x, 2).Text)
                fCariAd = UCase(Trim(wsFatura.Cells(x, 3).Text))
                If IsDate(wsFatura.Cells(x, 4).Value) Then fTarih = CDate(wsFatura.Cells(x, 4).Value) Else fTarih = CDate("1.01.1900")
                fMiktar = Val(wsFatura.Cells(x, 5).Value)
                fGenelToplam = Val(wsFatura.Cells(x, 6).Value)
                fOdendi = UCase(Trim(wsFatura.Cells(x, 7).Text))
                fOdemeTur = UCase(Trim(wsFatura.Cells(x, 8).Text))
                fAlisSatis = UCase(Trim(wsFatura.Cells(x, 9).Text))
                fVergiDairesi = UCase(Trim(wsFatura.Cells(x, 10).Text))
                fTcNo = UCase(Trim(wsFatura.Cells(x, 11).Text))
                fVergiNo = UCase(Trim(wsFatura.Cells(x, 12).Text))
                fAdresi = UCase(Trim(wsFatura.Cells(x, 13).Text))
                fMaili = UCase(Trim(wsFatura.Cells(x, 14).Text))
                
                ' ?? 1. ETAP: Fatura Filtre Kontrolleri
                If (fTarih >= kBasTarih And fTarih <= kBitisTarih) And _
                   (kFatNo = "" Or InStr(1, fFatNo, kFatNo) > 0) And _
                   (kCariAd = "" Or InStr(1, fCariAd, kCariAd) > 0) And _
                   (kAlisSatis = "" Or fAlisSatis = kAlisSatis) And _
                   (kTcNo = "" Or InStr(1, fTcNo, kTcNo) > 0) And _
                   (kVergiNo = "" Or InStr(1, fVergiNo, kVergiNo) > 0) And _
                   (kOdendi = "" Or fOdendi = kOdendi) And _
                   (kOdemeTur = "" Or fOdemeTur = kOdemeTur) Then
                    
                    cGrup = "": cAltGrup = "": cOz1 = "": cOz2 = "": cOz3 = "": cIl = "": cIlce = ""
                    cariEslestiMi = False
                    
                    ' ?? 2. ETAP: Cari Kartlar Tablosundan Bilgi Arama
                    For y = 3 To sonSatirCari
                        If Trim(wsCari.Cells(y, 5).Text) = fCariKod Then
                            cGrup = UCase(Trim(wsCari.Cells(y, 9).Text))
                            cAltGrup = UCase(Trim(wsCari.Cells(y, 10).Text))
                            cOz1 = UCase(Trim(wsCari.Cells(y, 11).Text))
                            cOz2 = UCase(Trim(wsCari.Cells(y, 12).Text))
                            cOz3 = UCase(Trim(wsCari.Cells(y, 13).Text))
                            cIl = UCase(Trim(wsCari.Cells(y, 17).Text))
                            cIlce = UCase(Trim(wsCari.Cells(y, 18).Text))
                            
                            ' Cari Filtre Kontrolleri
                            If (kGrup = "" Or InStr(1, cGrup, kGrup) > 0) And _
                               (kAltGrup = "" Or InStr(1, cAltGrup, kAltGrup) > 0) And _
                               (kOz1 = "" Or InStr(1, cOz1, kOz1) > 0) And _
                               (kOz2 = "" Or InStr(1, cOz2, kOz2) > 0) And _
                               (kOz3 = "" Or InStr(1, cOz3, kOz3) > 0) And _
                               (kIl = "" Or InStr(1, cIl, kIl) > 0) And _
                               (kIlce = "" Or InStr(1, cIlce, kIlce) > 0) Then
                                cariEslestiMi = True
                            End If
                            Exit For
                        End If
                    Next y
                    
                    ' ?? 3. ETAP: Verileri Görseldeki Sýralamaya Göre Tabloya Yerleþtirme ??
                    If cariEslestiMi Or (kGrup = "" And kAltGrup = "" And kOz1 = "" And kOz2 = "" And kOz3 = "" And kIl = "" And kIlce = "") Then
                        
                        Dim sutunAd As String, raporSutunNo As Long
                        
                        ' 20. satýrdaki baþlýk isimlerini tek tek okur ve altýndaki hücreye veriyi basar
                        For raporSutunNo = 1 To 30
                            sutunAd = Trim(wsRapor.Cells(20, raporSutunNo).Text)
                            
                            If sutunAd <> "" Then
                                Select Case UCase(sutunAd)
                                    ' Senin 20. Satýrda Hazýrladýðýn Þablon Düzeni (image_1fd54c)
                                    Case "FATURA NO": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fFatNo
                                    Case "ÝLGÝLÝ CARÝ KODU": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fCariKod
                                    Case "ÝLGÝLÝ CARÝ ADI SOYADI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fCariAd
                                    Case "FATURA TARÝHÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsFatura.Cells(x, 4).Text
                                    Case "FATURA TOPLAM MÝKTAR": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fMiktar
                                    Case "FATURA GENEL TOPLAM": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fGenelToplam
                                    Case "ÖDENDÝ BÝLGÝSÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsFatura.Cells(x, 7).Text
                                    Case "ÖDEME ÝÞLEM TÜRÜ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsFatura.Cells(x, 8).Text
                                    Case "ALIÞ-SATIÞ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fAlisSatis
                                    Case "VERGÝ DAÝRESÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fVergiDairesi
                                    Case "TCKÝMLÝKNO": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fTcNo
                                    Case "VERGÝNO": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fVergiNo
                                    Case "ADRESÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fAdresi
                                    Case "MAÝLÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = fMaili
                                    ' Cari Tablosundan Dinamik Çekilenler
                                    Case "ÝLÝ": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 17).Text
                                    Case "ÝLÇESÝ": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 18).Text
                                    Case "GRUBU": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 9).Text
                                    Case "ALT GRUBU": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 10).Text
                                    Case "ÖZEL KODU 1": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 11).Text
                                    Case "ÖZEL KODU 2": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 12).Text
                                    Case "ÖZEL KODU 3": If cariEslestiMi Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 13).Text
                                End Select
                            End If
                        Next raporSutunNo
                        
                        yeniSatir = yeniSatir + 1
                    End If
                End If
                
            Next x
        End If
        
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub

