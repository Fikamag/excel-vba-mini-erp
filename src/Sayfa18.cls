VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa18"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri deðiþtiðinde makro otomatik tetiklenir
    If Not Intersect(Target, Range("B2:B9,E2:E9,H2:H8")) Is Nothing Then
        
        Dim wsRapor As Worksheet, wsHareket As Worksheet, wsCari As Worksheet, wsStok As Worksheet
        Dim sonSatirHar As Long, sonSatirCari As Long, sonSatirStok As Long, raporSonSatir As Long
        Dim x As Long, y As Long, z As Long, yeniSatir As Long
        
        ' ?? 1. BLOK FÝLTRELERÝ (Fatura Temel & Cari Kimlik)
        Dim kBasTarih As Date, kBitisTarih As Date, kFatNo As String, kOdendi As String
        Dim kOdemeTur As String, kAlisSatis As String, kVergiNo As String, kTcNo As String
        
        ' ?? 2. BLOK FÝLTRELERÝ (Stok Kartý Kriterleri)
        Dim kStokAd As String, kBarkod As String, kBirim As String
        Dim kStokGrup As String, kStokAltGrup As String, kStokOz1 As String, kStokOz2 As String, kStokOz3 As String
        
        ' ?? 3. BLOK FÝLTRELERÝ (Cari Kartý Kriterleri)
        Dim kCariGrup As String, kCariAltGrup As String, kCariOz1 As String, kCariOz2 As String, kCariOz3 As String
        Dim kIl As String, kIlce As String
        
        ' ?? VERÝ DEÐÝÞKENLERÝ
        Dim hFaturaNo As String, hCariKod As String, hTarih As Date, hOdendi As String
        Dim hOdemeTur As String, hGirisCikis As String, hStokAd As String, hBarkod As String
        Dim hMiktar As Double, hBirimFiyati As Double, hKdvOrani As Double, hBirim As String
        Dim hKdvToplam As Double, hGenelToplam As Double, hStokKod As String, hFaturaSiraNo As String
        Dim hAraToplam As String, hKdvTipi As String, hCariAdiSoyadi As String
        
        Dim cAdiSoyadi As String, cVergiDairesi As String, cTcNo As String, cVergiNo As String
        Dim cGrup As String, cAltGrup As String, cOz1 As String, cOz2 As String, cOz3 As String
        Dim cTelefon As String, cAdresi As String, cEmail As String, cIl As String, cIlce As String
        
        Dim sBarkod As String, sUrunAd As String, sStokKod As String, sAlisFiyat As Double, sSatisFiyat As Double
        Dim sGrup As String, sAltGrup As String, sOz1 As String, sOz2 As String, sOz3 As String, sBirim As String
        
        Dim cariEslestiMi As Boolean, stokEslestiMi As Boolean
        
        ' ?? SAYFA TANIMLAMALARI (Görsellerine ve açýklamalarýna göre eþlendi kanka)
        Set wsRapor = ThisWorkbook.Sheets("Fatura_Hareket_Raporu") ' 2. Tablo (Arama yapýlan yer)
        Set wsHareket = ThisWorkbook.Sheets("Fatura Hareket")      ' 1. Tablo (Ana veri havuzu)
        Set wsStok = ThisWorkbook.Sheets("Stok Kartlarý")          ' 3. Tablo
        Set wsCari = ThisWorkbook.Sheets("Cari Kartlar")            ' 4. Tablo
        
        ' Tarih Güvenlik Kontrolleri
        If IsDate(wsRapor.Range("B2").Value) Then kBasTarih = CDate(wsRapor.Range("B2").Value) Else kBasTarih = CDate("1.01.1900")
        If IsDate(wsRapor.Range("B3").Value) Then kBitisTarih = CDate(wsRapor.Range("B3").Value) Else kBitisTarih = CDate("31.12.2100")
        
        ' Filtreleri Büyük Harfe Çevirerek Hafýzaya Alma
        kFatNo = UCase(Trim(wsRapor.Range("B4").Text))
        kOdendi = UCase(Trim(wsRapor.Range("B5").Text))
        kOdemeTur = UCase(Trim(wsRapor.Range("B6").Text))
        kAlisSatis = UCase(Trim(wsRapor.Range("B7").Text))
        kVergiNo = UCase(Trim(wsRapor.Range("B8").Text))
        kTcNo = UCase(Trim(wsRapor.Range("B9").Text))
        
        kStokAd = UCase(Trim(wsRapor.Range("E2").Text))
        kBarkod = UCase(Trim(wsRapor.Range("E3").Text))
        kBirim = UCase(Trim(wsRapor.Range("E4").Text))
        kStokGrup = UCase(Trim(wsRapor.Range("E5").Text))
        kStokAltGrup = UCase(Trim(wsRapor.Range("E6").Text))
        kStokOz1 = UCase(Trim(wsRapor.Range("E7").Text))
        kStokOz2 = UCase(Trim(wsRapor.Range("E8").Text))
        kStokOz3 = UCase(Trim(wsRapor.Range("E9").Text))
        
        kCariGrup = UCase(Trim(wsRapor.Range("H2").Text))
        kCariAltGrup = UCase(Trim(wsRapor.Range("H3").Text))
        kCariOz1 = UCase(Trim(wsRapor.Range("H4").Text))
        kCariOz2 = UCase(Trim(wsRapor.Range("H5").Text))
        kCariOz3 = UCase(Trim(wsRapor.Range("H6").Text))
        kIl = UCase(Trim(wsRapor.Range("H7").Text))
        kIlce = UCase(Trim(wsRapor.Range("H8").Text))
        
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        ' ??? ESKÝ RAPORU TEMÝZLE (20. satýrdaki baþlýk þablonunu korur, 21 ve altýný sýfýrlar)
        raporSonSatir = wsRapor.Cells(wsRapor.Rows.Count, "A").End(xlUp).Row
        If raporSonSatir >= 21 Then
            wsRapor.Rows("21:" & raporSonSatir).ClearContents
        End If
        
        sonSatirHar = wsHareket.Cells(wsHareket.Rows.Count, "A").End(xlUp).Row ' Fatura No sütunundan son satýr
        sonSatirCari = wsCari.Cells(wsCari.Rows.Count, "A").End(xlUp).Row      ' Cari Adý sütunundan son satýr
        sonSatirStok = wsStok.Cells(wsStok.Rows.Count, "A").End(xlUp).Row      ' Barkod sütunundan son satýr
        
        yeniSatir = 21 ' Rapor verileri 21. satýrdan itibaren alt alta listelenir
        
        ' ?? ANA DÖNGÜ (Fatura Hareket Sayfasýný Satýr Satýr Tarama)
        If sonSatirHar >= 3 Then
            For x = 3 To sonSatirHar
                
                ' 1. TABLO: Fatura Hareket Görselindeki Gerçek Sütun Sýralamasý (A'dan itibaren sýrayla)
                hFaturaNo = UCase(Trim(wsHareket.Cells(x, 1).Text))
                hCariKod = Trim(wsHareket.Cells(x, 2).Text)
                If IsDate(wsHareket.Cells(x, 3).Value) Then hTarih = CDate(wsHareket.Cells(x, 3).Value) Else hTarih = CDate("1.01.1900")
                hOdendi = UCase(Trim(wsHareket.Cells(x, 4).Text))
                hOdemeTur = UCase(Trim(wsHareket.Cells(x, 5).Text))
                hGirisCikis = UCase(Trim(wsHareket.Cells(x, 6).Text)) ' ALIÞ / SATIÞ
                hStokAd = UCase(Trim(wsHareket.Cells(x, 7).Text))
                hBarkod = UCase(Trim(wsHareket.Cells(x, 8).Text))
                hMiktar = Val(wsHareket.Cells(x, 9).Value)
                hBirimFiyati = Val(wsHareket.Cells(x, 10).Value)
                hKdvOrani = Val(wsHareket.Cells(x, 11).Value)
                hBirim = UCase(Trim(wsHareket.Cells(x, 12).Text))
                hKdvToplam = Val(wsHareket.Cells(x, 13).Value)
                hGenelToplam = Val(wsHareket.Cells(x, 14).Value)
                hStokKod = Trim(wsHareket.Cells(x, 15).Text)
                hFaturaSiraNo = Trim(wsHareket.Cells(x, 16).Text)
                hAraToplam = Trim(wsHareket.Cells(x, 17).Text)
                hKdvTipi = UCase(Trim(wsHareket.Cells(x, 18).Text))
                
                ' ?? 1. ETAP: Hareket ve Temel Filtre Kontrolleri
                If (hTarih >= kBasTarih And hTarih <= kBitisTarih) And _
                   (kFatNo = "" Or InStr(1, hFaturaNo, kFatNo) > 0) And _
                   (kOdendi = "" Or hOdendi = kOdendi) And _
                   (kOdemeTur = "" Or hOdemeTur = kOdemeTur) And _
                   (kAlisSatis = "" Or hGirisCikis = kAlisSatis) And _
                   (kStokAd = "" Or InStr(1, hStokAd, kStokAd) > 0) And _
                   (kBarkod = "" Or InStr(1, hBarkod, kBarkod) > 0) Then
                    
                    ' Deðiþkenleri her satýr için sýfýrla
                    cAdiSoyadi = "": cVergiDairesi = "": cTcNo = "": cVergiNo = ""
                    cGrup = "": cAltGrup = "": cOz1 = "": cOz2 = "": cOz3 = "": cTelefon = "": cAdresi = "": cEmail = "": cIl = "": cIlce = ""
                    
                    sGrup = "": sAltGrup = "": sOz1 = "": sOz2 = "": sOz3 = "": sBirim = "": sAlisFiyat = 0: sSatisFiyat = 0
                    
                    cariEslestiMi = False: stokEslestiMi = False
                    
                    ' ?? 2. ETAP: 4. TABLO - Cari Kartlardan Eþleþtirme ve Tüm Bilgileri Çekme
                    For y = 3 To sonSatirCari
                        If Trim(wsCari.Cells(y, 5).Text) = hCariKod Then ' E sütunu: CARÝ KODU
                            cAdiSoyadi = UCase(Trim(wsCari.Cells(y, 1).Text))
                            cVergiDairesi = UCase(Trim(wsCari.Cells(y, 6).Text))
                            cTcNo = UCase(Trim(wsCari.Cells(y, 7).Text))
                            cVergiNo = UCase(Trim(wsCari.Cells(y, 8).Text))
                            cGrup = UCase(Trim(wsCari.Cells(y, 9).Text))
                            cAltGrup = UCase(Trim(wsCari.Cells(y, 10).Text))
                            cOz1 = UCase(Trim(wsCari.Cells(y, 11).Text))
                            cOz2 = UCase(Trim(wsCari.Cells(y, 12).Text))
                            cOz3 = UCase(Trim(wsCari.Cells(y, 13).Text))
                            cTelefon = Trim(wsCari.Cells(y, 14).Text)
                            cAdresi = UCase(Trim(wsCari.Cells(y, 15).Text))
                            cEmail = Trim(wsCari.Cells(y, 16).Text)
                            cIl = UCase(Trim(wsCari.Cells(y, 17).Text))
                            cIlce = UCase(Trim(wsCari.Cells(y, 18).Text))
                            
                            If (kCariGrup = "" Or InStr(1, cGrup, kCariGrup) > 0) And _
                               (kCariAltGrup = "" Or InStr(1, cAltGrup, kCariAltGrup) > 0) And _
                               (kCariOz1 = "" Or InStr(1, cOz1, kCariOz1) > 0) And _
                               (kCariOz2 = "" Or InStr(1, cOz2, kCariOz2) > 0) And _
                               (kCariOz3 = "" Or InStr(1, cOz3, kCariOz3) > 0) And _
                               (kIl = "" Or InStr(1, cIl, kIl) > 0) And _
                               (kIlce = "" Or InStr(1, cIlce, kIlce) > 0) And _
                               (kVergiNo = "" Or InStr(1, cVergiNo, kVergiNo) > 0) And _
                               (kTcNo = "" Or InStr(1, cTcNo, kTcNo) > 0) Then
                                cariEslestiMi = True
                            End If
                            Exit For
                        End If
                    Next y
                    
                    ' ?? 3. ETAP: 3. TABLO - Stok Kartlarýndan Detaylarý Çekme
                    For z = 3 To sonSatirStok
                        If Trim(wsStok.Cells(z, 6).Text) = hStokKod Then ' E sütunu: STOK KODU
                            sAlisFiyat = Val(wsStok.Cells(z, 7).Value)
                            sSatisFiyat = Val(wsStok.Cells(z, 8).Value)
                            sGrup = UCase(Trim(wsStok.Cells(z, 9).Text))
                            sAltGrup = UCase(Trim(wsStok.Cells(z, 10).Text))
                            sOz1 = UCase(Trim(wsStok.Cells(z, 11).Text))
                            sOz2 = UCase(Trim(wsStok.Cells(z, 12).Text))
                            sOz3 = UCase(Trim(wsStok.Cells(z, 13).Text))
                            sBirim = UCase(Trim(wsStok.Cells(z, 14).Text))
                            
                            If (kStokGrup = "" Or InStr(1, sGrup, kStokGrup) > 0) And _
                               (kStokAltGrup = "" Or InStr(1, sAltGrup, kStokAltGrup) > 0) And _
                               (kStokOz1 = "" Or InStr(1, sOz1, kStokOz1) > 0) And _
                               (kStokOz2 = "" Or InStr(1, sOz2, kStokOz2) > 0) And _
                               (kStokOz3 = "" Or InStr(1, sOz3, kStokOz3) > 0) And _
                               (kBirim = "" Or sBirim = kBirim) Then
                                stokEslestiMi = True
                            End If
                            Exit For
                        End If
                    Next z
                    
                    ' Çapraz Filtre Ýzin Durumlarý
                    Dim cariGecsinMi As Boolean: cariGecsinMi = cariEslestiMi Or (kCariGrup = "" And kCariAltGrup = "" And kCariOz1 = "" And kCariOz2 = "" And kCariOz3 = "" And kIl = "" And kIlce = "" And kVergiNo = "" And kTcNo = "")
                    Dim stokGecsinMi As Boolean: stokGecsinMi = stokEslestiMi Or (kStokGrup = "" And kStokAltGrup = "" And kStokOz1 = "" And kStokOz2 = "" And kStokOz3 = "" And kBirim = "")
                    
                    ' ?? 4. ETAP: Verileri 2. Tablonun (Rapor) 20. Satýrýndaki Baþlýklara Göre Dinamik Yazma
                    If cariGecsinMi And stokGecsinMi Then
                        Dim sutunAd As String
                        Dim raporSutunNo As Long
                        
                        ' Rapor tablosundaki tüm sütunlarý (A'dan baþlayarak saða doðru 40 sütuna kadar) tara
                        For raporSutunNo = 1 To 40
                            sutunAd = Trim(wsRapor.Cells(20, raporSutunNo).Text)
                            
                            If sutunAd <> "" Then
                                Select Case UCase(sutunAd)
                                    ' Fatura Hareket sayfasýndaki orijinal yazým þekillerini çeker (.Value / .Text doðrudan)
                                    Case "FATURA NO": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 1).Text
                                    Case "ÝLGÝLÝ CARÝ KODU": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 2).Text
                                    Case "FATURA TARÝHÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 3).Value
                                    Case "ÖDENDÝ BÝLGÝSÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 4).Text
                                    Case "ÖDEME ÝÞLEM TÜRÜ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 5).Text
                                    Case "ALIÞ-SATIÞ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 6).Text
                                    Case "STOK ADI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 7).Text
                                    Case "BARKODU": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 8).Text
                                    Case "FATURA TOPLAM MÝKTAR", "MÝKTARI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 9).Value
                                    Case "BÝRÝM FÝYATI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 10).Value
                                    Case "KDV ORANI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 11).Value
                                    Case "BÝRÝMÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 12).Text
                                    Case "KDV TOPLAMI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 13).Value
                                    Case "FATURA GENEL TOPLAM", "GENEL TOPLAM": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 14).Value
                                    Case "ÝLGÝLÝ STOK KODU": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 15).Text
                                    Case "FATURA SIRA NO": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 16).Text
                                    Case "ARA TOPLAMI": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 17).Value
                                    Case "KDV TÝPÝ": wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsHareket.Cells(x, 18).Text
                                    
                                    ' Cari Kartlar sayfasýndaki orijinal yazým þekillerini çeker (y satýrýndan)
                                    Case "ÝLGÝLÝ CARÝ ADI SOYADI", "CARÝ ADI-SOYADI ÜNVANI": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 1).Text
                                    Case "VERGÝ DAÝRESÝ": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 6).Text
                                    Case "TCKÝMLÝKNO", "TC KÝMLÝK NO": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 7).Text
                                    Case "VERGÝNO", "VERGÝ NO": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 8).Text
                                    Case "CARÝ GRUBU", "GRUBU": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 9).Text
                                    Case "CARÝ ALT GRUBU", "ALT GRUBU": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 10).Text
                                    Case "CARÝ ÖZEL KODU 1": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 11).Text
                                    Case "CARÝ ÖZEL KODU 2": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 12).Text
                                    Case "CARÝ ÖZEL KODU 3": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 13).Text
                                    Case "TELEFON": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 14).Text
                                    Case "ADRESÝ": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 15).Text
                                    Case "MAÝLÝ", "E-MAÝL": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 16).Text
                                    Case "ÝLÝ": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 17).Text
                                    Case "ÝLÇESÝ": If y > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsCari.Cells(y, 18).Text
                                    
                                    ' Stok Kartlarý sayfasýndaki orijinal yazým þekillerini çeker (z satýrýndan)
                                    Case "ALIÞ FÝYATI": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 7).Value
                                    Case "SATIÞ FÝYATI": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 8).Value
                                    Case "STOK GRUBU": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 9).Text
                                    Case "STOK ALT GRUBU": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 10).Text
                                    Case "STOK ÖZEL KODU 1": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 11).Text
                                    Case "STOK ÖZEL KODU 2": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 12).Text
                                    Case "STOK ÖZEL KODU 3": If z > 0 Then wsRapor.Cells(yeniSatir, raporSutunNo).Value = wsStok.Cells(z, 13).Text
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

