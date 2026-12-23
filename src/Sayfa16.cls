VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa16"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri (B2:B15) deðiþtiðinde makro otomatik tetiklenir
    If Not Intersect(Target, Range("B2:B8,E2:E8")) Is Nothing Then
        
        Dim wsRapor As Worksheet, wsStokHareket As Worksheet, wsStokKart As Worksheet
        Dim tblRapor As ListObject
        Dim sonSatirHar As Long, sonSatirKart As Long, x As Long, y As Long
        
        ' ?? PANELDEKÝ KRÝTERLERÝ HAFIZAYA ALIYORUZ
        Dim kBasTarih As Date, kBitisTarih As Date
        Dim kBarkod As String, kUrunAd As String, kModul As String, kGirisCikis As String, kOdendi As String, kCariAd As String
        Dim kGrup As String, kAltGrup As String, kOz1 As String, kOz2 As String, kOz3 As String, kBirim As String
        
        ' ?? STOK HAREKETTEN OKUNACAKLAR (image_747536.png Sütun Sýralamasý)
        Dim hTarih As Date, hBarkod As String, hMiktar As Double, hUrunAd As String, hModul As String
        Dim hBirimFiyat As Double, hToplamFiyat As Double, hGirisCikis As String, hOdendi As String
        Dim hCariKod As String, hCariAd As String, hStokKod As String, hBelgeNo As String
        
        ' ?? STOK KARTINDAN ÇEKÝLECEK VE FÝLTRELENECEK ALANLAR (image_77a485.png Sütun Sýralamasý)
        Dim sGrup As String, sAltGrup As String, sOz1 As String, sOz2 As String, sOz3 As String, sBirim As String
        Dim kartEslestiMi As Boolean
        
        ' Sayfa ve Tablo Tanýmlamalarý (Sayfa isimlerini kendi dosyana göre kontrol et kankam)
        Set wsRapor = ThisWorkbook.Sheets("Stok_Hareket_Raporu")
        Set wsStokHareket = ThisWorkbook.Sheets("Stok Hareketleri") ' image_747536 sayfasý
        Set wsStokKart = ThisWorkbook.Sheets("Stok Kartlarý")       ' image_77a485 sayfasý
        Set tblRapor = wsRapor.ListObjects("StokRaporTablosu")
        
        ' Tarih Güvenlik Kontrolleri
        If IsDate(wsRapor.Range("B2").Value) Then kBasTarih = CDate(wsRapor.Range("B2").Value) Else kBasTarih = CDate("1.01.1900")
        If IsDate(wsRapor.Range("B3").Value) Then kBitisTarih = CDate(wsRapor.Range("B3").Value) Else kBitisTarih = CDate("31.12.2100")
        
        ' Filtre Metinlerini Düzenleme
        kBarkod = UCase(Trim(wsRapor.Range("B4").Text))
        kUrunAd = UCase(Trim(wsRapor.Range("B5").Text))
        kModul = UCase(Trim(wsRapor.Range("B6").Text))
        kGirisCikis = UCase(Trim(wsRapor.Range("B7").Text))
        kOdendi = UCase(Trim(wsRapor.Range("B8").Text))
        kCariAd = UCase(Trim(wsRapor.Range("E2").Text))
        kGrup = UCase(Trim(wsRapor.Range("E3").Text))
        kAltGrup = UCase(Trim(wsRapor.Range("E4").Text))
        kOz1 = UCase(Trim(wsRapor.Range("E5").Text))
        kOz2 = UCase(Trim(wsRapor.Range("E6").Text))
        kOz3 = UCase(Trim(wsRapor.Range("E7").Text))
        kBirim = UCase(Trim(wsRapor.Range("E8").Text))
        
        ' Performans için ekraný dondur, olaylarý kapat
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        ' Eski Raporu Temizle
        If Not tblRapor.DataBodyRange Is Nothing Then tblRapor.DataBodyRange.Delete
        
        sonSatirHar = wsStokHareket.Cells(wsStokHareket.Rows.Count, "A").End(xlUp).Row
        sonSatirKart = wsStokKart.Cells(wsStokKart.Rows.Count, "A").End(xlUp).Row
        
        ' ?? STOK HAREKETLERÝNÝ DÖNMEYE BAÞLIYORUZ
        If sonSatirHar >= 3 Then ' Baþlýklar ve alt baþlýklar düþünülerek 3. satýrdan baþlar
            For x = 3 To sonSatirHar
                
                ' Hareket Satýr Bilgilerini Oku (image_747536 gerçek sütun düzeni)
                If IsDate(wsStokHareket.Cells(x, 1).Value) Then hTarih = CDate(wsStokHareket.Cells(x, 1).Value) Else hTarih = CDate("1.01.1900")
                hBarkod = UCase(Trim(wsStokHareket.Cells(x, 2).Text))       ' B Sütunu
                hMiktar = Val(wsStokHareket.Cells(x, 3).Value)             ' C Sütunu
                hUrunAd = UCase(Trim(wsStokHareket.Cells(x, 4).Text))       ' D Sütunu
                hModul = UCase(Trim(wsStokHareket.Cells(x, 5).Text))        ' E Sütunu
                hBirimFiyat = Val(wsStokHareket.Cells(x, 6).Value)         ' F Sütunu
                hToplamFiyat = Val(wsStokHareket.Cells(x, 7).Value)        ' G Sütunu
                hGirisCikis = UCase(Trim(wsStokHareket.Cells(x, 8).Text))   ' H Sütunu
                hOdendi = UCase(Trim(wsStokHareket.Cells(x, 9).Text))       ' I Sütunu
                hCariKod = Trim(wsStokHareket.Cells(x, 10).Text)           ' J Sütunu
                hCariAd = UCase(Trim(wsStokHareket.Cells(x, 11).Text))      ' K Sütunu
                hStokKod = Trim(wsStokHareket.Cells(x, 12).Text)           ' L Sütunu
                hBelgeNo = Trim(wsStokHareket.Cells(x, 13).Text)           ' M Sütunu
                
                ' ?? 1. ETAP: Stok Hareket Filtreleri Uyuyor mu?
                If (hTarih >= kBasTarih And hTarih <= kBitisTarih) And _
                   (kBarkod = "" Or InStr(1, hBarkod, kBarkod) > 0) And _
                   (kUrunAd = "" Or InStr(1, hUrunAd, kUrunAd) > 0) And _
                   (kModul = "" Or InStr(1, hModul, kModul) > 0) And _
                   (kGirisCikis = "" Or hGirisCikis = kGirisCikis) And _
                   (kOdendi = "" Or hOdendi = kOdendi) And _
                   (kCariAd = "" Or InStr(1, hCariAd, kCariAd) > 0) Then
                    
                    ' Kart Bilgilerini Sýfýrla
                    sGrup = "": sAltGrup = "": sOz1 = "": sOz2 = "": sOz3 = "": sBirim = ""
                    kartEslestiMi = False
                    
                    ' ?? 2. ETAP: Stok Kart Bilgilerini Çek ve Kart Kriterlerine Göre Filtrele (image_77a485)
                    For y = 3 To sonSatirKart
                        ' Eþleþmeyi Barkod (A) veya Stok Kodu (F) üzerinden yapýyoruz
                        If (hBarkod <> "" And UCase(Trim(wsStokKart.Cells(y, 1).Text)) = hBarkod) Or _
                           (hStokKod <> "" And Trim(wsStokKart.Cells(y, 6).Text) = hStokKod) Then
                            
                            ' Resimdeki sütun sýralamasýna göre cýmbýzlýyoruz kankam
                            sGrup = UCase(Trim(wsStokKart.Cells(y, 9).Text))      ' I Sütunu: GRUBU
                            sAltGrup = UCase(Trim(wsStokKart.Cells(y, 10).Text))  ' J Sütunu: ALT GRUBU
                            sOz1 = UCase(Trim(wsStokKart.Cells(y, 11).Text))      ' K Sütunu: ÖZEL KOD 1
                            sOz2 = UCase(Trim(wsStokKart.Cells(y, 12).Text))      ' L Sütunu: ÖZEL KOD 2
                            sOz3 = UCase(Trim(wsStokKart.Cells(y, 13).Text))      ' M Sütunu: ÖZEL KOD 3
                            sBirim = UCase(Trim(wsStokKart.Cells(y, 14).Text))    ' N Sütunu: BÝRÝMÝ
                            
                            ' ?? Stok Kart Kriter Uyumluluk Testi
                            If (kGrup = "" Or InStr(1, sGrup, kGrup) > 0) And _
                               (kAltGrup = "" Or InStr(1, sAltGrup, kAltGrup) > 0) And _
                               (kOz1 = "" Or InStr(1, sOz1, kOz1) > 0) And _
                               (kOz2 = "" Or InStr(1, sOz2, kOz2) > 0) And _
                               (kOz3 = "" Or InStr(1, sOz3, kOz3) > 0) And _
                               (kBirim = "" Or sBirim = kBirim) Then
                                
                                kartEslestiMi = True
                            End If
                            Exit For
                        End If
                    Next y
                    
                    ' ?? 3. ETAP: Hareket ve Kart Bilgileri Filtreyi Geçtiyse Rapora Satýr Olarak Bas
                    If kartEslestiMi Or (sGrup = "" And kGrup = "" And kAltGrup = "" And kOz1 = "" And kOz2 = "" And kOz3 = "" And kBirim = "") Then
                        
                        Dim yeniSatir As ListRow
                        Set yeniSatir = tblRapor.ListRows.Add
                        
                        ' Tabloya jilet gibi diziyoruz
                        yeniSatir.Range(1, 1).Value = wsStokHareket.Cells(x, 1).Text   ' Tarih
                        yeniSatir.Range(1, 2).Value = wsStokHareket.Cells(x, 2).Text   ' Barkodu
                        yeniSatir.Range(1, 3).Value = wsStokHareket.Cells(x, 3).Value  ' Miktar
                        yeniSatir.Range(1, 4).Value = wsStokHareket.Cells(x, 4).Text   ' Ürün Adý
                        yeniSatir.Range(1, 5).Value = wsStokHareket.Cells(x, 5).Text   ' Ýlgili Modül
                        yeniSatir.Range(1, 6).Value = wsStokHareket.Cells(x, 6).Value  ' Birim Fiyat
                        yeniSatir.Range(1, 7).Value = wsStokHareket.Cells(x, 7).Value  ' Toplam Fiyat
                        yeniSatir.Range(1, 8).Value = wsStokHareket.Cells(x, 8).Text   ' Giriþ-Çýkýþ
                        yeniSatir.Range(1, 9).Value = wsStokHareket.Cells(x, 9).Text   ' Ödendi
                        yeniSatir.Range(1, 10).Value = hCariKod                        ' Ýlgili Cari Kodu
                        yeniSatir.Range(1, 11).Value = wsStokHareket.Cells(x, 11).Text ' Ýlgili Cari Adý-Soyadý
                        yeniSatir.Range(1, 12).Value = hStokKod                        ' Ýlgili Stok Kodu
                        yeniSatir.Range(1, 13).Value = hBelgeNo                        ' Ýlgili Belge No
                        
                        ' Karttan gelen ek zýrhlý bilgiler ??
                        If kartEslestiMi Then
                            yeniSatir.Range(1, 14).Value = wsStokKart.Cells(y, 9).Text   ' Grubu
                            yeniSatir.Range(1, 15).Value = wsStokKart.Cells(y, 10).Text  ' Alt Grubu
                            yeniSatir.Range(1, 16).Value = wsStokKart.Cells(y, 11).Text  ' Özel Kod 1
                            yeniSatir.Range(1, 17).Value = wsStokKart.Cells(y, 12).Text  ' Özel Kod 2
                            yeniSatir.Range(1, 18).Value = wsStokKart.Cells(y, 13).Text  ' Özel Kod 3
                            yeniSatir.Range(1, 19).Value = wsStokKart.Cells(y, 14).Text  ' Birimi
                        End If
                    End If
                End If
                
            Next x
        End If
        
        ' Ekraný ve olaylarý geri açýyoruz
        Application.EnableEvents = True
        Application.ScreenUpdating = True
    End If
End Sub
