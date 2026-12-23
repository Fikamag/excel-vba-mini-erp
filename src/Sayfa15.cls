VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa15"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Sub RapordanCariFormunaAktar()
    Dim wsRapor As Worksheet, wsCariKart As Worksheet, wsCariHareket As Worksheet
    Dim tblCariHareket As ListObject, tblRow As ListRow
    Dim seciliSatir As Long, x As Long, sonSatirCari As Long
    Dim belgeNo As String, cariKod As String
    Dim kayitBulundu As Boolean, cariKartBulundu As Boolean
    Dim Modul As String
    
    ' 1. Adým: Aktif Rapor Sayfasýný ve Seçili Satýrý Alalým
    Set wsRapor = ActiveSheet
    seciliSatir = ActiveCell.Row
    
    ' Satýr Kontrolü (Veriler 22. satýrdan baþlýyor)
    If seciliSatir < 21 Or wsRapor.Cells(seciliSatir, "A").Value = "" Then
        MsgBox "Lütfen rapor tablosundan geçerli bir hareket satýrýna týklayýnýz.", vbExclamation, "Hatalý Seçim"
        Exit Sub
    End If
    
    Modul = wsRapor.Cells(seciliSatir, "F").Text
    
    If Not Modul = "Cari Hareket" Then
    MsgBox "Seçim bir cari hareket deðildir.", vbExclamation, "Hatalý Seçim"
        Exit Sub
        End If
        
    
    
    ' 2. Adým: H ve I Sütunlarýndan Verileri Çekiyoruz ??
    belgeNo = Trim(wsRapor.Cells(seciliSatir, "H").Text) ' BELGE NO (H Sütunu)
    cariKod = Trim(wsRapor.Cells(seciliSatir, "I").Text)  ' ÝLGÝLÝ CARÝ KODU (I Sütunu)
    
    If belgeNo = "" Then
        MsgBox "Seçtiðiniz satýrda Belge Numarasý bulunamadý!", vbCritical, "Veri Eksik"
        Exit Sub
    End If
    
    ' 3. Adým: CariHareket Formunu Hafýzaya Yüklüyoruz
    Load CariHareket
    
    ' ==========================================
    ' ?? YENÝ BÖLÜM: CARÝ KODUNA GÖRE KART BÝLGÝLERÝNÝ BULMA
    ' ==========================================
    ' NOT: Cari kartlarýnýn tutulduðu sayfa adýný "Cari Kartlar" varsaydým. Sayfa adýn farklýysa alttaki týrnak içini deðiþtir kanka.
    Set wsCariKart = ThisWorkbook.Sheets("Cari Kartlar")
    sonSatirCari = wsCariKart.Cells(wsCariKart.Rows.Count, "E").End(xlUp).Row ' Cari Kodu E sütununda (5. sütun) varsayarak aratýyoruz
    
    ' Cari Kartlar sayfasýnda kodu yukarýdan aþaðýya arýyoruz (Döngüdeki 'x' senin istediðin satýr indeksini temsil eder)
    For x = 2 To sonSatirCari
        If Trim(wsCariKart.Cells(x, 5).Text) = cariKod Then ' 5. Sütun (E Sütunu) Cari Kodu ise
            
            ' Tam senin istediðin þemaya göre Label'larý dolduruyoruz kankam:
            CariHareket.Label6.Caption = wsCariKart.Cells(x, 5).Text
            CariHareket.Label7.Caption = wsCariKart.Cells(x, 1).Text
            CariHareket.Label8.Caption = wsCariKart.Cells(x, 7).Text
            CariHareket.Label9.Caption = wsCariKart.Cells(x, 8).Text
            CariHareket.Label67.Caption = wsCariKart.Cells(x, 4).Text
            
            cariKartBulundu = True
            Exit For
        End If
    Next x
    
    ' Eðer ana kart listesinde cari kod bulunamazsa formu boþ býrakmamak için rapordaki kodu basalým
    If Not cariKartBulundu Then
        CariHareket.Label7.Caption = cariKod
    End If
    ' ==========================================
    
    ' 4. Adým: Cari Hareketler Tablosundan Belgeye Ait Hareket Verilerini Doldurma
    Set wsCariHareket = ThisWorkbook.Sheets("Cari Hareketler")
    Set tblCariHareket = wsCariHareket.ListObjects("CariHareket")
    
    ' Belge numarasýný formdaki yerine yazýyoruz
    CariHareket.belgenotext.Text = belgeNo
    
    ' Ana hareket tablosunda (8. sütunda) Belge No aratýp form kutularýný besliyoruz
    For Each tblRow In tblCariHareket.ListRows
        If Trim(tblRow.Range(8).Text) = belgeNo Then
            CariHareket.TextBox1.Text = tblRow.Range(1).Text        ' Tarih
            CariHareket.TextBox4.Text = tblRow.Range(5).Text        ' Açýklama
            CariHareket.ComboBox1.Text = tblRow.Range(7).Text       ' Tip
            
            ' Tediye veya Tahsilat tutar kontrolü ve TextBox2/TextBox3 yerleþimi
            If Trim(tblRow.Range(3).Text) <> "" Then
                CariHareket.TextBox2.Text = "TEDÝYE"
                CariHareket.TextBox3.Text = tblRow.Range(3).Text
            ElseIf Trim(tblRow.Range(4).Text) <> "" Then
                CariHareket.TextBox2.Text = "TAHSÝLAT"
                CariHareket.TextBox3.Text = tblRow.Range(4).Text
            End If
            
            kayitBulundu = True
            Exit For
        End If
    Next tblRow
    
    ' 5. Adým: Formu Göster veya Hatayla Kapat
    If kayitBulundu Then
        CariHareket.Show
    Else
        MsgBox "Seçilen belge numarasý ('" & belgeNo & "') Cari Hareketler ana tablosunda bulunamadý!", vbCritical, "Hata"
        Unload CariHareket
    End If
    
End Sub



Private Sub Worksheet_Change(ByVal Target As Range)
    ' ?? Filtre hücrelerinden biri (B2:B14) deðiþtiðinde makro otomatik tetiklenir
    If Not Intersect(Target, Range("B2:B14,E2:E8")) Is Nothing Then
   
        
        Dim wsRapor As Worksheet, wsHareket As Worksheet, wsCari As Worksheet
        Dim tblRapor As ListObject
        Dim sonSatirHar As Long, sonSatirCari As Long, x As Long, y As Long
        
        ' ?? 1. PANELDEKÝ TÜM KRÝTERLERÝ HAFIZAYA ALIYORUZ
        Dim kBasTarih As Date, kBitisTarih As Date
        Dim kCariAd As String, kModul As String, kIslem As String, kBelge As String
        Dim kGrup As String, kAltGrup As String, kOz1 As String, kOz2 As String, kOz3 As String, kIl As String, kIlce As String
        
        ' ?? HAREKETTEN OKUNACAK VERÝLER (image_763b6a.png Düzeni)
        Dim hTarih As Date, hCariAd As String, hBorc As String, hAlacak As String, hAciklama As String
        Dim hModul As String, hIslem As String, hBelge As String, hCariKod As String
        
        ' ?? KARTTAN ÇEKÝLECEK VE FÝLTRELENECEK VERÝLER (image_756a10.png Düzeni)
        Dim cGrup As String, cAltGrup As String, cOz1 As String, cOz2 As String, cOz3 As String, cIl As String, cIlce As String
        Dim filtreUyumluMu As Boolean
        
        Set wsRapor = ThisWorkbook.Sheets("Cari_Hareket_Raporu")
        Set wsHareket = ThisWorkbook.Sheets("Cari Hareketler")
        Set wsCari = ThisWorkbook.Sheets("Cari Kartlar")
        Set tblRapor = wsRapor.ListObjects("RaporHareketTablosu")
        
        ' Tarih Güvenlik Süzgeçleri
        If IsDate(wsRapor.Range("B2").Value) Then kBasTarih = CDate(wsRapor.Range("B2").Value) Else kBasTarih = CDate("1.01.1900")
        If IsDate(wsRapor.Range("B3").Value) Then kBitisTarih = CDate(wsRapor.Range("B3").Value) Else kBitisTarih = CDate("31.12.2100")
        
        ' Tüm Arama Kriterlerini Büyük Harfe ve Temiz Metne Çeviriyoruz
        kCariAd = UCase(Trim(wsRapor.Range("B4").Text))
        kModul = UCase(Trim(wsRapor.Range("B5").Text))
        kIslem = UCase(Trim(wsRapor.Range("B6").Text))
        kBelge = UCase(Trim(wsRapor.Range("B7").Text))
        kGrup = UCase(Trim(wsRapor.Range("E2").Text))
        kAltGrup = UCase(Trim(wsRapor.Range("E3").Text))
        kOz1 = UCase(Trim(wsRapor.Range("E4").Text))
        kOz2 = UCase(Trim(wsRapor.Range("E5").Text))
        kOz3 = UCase(Trim(wsRapor.Range("E6").Text))
        kIl = UCase(Trim(wsRapor.Range("E7").Text))
        kIlce = UCase(Trim(wsRapor.Range("E8").Text))
        
        ' Performans Ayarlarý (Donmayý engeller)
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        
        ' Eski rapor tablosunu tamamen temizle
        If Not tblRapor.DataBodyRange Is Nothing Then tblRapor.DataBodyRange.Delete
        
        sonSatirHar = wsHareket.Cells(wsHareket.Rows.Count, "A").End(xlUp).Row
        sonSatirCari = wsCari.Cells(wsCari.Rows.Count, "A").End(xlUp).Row
        
        ' ?? ANA DÖNGÜ: HAREKETLERÝ TEK TEK TARAMAYA BAÞLA
        If sonSatirHar >= 2 Then
            For x = 2 To sonSatirHar
                
                ' Hareket Satýr Bilgilerini Al
                If IsDate(wsHareket.Cells(x, 1).Value) Then hTarih = CDate(wsHareket.Cells(x, 1).Value) Else hTarih = CDate("1.01.1900")
                hCariAd = UCase(Trim(wsHareket.Cells(x, 2).Text))
                hBorc = wsHareket.Cells(x, 3).Text
                hAlacak = wsHareket.Cells(x, 4).Text
                hAciklama = wsHareket.Cells(x, 5).Text
                hModul = UCase(Trim(wsHareket.Cells(x, 6).Text))
                hIslem = UCase(Trim(wsHareket.Cells(x, 7).Text))
                hBelge = UCase(Trim(wsHareket.Cells(x, 8).Text))
                hCariKod = Trim(wsHareket.Cells(x, 9).Text)
                
                ' ?? 1. KONTROL AÞAMASI: Temel Hareket Filtreleri Uyuyor mu?
                If (hTarih >= kBasTarih And hTarih <= kBitisTarih) And _
                   (kCariAd = "" Or InStr(1, hCariAd, kCariAd) > 0) And _
                   (kModul = "" Or InStr(1, hModul, kModul) > 0) And _
                   (kIslem = "" Or InStr(1, hIslem, kIslem) > 0) And _
                   (kBelge = "" Or InStr(1, hBelge, kBelge) > 0) Then
                    
                    ' Kart Bilgilerini Sýfýrla
                    cGrup = "": cAltGrup = "": cOz1 = "": cOz2 = "": cOz3 = "": cIl = "": cIlce = ""
                    filtreUyumluMu = False
                    
                    ' ?? 2. KONTROL AÞAMASI: Cari Kart Bilgilerini Çek ve Kart Filtrelerine Göre Süz
                    For y = 2 To sonSatirCari
                        ' Eþleþmeyi kod veya isim üzerinden yap
                        If (hCariKod <> "" And Trim(wsCari.Cells(y, 5).Text) = hCariKod) Or _
                           (hCariKod = "" And UCase(Trim(wsCari.Cells(y, 1).Text)) = hCariAd) Then
                            
                            ' Resimdeki (image_756a10.png) gerçek sütun endekslerinden oku
                            cGrup = UCase(Trim(wsCari.Cells(y, 9).Text))      ' I Sütunu
                            cAltGrup = UCase(Trim(wsCari.Cells(y, 10).Text))  ' J Sütunu
                            cOz1 = UCase(Trim(wsCari.Cells(y, 11).Text))      ' K Sütunu
                            cOz2 = UCase(Trim(wsCari.Cells(y, 12).Text))      ' L Sütunu
                            cOz3 = UCase(Trim(wsCari.Cells(y, 13).Text))      ' M Sütunu
                            cIl = UCase(Trim(wsCari.Cells(y, 17).Text))       ' T Sütunu
                            cIlce = UCase(Trim(wsCari.Cells(y, 18).Text))     ' U Sütunu
                            
                            ' ?? EN KRÝTÝK FÝLTRELEME: Karttan çekilen veriler paneldeki aramalara uyuyor mu?
                            If (kGrup = "" Or InStr(1, cGrup, kGrup) > 0) And _
                               (kAltGrup = "" Or InStr(1, cAltGrup, kAltGrup) > 0) And _
                               (kOz1 = "" Or InStr(1, cOz1, kOz1) > 0) And _
                               (kOz2 = "" Or InStr(1, cOz2, kOz2) > 0) And _
                               (kOz3 = "" Or InStr(1, cOz3, kOz3) > 0) And _
                               (kIl = "" Or InStr(1, cIl, kIl) > 0) And _
                               (kIlce = "" Or InStr(1, cIlce, kIlce) > 0) Then
                                
                                filtreUyumluMu = True
                            End If
                            Exit For
                        End If
                    Next y
                    
                    ' ?? 3. AÞAMA: Eðer hareket ve kart bilgileri filtre ambarýndan tam not aldýysa tabloya bas!
                    ' (Eðer kart bulunamadýysa ve kullanýcý kart filtresi girmediyse yine listelensin)
                    If filtreUyumluMu Or (cGrup = "" And kGrup = "" And kAltGrup = "" And kOz1 = "" And kOz2 = "" And kOz3 = "" And kIl = "" And kIlce = "") Then
                        
                        Dim yeniSatir As ListRow
                        Set yeniSatir = tblRapor.ListRows.Add
                        
                        ' Tabloya (image_74e2ae.png) sýrasýyla jilet gibi yerleþtirme
                        yeniSatir.Range(1, 1).Value = wsHareket.Cells(x, 1).Text  ' Tarih
                        yeniSatir.Range(1, 2).Value = wsHareket.Cells(x, 2).Text  ' Cari Adý
                        yeniSatir.Range(1, 3).Value = hBorc                        ' Borç
                        yeniSatir.Range(1, 4).Value = hAlacak                      ' Alacak
                        yeniSatir.Range(1, 5).Value = hAciklama                    ' Açýklama
                        yeniSatir.Range(1, 6).Value = wsHareket.Cells(x, 6).Text  ' Hangi Modül
                        yeniSatir.Range(1, 7).Value = wsHareket.Cells(x, 7).Text  ' Yapýlan Ýþlem Türü
                        yeniSatir.Range(1, 8).Value = wsHareket.Cells(x, 8).Text  ' Belge No
                        yeniSatir.Range(1, 9).Value = hCariKod                    ' Ýlgili Cari Kodu
                        
                        ' Karttan süzülüp gelen iliþkisel alanlar ??
                        yeniSatir.Range(1, 10).Value = wsCari.Cells(y, 9).Text    ' Grubu
                        yeniSatir.Range(1, 11).Value = wsCari.Cells(y, 10).Text   ' Alt Grubu
                        yeniSatir.Range(1, 12).Value = wsCari.Cells(y, 11).Text   ' Özel Kod 1
                        yeniSatir.Range(1, 13).Value = wsCari.Cells(y, 12).Text   ' Özel Kod 2
                        yeniSatir.Range(1, 14).Value = wsCari.Cells(y, 13).Text   ' Özel Kod 3
                        yeniSatir.Range(1, 15).Value = wsCari.Cells(y, 17).Text   ' Ýli
                        yeniSatir.Range(1, 16).Value = wsCari.Cells(y, 18).Text   ' Ýlçesi
                    End If
                End If
                
            Next x
        End If
        
        ' Ekraný ve olaylarý güvenle serbest býrak
        Application.EnableEvents = True
        Application.ScreenUpdating = True
       
    End If
End Sub

