Attribute VB_Name = "Module1"
Sub Anasayfa_Ekrani()
Sheets("Ana Sayfa").Activate



End Sub
Sub Stok_Rapor_Ekrani()
Sheets("Stok_Raporla").Activate



End Sub

Sub Cari_Rapor_Ekrani()
Sheets("Cari_Raporla").Activate



End Sub
Sub Cari_Hareket_Raporu_Ekrani()
Sheets("Cari_Hareket_Raporu").Activate



End Sub
Sub Stok_Hareket_Raporu_Ekrani()
Sheets("Stok_Hareket_Raporu").Activate



End Sub
Sub Dinamik_Fatura_Raporu_Ekrani()
Sheets("Dinamik_Fatura_Raporu").Activate



End Sub
Sub Fatura_Hareket_Raporu_Ekrani()
Sheets("Fatura_Hareket_Raporu").Activate



End Sub
Sub Fatura_Ekrani()
Sheets("Fatura Modülü").Activate



End Sub

Sub Faturayibul()
Dim wsRapor As Worksheet
Dim wsFatura As Worksheet
Dim belgeNo As String
Dim seciliSatir As Long

Set wsFatura = ThisWorkbook.Sheets("Fatura Modülü")
 Set wsRapor = ActiveSheet
 seciliSatir = ActiveCell.Row
 
 If seciliSatir < 21 Or wsRapor.Cells(seciliSatir, "A").Value = "" Then
        MsgBox "Lütfen rapor tablosundan geçerli bir hareket satýrýna týklayýn ", vbExclamation, "Hatalý Seçim"
        Exit Sub
    End If
    
    belgeNo = Trim(wsRapor.Cells(seciliSatir, "A").Text)
    
  Sheets("Fatura Modülü").Activate
    wsFatura.Cells(2, "F").Value = belgeNo
   Call Fatura_Getir
    

End Sub






Sub RapordanStokFormunaAktar()
    Dim wsRapor As Worksheet, wsStokKart As Worksheet, wsStokHareket As Worksheet
    Dim tblStokHareket As ListObject, tblRow As ListRow
    Dim seciliSatir As Long, x As Long, sonSatirStok As Long
    Dim belgeNo As String, stokKodu As String
    Dim kayitBulundu As Boolean, stokKartBulundu As Boolean
    Dim Modul As String
    
    
    ' 1. Adým: Aktif Rapor Sayfasýný ve Seçili Satýrý Alalým
    Set wsRapor = ActiveSheet
    seciliSatir = ActiveCell.Row
    
    ' Satýr Kontrolü (Veriler 21. satýrdan baþlýyor)
    If seciliSatir < 21 Or wsRapor.Cells(seciliSatir, "A").Value = "" Then
        MsgBox "Lütfen rapor tablosundan geçerli bir hareket satýrýna týklayýn ", vbExclamation, "Hatalý Seçim"
        Exit Sub
    End If
    Modul = wsRapor.Cells(seciliSatir, "E").Text
    If Not Modul = "STKHR" Then
    MsgBox "Seçim bir hareket deðildir. ", vbExclamation, "Hatalý Seçim"
    Exit Sub
    
    End If
    
    ' 2. Adým: Önceki ekrana göre K ve L sütunlarýndan anahtarlarý çekiyoruz
    stokKodu = Trim(wsRapor.Cells(seciliSatir, "L").Text) ' ÝLGÝLÝ STOK KODU (K Sütunu)
    belgeNo = Trim(wsRapor.Cells(seciliSatir, "M").Text)  ' ÝLGÝLÝ BELGE NO (L Sütunu)
    
    If belgeNo = "" Then
        MsgBox "Seçtiðiniz satýrda Belge Numarasý bulunamadý!", vbCritical, "Veri Eksik"
        Exit Sub
    End If
    
    ' 3. Adým: StokHareket Formunu Hafýzaya Yüklüyoruz
    Load StokHareket
    
    ' ==========================================================
    ' ?? YENÝ ÞEMAYA GÖRE STOK KARTLARINDAN VERÝ ÇEKME BÖLÜMÜ
    ' ==========================================================
    Set wsStokKart = ThisWorkbook.Sheets("Stok Kartlarý")
    sonSatirStok = wsStokKart.Cells(wsStokKart.Rows.Count, "F").End(xlUp).Row ' Stok Kodu F sütununda (6. sütun)
    
    ' Gönderdiðin son görseldeki sütun indekslerine göre birebir eþitleme:
    For x = 2 To sonSatirStok
        If Trim(wsStokKart.Cells(x, 6).Text) = stokKodu Then ' F Sütunundaki STOK KODU eþleþtiðinde
            
            StokHareket.Label6.Caption = wsStokKart.Cells(x, 6).Text    ' F Sütunu -> STOK KODU
            StokHareket.Label7.Caption = wsStokKart.Cells(x, 2).Text    ' B Sütunu -> Ürün Adý
            StokHareket.Label8.Caption = wsStokKart.Cells(x, 14).Text   ' N Sütunu -> BÝRÝMÝ
            StokHareket.Label9.Caption = wsStokKart.Cells(x, 1).Text    ' A Sütunu -> Barkodu
            StokHareket.Label67.Caption = wsStokKart.Cells(x, 5).Text   ' E Sütunu -> Kalan Stok
            
            stokKartBulundu = True
            Exit For
        End If
    Next x
    
    ' Kartlarda bulunamadýysa bile form kýrýlmasýn diye en azýndan aranan kodu basalým
    If Not stokKartBulundu Then
        StokHareket.Label6.Caption = stokKodu
    End If
    ' ==========================================================
    
    ' 4. Adým: Stok Hareketleri Ana Veri Tablosundan Fiþ Detaylarýný Forma Doldurma
    Set wsStokHareket = ThisWorkbook.Sheets("Stok Hareketleri")
    Set tblStokHareket = wsStokHareket.ListObjects("StokHareketleri")
    
    ' Belge numarasýný forma yazýyoruz
    StokHareket.belgenotext.Text = belgeNo
    
    ' Ýlk baþta senin paylaþtýðýn "Kaydet" þemasýna göre (Range 1-13) verileri kutulara dolduruyoruz:
    For Each tblRow In tblStokHareket.ListRows
        ' 13. sütundaki Belge Numarasýný kontrol et
        If Trim(tblRow.Range(13).Text) = belgeNo Then
            StokHareket.TextBox1.Text = tblRow.Range(1).Text        ' Tarih (1. Sütun)
            StokHareket.TextBox3.Text = tblRow.Range(3).Text        ' Miktar (3. Sütun)
            StokHareket.TextBox5.Text = tblRow.Range(6).Text        ' Fiyat/Tutar (6. Sütun)
            StokHareket.Label70.Caption = tblRow.Range(7).Text      ' 7. Sütun
            StokHareket.TextBox2.Text = tblRow.Range(8).Text        ' GÝRÝÞ/ÇIKIÞ seçeneði (8. Sütun)
            
            ' Karttan dolan dinamik isim yerine hareket anýndaki orijinal veri kalsýn istersen:
            If Trim(tblRow.Range(4).Text) <> "" Then StokHareket.Label7.Caption = tblRow.Range(4).Text
            
            kayitBulundu = True
            Exit For ' Form ana ekran verileri için ilk satýr bilgisi yeterli
        End If
    Next tblRow
    
    ' 5. Adým: Formu Ekranda Göster
    If kayitBulundu Then
        StokHareket.Show
    Else
        MsgBox "Seçilen belge numarasý ('" & belgeNo & "') Stok Hareketleri ana tablosunda bulunamadý!", vbCritical, "Hata"
        Unload StokHareket
    End If
    
End Sub


Sub Düðme1_Týklat()
UserForm2.Show



End Sub

Sub Carihareketlereisle()
CariHareket.Show

End Sub

Sub Stokhareketlereisle()
StokHareket.Show

End Sub

Sub Faturacari()
'
' Faturacari Makro
'

'
  Frm_CariBul.Show
   
End Sub
