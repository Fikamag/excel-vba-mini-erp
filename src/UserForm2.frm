VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm2 
   Caption         =   "STOK VE CARÝ EKLEME"
   ClientHeight    =   5925
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   18645
   OleObjectBlob   =   "UserForm2.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim IslemTuru As String
Dim SayiKutulari As New Collection
Dim TarihKutulari As New Collection


Private Sub CommandButton1_Click()
Dim ws As Worksheet
    Dim yeniSatir As ListRow
    Dim ctrl As Control
    textstokkodu.Text = YeniNumaraVer("Stok Kart")
    Set ws = ThisWorkbook.Sheets("Stok Kartlarý")
    
    Set yeniSatir = ws.ListObjects("Stokkart").ListRows.Add
    
    yeniSatir.Range(1) = textbarkodu.Text       ' A Sütunu (Tarih)
    yeniSatir.Range(2) = textstokadi.Text    ' B Sütunu (Ürün Kodu)
    yeniSatir.Range(6) = textstokkodu.Text      ' C Sütunu (Miktar)
    yeniSatir.Range(7) = textalisfiyati.Text
    yeniSatir.Range(8) = textsatisfiyati.Text
    yeniSatir.Range(9) = combostokgrubu.Text
    yeniSatir.Range(10) = combostokaltgrubu.Text
    yeniSatir.Range(11) = stokozelkodu1text.Text
    yeniSatir.Range(12) = stokozelkodu2text.Text
    yeniSatir.Range(13) = stokozelkodu3text.Text
     yeniSatir.Range(14) = combostokbirimi.Text
      yeniSatir.Range(15) = combostokkdv.Text
    
    For Each ctrl In Me.Controls
        ' Kontrol bir TextBox ise içini temizler
        If TypeName(ctrl) = "TextBox" Or _
            TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
    
    MsgBox "Kayýt baþarýyla eklendi!", vbInformation
    
    
End Sub



Private Sub CommandButton10_Click()
Frm_StokBul.Show

End Sub

Private Sub CommandButton11_Click()
Frm_CariBul.Show
End Sub

Private Sub CommandButton2_Click()
If textstokkodu.Text = "" Then
        MsgBox "Düzenleme yapabilmek için Stok Kodu alaný dolu olmalýdýr!", vbExclamation, "Eksik Bilgi"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim x As Long
    Dim bulundu As Boolean
    
    Set ws = ThisWorkbook.Sheets("Stok Kartlarý")
    Set tbl = ws.ListObjects(1)
    
    bulundu = False
    
    For x = 1 To tbl.ListRows.Count
        ' ?? ÇÝFTE KONTROL: Deðiþtirilecek doðru satýrý buluyoruz
        If UCase(CStr(tbl.DataBodyRange(x, 6).Value)) = UCase(textstokkodu.Text) Then
        
            
            bulundu = True
            
            ' Kodu ve Adý deðiþtirtmiyoruz (onlar bizim anahtarýmýz), DÝÐER bilgileri güncelliyoruz:
            ' (Buradaki sütun numaralarýný ve TextBox isimlerini kendi sayfana göre ayarla)
            tbl.DataBodyRange(x, 1).Value = textbarkodu.Text       ' 3. Sütuna yeni telefonu yaz
            tbl.DataBodyRange(x, 2).Value = textstokadi.Text         ' 4. Sütuna yeni adresi yaz
            tbl.DataBodyRange(x, 7).Value = textalisfiyati.Text       ' A Sütunu (Tarih)
            tbl.DataBodyRange(x, 8).Value = textsatisfiyati.Text
            tbl.DataBodyRange(x, 9).Value = combostokgrubu.Text
            tbl.DataBodyRange(x, 10).Value = combostokaltgrubu.Text
            tbl.DataBodyRange(x, 11).Value = stokozelkodu1text.Text
            tbl.DataBodyRange(x, 12).Value = stokozelkodu2text.Text
            tbl.DataBodyRange(x, 13).Value = stokozelkodu3text.Text
            tbl.DataBodyRange(x, 14).Value = combostokbirimi.Text
            tbl.DataBodyRange(x, 15).Value = combostokkdv.Text
            
    
            
            MsgBox "Stok bilgileri baþarýyla güncellendi.", vbInformation, "Güncellendi"
            Exit For
        End If
    Next x
    
    If bulundu = False Then
        MsgBox "Yazdýðýnýz Stok Kodu ile eþleþen bir kayýt bulunamadýðý için bilgiler güncellenemedi!", vbCritical, "Hata"
    End If

End Sub

Private Sub CommandButton3_Click()
 If textstokkodu.Text = "" Then
        MsgBox "Lütfen silinecek kaydýn Kodunu Doldurun", vbExclamation, "Eksik Bilgi"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim x As Long
    Dim bulundu As Boolean
    Dim onay As VbMsgBoxResult
    
    ' Sayfa ve Tablo adýný kendi projene göre ayarla dostum
    Set ws = ThisWorkbook.Sheets("Stok Kartlarý")
    Set tbl = ws.ListObjects(1) ' Sayfadaki ilk tablo
    
    bulundu = False
    
    ' Tabloyu aþaðýdan yukarýya doðru tarýyoruz (Satýr silerken her zaman alttan üste taranýr)
    For x = tbl.ListRows.Count To 1 Step -1
        ' ?? ÇÝFTE KONTROL: Hem Kod hem de Ýsim eþleþiyor mu?
        If UCase(CStr(tbl.DataBodyRange(x, 6).Value)) = UCase(textstokkodu) Then
        
            
            bulundu = True
            
            ' Kullanýcýdan son onay alýnýyor
            onay = MsgBox(textstokadi.Text & " isimli stoðu silmek istediðinize emin misiniz?", _
                          vbYesNo + vbQuestion, "Kayýt Silme Onayý")
            
            If onay = vbYes Then
                tbl.ListRows(x).Delete ' Tablodaki satýrý güvenle siler, formüller bozulmaz
                MsgBox "Kayýt baþarýyla silindi.", vbInformation, "Baþarýlý"
                
                ' Formdaki kutularý temizle
                
                For Each ctrl In Me.Controls
        ' Kontrol bir TextBox ise içini temizler
        If TypeName(ctrl) = "TextBox" Or TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
            Else
                MsgBox "Silme iþlemi kullanýcý tarafýndan iptal edildi.", vbInformation, "Ýptal"
            End If
            
            Exit For ' Satýrý bulup iþlem yaptýðýmýz için döngüden çýkýyoruz
        End If
    Next x
    
    ' Eðer eþleþme bulunamadýysa uyarý ver
    If bulundu = False Then
        MsgBox "Girdiðiniz Stok Kodu tablodaki hiçbir kayýtla eþleþmedi!" & vbCrLf & _
               "Lütfen bilgileri kontrol edin.", vbCritical, "Hatalý Eþleþme"
    End If
End Sub



Private Sub CommandButton4_Click()
Dim ws As Worksheet
    Dim yeniSatir As ListRow
    Dim ctrl As Control
    carikodutext.Text = YeniNumaraVer("Cari Kart")
    
    Set ws = ThisWorkbook.Sheets("Cari Kartlar")
    
    Set yeniSatir = ws.ListObjects("CariKart").ListRows.Add
    
    yeniSatir.Range(1) = cariaditext.Text       ' A Sütunu (Tarih)
    yeniSatir.Range(5) = carikodutext.Text    ' B Sütunu (Ürün Kodu)
    yeniSatir.Range(6) = cariunvanitext.Text      ' C Sütunu (Miktar)
    yeniSatir.Range(7) = tckimliknotext.Text
    yeniSatir.Range(8) = verginotext.Text
    yeniSatir.Range(9) = combocarigrubu.Text
    yeniSatir.Range(10) = combocarialtgrubu.Text
    yeniSatir.Range(11) = cariozelkodu1text.Text
    yeniSatir.Range(12) = cariozelkodu2text.Text
    yeniSatir.Range(13) = cariozelkodu3text.Text
    yeniSatir.Range(14) = caritelefontext.Text
    yeniSatir.Range(15) = cariadresitext.Text
    yeniSatir.Range(16) = carimailtext.Text
    yeniSatir.Range(17) = textili.Text
    yeniSatir.Range(18) = textilcesi.Text
    
    
    For Each ctrl In Me.Controls
        ' Kontrol bir TextBox ise içini temizler
        If TypeName(ctrl) = "TextBox" Or _
            TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
   
    
    MsgBox "Kayýt baþarýyla eklendi!", vbInformation
End Sub

Private Sub CommandButton5_Click()

    If carikodutext.Text = "" Then
        MsgBox "Düzenleme yapabilmek için Cari Kodu ve Cari Adý alanlarý dolu olmalýdýr!", vbExclamation, "Eksik Bilgi"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim x As Long
    Dim bulundu As Boolean
    
    Set ws = ThisWorkbook.Sheets("Cari Kartlar")
    Set tbl = ws.ListObjects(1)
    
    bulundu = False
    
    For x = 1 To tbl.ListRows.Count
        ' ?? ÇÝFTE KONTROL: Deðiþtirilecek doðru satýrý buluyoruz
        If UCase(CStr(tbl.DataBodyRange(x, 5).Value)) = UCase(carikodutext.Text) Then
            
            bulundu = True
            
            ' Kodu ve Adý deðiþtirtmiyoruz (onlar bizim anahtarýmýz), DÝÐER bilgileri güncelliyoruz:
            ' (Buradaki sütun numaralarýný ve TextBox isimlerini kendi sayfana göre ayarla)
            tbl.DataBodyRange(x, 1).Value = cariaditext.Text       ' 3. Sütuna yeni telefonu yaz
            tbl.DataBodyRange(x, 5).Value = carikodutext.Text         ' 4. Sütuna yeni adresi yaz
            tbl.DataBodyRange(x, 6).Value = cariunvanitext.Text  ' 5. Sütuna vergi dairesini yaz
            tbl.DataBodyRange(x, 7).Value = tckimliknotext.Text       ' A Sütunu (Tarih)
            tbl.DataBodyRange(x, 8).Value = verginotext.Text
            tbl.DataBodyRange(x, 9).Value = combocarigrubu.Text
            tbl.DataBodyRange(x, 10).Value = combocarialtgrubu.Text
            tbl.DataBodyRange(x, 11).Value = cariozelkodu1text.Text
            tbl.DataBodyRange(x, 12).Value = cariozelkodu2text.Text
            tbl.DataBodyRange(x, 13).Value = cariozelkodu3text.Text
            tbl.DataBodyRange(x, 14).Value = caritelefontext.Text
            tbl.DataBodyRange(x, 15).Value = cariadresitext.Text
            tbl.DataBodyRange(x, 16).Value = carimailtext.Text
            tbl.DataBodyRange(x, 17).Value = textili.Text
            tbl.DataBodyRange(x, 18).Value = textilcesi.Text
    
            
            MsgBox "Cari bilgileri baþarýyla güncellendi.", vbInformation, "Güncellendi"
            Exit For
        End If
    Next x
    
    If bulundu = False Then
        MsgBox "Yazdýðýnýz Cari Kodu ve Adý ile eþleþen bir kayýt bulunamadýðý için bilgiler güncellenemedi!", vbCritical, "Hata"
    End If

End Sub

Private Sub CommandButton6_Click()

    ' Formdaki kutularýn boþ olup olmadýðýný kontrol edelim
    If carikodutext.Text = "" Then
        MsgBox "Lütfen silinecek kaydýn hem Kodunu hem de Adýný doldurun!", vbExclamation, "Eksik Bilgi"
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim x As Long
    Dim bulundu As Boolean
    Dim onay As VbMsgBoxResult
    
    ' Sayfa ve Tablo adýný kendi projene göre ayarla dostum
    Set ws = ThisWorkbook.Sheets("Cari Kartlar")
    Set tbl = ws.ListObjects(1) ' Sayfadaki ilk tablo
    
    bulundu = False
    
    ' Tabloyu aþaðýdan yukarýya doðru tarýyoruz (Satýr silerken her zaman alttan üste taranýr)
    For x = tbl.ListRows.Count To 1 Step -1
        ' ?? ÇÝFTE KONTROL: Hem Kod hem de Ýsim eþleþiyor mu?
        If UCase(CStr(tbl.DataBodyRange(x, 5).Value)) = UCase(carikodutext) Then
            
            bulundu = True
            
            ' Kullanýcýdan son onay alýnýyor
            onay = MsgBox(cariaditext.Text & " isimli cariyi silmek istediðinize emin misiniz?", _
                          vbYesNo + vbQuestion, "Kayýt Silme Onayý")
            
            If onay = vbYes Then
                tbl.ListRows(x).Delete ' Tablodaki satýrý güvenle siler, formüller bozulmaz
                MsgBox "Kayýt baþarýyla silindi.", vbInformation, "Baþarýlý"
                
                ' Formdaki kutularý temizle
                carikodutext.Text = ""
                cariaditext.Text = ""
                For Each ctrl In Me.Controls
        ' Kontrol bir TextBox ise içini temizler
        If TypeName(ctrl) = "TextBox" Or TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
            Else
                MsgBox "Silme iþlemi kullanýcý tarafýndan iptal edildi.", vbInformation, "Ýptal"
            End If
            
            Exit For ' Satýrý bulup iþlem yaptýðýmýz için döngüden çýkýyoruz
        End If
    Next x
    
    ' Eðer eþleþme bulunamadýysa uyarý ver
    If bulundu = False Then
        MsgBox "Girdiðiniz Cari Kodu ve Cari Adý tablodaki hiçbir kayýtla eþleþmedi!" & vbCrLf & _
               "Lütfen bilgileri kontrol edin.", vbCritical, "Hatalý Eþleþme"
    End If

End Sub


Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()

Dim obje As clsGirdiKontrol
    
    ' ==========================================================
    ' ?? SADECE SAYI GÝRÝLECEK TEXTBOX'LARI BURAYA ELÝNLE YAZ:
    ' ==========================================================
    
    ' Örneðin TextBox1 miktar kutun olsun:
    Set obje = New clsGirdiKontrol
    Set obje.SayiTextBox = Me.textalisfiyati
    SayiKutulari.Add obje
    
     Set obje = New clsGirdiKontrol
    Set obje.SayiTextBox = Me.textsatisfiyati
    SayiKutulari.Add obje
    
    Set obje = New clsGirdiKontrol
    Set obje.SayiTextBox = Me.tckimliknotext
    SayiKutulari.Add obje
    
    Set obje = New clsGirdiKontrol
    Set obje.SayiTextBox = Me.verginotext
    SayiKutulari.Add obje
    ' Örneðin TextBox2 birim fiyat kutun olsun:
   
    ' Baþka sayý kutun varsa altýna kopyala-yapýþtýr yapýp adýný deðiþtir:
    ' Set obje = New clsGirdiKontrol
    ' Set obje.SayiTextBox = Me.TextBox5
    ' SayiKutulari.Add obje


    ' ==========================================================
    ' ?? SADECE TARÝH GÝRÝLECEK TEXTBOX'LARI BURAYA ELÝNLE YAZ:
    ' ==========================================================
    
    ' Örneðin TextBox3 tarih kutun olsun:
    
    
    ' Baþka tarih kutun varsa yine altýna ekle kankam:
    ' Set obje = New clsGirdiKontrol
    ' Set obje.TarihTextBox = Me.TextBox4
    ' TarihKutulari.Add obje











Dim wsBirimKdv As Worksheet
    Dim sonSatirA As Long, sonSatirB As Long, i As Long
    
    ' 1. Varsa mevcut takvim kodlarýn burada kalmaya devam etsin
 
    
    ' 2. Aktif sayfa tayini (0: Stok Sayfasý, 1: Cari Sayfasý)
    If MultiPage1.Value = 0 Then IslemTuru = "STOK" Else IslemTuru = "CARÝ"
    
    ' 3. Grup ve Alt Grup ComboBox'larýný yükleyen mevcut fonksiyonlarýmýz
    Grup_Yukle "STOK", combostokgrubu
    Grup_Yukle "CARÝ", combocarigrubu
    
    ' ==========================================================
    ' ?? YENÝ: BÝRÝM VE KDV COMBOBOX'LARINI DOLDURMA ZIRHI
    ' ==========================================================
    Set wsBirimKdv = ThisWorkbook.Sheets("BÝRÝM VE KDV")
    
    ' --- A) Birimi ComboBox'ýný Doldurma (A Sütunu) ---
    combostokbirimi.Clear
    sonSatirA = wsBirimKdv.Cells(wsBirimKdv.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To sonSatirA ' 2. satýrdan baþlýyoruz (Baþlýðý geçtik)
        If wsBirimKdv.Cells(i, "A").Value <> "" Then
            combostokbirimi.AddItem wsBirimKdv.Cells(i, "A").Value
        End If
    Next i
    
    ' --- B) KDV Oraný ComboBox'ýný Doldurma (B Sütunu) ---
    combostokkdv.Clear
    sonSatirB = wsBirimKdv.Cells(wsBirimKdv.Rows.Count, "B").End(xlUp).Row
    
    For i = 2 To sonSatirB ' 2. satýrdan baþlýyoruz
        If wsBirimKdv.Cells(i, "B").Value <> "" Then
            combostokkdv.AddItem wsBirimKdv.Cells(i, "B").Value
        End If
    Next i
End Sub

' 2. SAYFALAR (PAGE) ARASINDA GEÇÝÞ YAPILDIÐINDA LÝSTELERÝ TAZELEYEN KOD
Private Sub MultiPage1_Change()
        If MultiPage1.Value = 0 Then
        IslemTuru = "STOK"
        Grup_Yukle "STOK", combostokgrubu
    Else
        IslemTuru = "CARÝ"
        Grup_Yukle "CARÝ", combocarigrubu
    End If
End Sub

' 3. GRUP SAYFASINDAN VERÝLERÝ SÜZEN ORTAK DÝNAMÝK MAKRO
Sub Grup_Yukle(ByVal TurGirisi As String, ByRef HedefCombo As ComboBox)
    Dim wsGrup As Worksheet
    Dim sonSatir As Long, i As Long, j As Long
    Dim varMi As Boolean
    
    Set wsGrup = ThisWorkbook.Sheets("GRUP")
    HedefCombo.Clear
    
    sonSatir = wsGrup.Cells(wsGrup.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To sonSatir
        ' C sütunundaki veri (STOK veya CARÝ) filtreyle eþleþiyor mu?
        If UCase(Trim(wsGrup.Cells(i, "C").Value)) = UCase(Trim(TurGirisi)) Then
            
            ' Ayný grubun tekrar eklenmesini önleyen benzersiz liste kontrolü
            varMi = False
            For j = 0 To HedefCombo.ListCount - 1
                If HedefCombo.List(j) = wsGrup.Cells(i, "A").Value Then
                    varMi = True
                    Exit For
                End If
            Next j
            
            ' Eðer listede yoksa ComboBox'a ekle
            If Not varMi And wsGrup.Cells(i, "A").Value <> "" Then
                HedefCombo.AddItem wsGrup.Cells(i, "A").Value
            End If
            
        End If
    Next i
End Sub

' ?? 4. STOK GRUBU SEÇÝLÝNCE ALT GRUBUNU DOLDURAN KOD (Page 0)
Private Sub combostokgrubu_Change()
    Dim wsGrup As Worksheet
    Dim sonSatir As Long, i As Long
    
    combostokaltgrubu.Clear
    If combostokgrubu.Value = "" Then Exit Sub
    
    Set wsGrup = ThisWorkbook.Sheets("GRUP")
    sonSatir = wsGrup.Cells(wsGrup.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To sonSatir
        ' A sütunundaki Grup adý uymalý ve C sütununda STOK yazmalý
        If wsGrup.Cells(i, "A").Value = combostokgrubu.Value And _
           UCase(Trim(wsGrup.Cells(i, "C").Value)) = "STOK" Then
           
            If wsGrup.Cells(i, "B").Value <> "" Then
                combostokaltgrubu.AddItem wsGrup.Cells(i, "B").Value
            End If
        End If
    Next i
End Sub

' ?? 5. CARÝ GRUBU SEÇÝLÝNCE ALT GRUBUNU DOLDURAN KOD (Page 1)
Private Sub combocarigrubu_Change()
   Dim wsGrup As Worksheet
    Dim sonSatir As Long, i As Long
    
    ' ?? EÐER BURADA HATA VERÝYORSA: Formdaki alt grup ComboBox adýný kontrol et!
    combocarialtgrubu.Clear
    
    ' ?? EÐER BURADA HATA VERÝYORSA: Formdaki ana grup ComboBox adýný kontrol et!
    If combocarigrubu.Value = "" Then Exit Sub
    
    Set wsGrup = ThisWorkbook.Sheets("GRUP")
    sonSatir = wsGrup.Cells(wsGrup.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To sonSatir
        ' ?? wsGrup.Sheets fazlalýðý temizlendi, doðrudan wsGrup.Cells yapýldý kanka
        If wsGrup.Cells(i, "A").Value = combocarigrubu.Value And _
           UCase(Trim(wsGrup.Cells(i, "C").Value)) = "CARÝ" Then
           
            If wsGrup.Cells(i, "B").Value <> "" Then
                combocarialtgrubu.AddItem wsGrup.Cells(i, "B").Value
            End If
        End If
    Next i
End Sub
