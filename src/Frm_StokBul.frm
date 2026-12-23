VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Frm_StokBul 
   Caption         =   "Stok Arama"
   ClientHeight    =   8700
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   22890
   OleObjectBlob   =   "Frm_StokBul.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Frm_StokBul"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






Private Sub UserForm_Initialize()
    ' Form açýldýðýnda Stok Kartlarý tablosundaki verileri ListBox'a yükler
    Call StoklariListele("")
End Sub

Private Sub Txt_Arama_Change()
    ' Arama kutusuna her harf yazýldýðýnda listeyi filtreler
    Call StoklariListele(Txt_Arama.Text)
End Sub

' Stoklarý listeleyen ve filtreleyen ana yardýmcý fonksiyon
Sub StoklariListele(Kriter As String)
    Dim ws As Worksheet
    Dim sonSatir As Long, x As Long, i As Long
    Dim GeciciDizi() As Variant
    Dim barkodYazi As String, urunAdiYazi As String
    
    Set ws = ThisWorkbook.Sheets("Stok Kartlarý")
    
    ' ?? TABLO SINIRLARINI YIKIYORUZ: A sütunundaki en son dolu satýrý buluyoruz
    sonSatir = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' ListBox ayarlarý
    Lst_Stoklar.Clear
    Lst_Stoklar.ColumnCount = 10
    Lst_Stoklar.ColumnHeads = False
    Lst_Stoklar.ColumnWidths = "70;150;50;60;80;80;90;90;50;50"
    
    ' Eðer baþlýk satýrýndan baþka veri yoksa çýk
    If sonSatir < 2 Then Exit Sub
    
    ' Filtreye uyan kaç satýr var düz hücre mantýðýyla sayalým
    Dim Sayac As Long
    Sayac = 0
    
    ' 2. satýrdan (yani verilerin baþladýðý yerden) son satýra kadar dönüyoruz
    For x = 2 To sonSatir
        barkodYazi = UCase(Trim(CStr(ws.Cells(x, 1).Text)))
        urunAdiYazi = UCase(Trim(CStr(ws.Cells(x, 2).Text)))
        
        If Kriter = "" Or InStr(1, barkodYazi, UCase(Kriter)) > 0 Or _
           InStr(1, urunAdiYazi, UCase(Kriter)) > 0 Then
            Sayac = Sayac + 1
        End If
    Next x
    
    ' Eþleþen ürün yoksa çýk
    If Sayac = 0 Then Exit Sub
    
    ' Hafýzada diziyi aç
    ReDim GeciciDizi(0 To Sayac - 1, 0 To 9)
    
    ' Diziyi düz hücre (ws.Cells) mantýðýyla dolduruyoruz
    i = 0
    For x = 2 To sonSatir
        barkodYazi = UCase(Trim(CStr(ws.Cells(x, 1).Text)))
        urunAdiYazi = UCase(Trim(CStr(ws.Cells(x, 2).Text)))
        
        If Kriter = "" Or InStr(1, barkodYazi, UCase(Kriter)) > 0 Or _
           InStr(1, urunAdiYazi, UCase(Kriter)) > 0 Then
            
            ' On Error korumasý altýnda hücreleri direkt adrese göre oku
            On Error Resume Next
            
            ' 0. Sütun: Barkod (A sütunu yani 1. sütun)
            GeciciDizi(i, 0) = ws.Cells(x, 6).Text
            
            ' ?? SÜTUN NUMARALARI TAM OLARAK EXCEL'DEKÝ GERÇEK SÜTUNLARLA EÞLEÞTÝ:
            GeciciDizi(i, 1) = " |  " & ws.Cells(x, 2).Text  ' B Sütunu (Ürün Adý)
            GeciciDizi(i, 2) = " |  " & ws.Cells(x, 5).Text  ' E Sütunu (Kalan Stok)
            GeciciDizi(i, 3) = " |  " & ws.Cells(x, 1).Text  ' F Sütunu (Stok Kodu)
            GeciciDizi(i, 4) = " |  " & ws.Cells(x, 7).Text  ' G Sütunu (Alýþ Fiyatý)
            GeciciDizi(i, 5) = " |  " & ws.Cells(x, 8).Text  ' H Sütunu (Satýþ Fiyatý)
            GeciciDizi(i, 6) = " |  " & ws.Cells(x, 9).Text  ' I Sütunu (Grubu)
            GeciciDizi(i, 7) = " |  " & ws.Cells(x, 10).Text ' J Sütunu (Alt Grubu)
            GeciciDizi(i, 8) = " |  " & ws.Cells(x, 14).Text ' L Sütunu (Birimi)
            GeciciDizi(i, 9) = " |  " & ws.Cells(x, 15).Text ' M Sütunu (KDV Oraný)
            
            On Error GoTo 0
            i = i + 1
        End If
    Next x
    
    ' Verileri ListBox'a tek hamlede bas
    Lst_Stoklar.List = GeciciDizi
End Sub

' ?? ÇÝFT TIKLAMA OLAYI (Veri aktarým mekanizmasý aynen korundu, hata riskleri önlendi)
Private Sub Lst_Stoklar_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Lst_Stoklar.ListIndex = -1 Then Exit Sub
    
    Dim ws As Worksheet
    Dim sonSatir As Long, x As Long
    Dim anaFormAcikMi As Boolean
    
    anaFormAcikMi = False
    On Error Resume Next
    If UserForm2.Visible = True Then anaFormAcikMi = True
    On Error GoTo 0
    
    Set ws = ThisWorkbook.Sheets("Stok Kartlarý")
    sonSatir = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    For x = 2 To sonSatir
        ' ListBox'taki seçili barkod ile Excel sayfasýndaki Barkodu (A sütunu) eþleþtiriyoruz
        If Lst_Stoklar.Column(0) = ws.Cells(x, 6).Text Then
            If anaFormAcikMi Then
                UserForm2.textstokkodu.Text = ws.Cells(x, 6).Text
                UserForm2.textstokadi.Text = ws.Cells(x, 2).Text
                UserForm2.textbarkodu.Text = ws.Cells(x, 1).Text
                UserForm2.textalisfiyati.Text = ws.Cells(x, 7).Text
                UserForm2.textsatisfiyati.Text = ws.Cells(x, 8).Text
                UserForm2.combostokgrubu.Text = ws.Cells(x, 9).Text
                UserForm2.combostokaltgrubu.Text = ws.Cells(x, 10).Text
                UserForm2.stokozelkodu1text.Text = ws.Cells(x, 11).Text
                UserForm2.stokozelkodu2text.Text = ws.Cells(x, 12).Text
                UserForm2.stokozelkodu3text.Text = ws.Cells(x, 13).Text
                UserForm2.stokadedi.Caption = ws.Cells(x, 5).Text
                UserForm2.combostokbirimi.Text = ws.Cells(x, 14).Text
                UserForm2.combostokkdv.Text = ws.Cells(x, 15).Text
            Else
                StokHareket.Label6.Caption = ws.Cells(x, 6).Text
                StokHareket.Label7.Caption = ws.Cells(x, 2).Text
                StokHareket.Label8.Caption = ws.Cells(x, 14).Text
                StokHareket.Label9.Caption = ws.Cells(x, 1).Text
                StokHareket.Label67.Caption = ws.Cells(x, 5).Text
            End If
            Exit For
        End If
    Next x
    
    Unload Me
End Sub
