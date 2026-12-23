VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Frm_CariBul 
   Caption         =   "Cari Arama"
   ClientHeight    =   9435
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   23385
   OleObjectBlob   =   "Frm_CariBul.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Frm_CariBul"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub UserForm_Initialize()
    ' Form açýldýðýnda Cari Kartlar sayfasýndaki verileri ListBox'a yükler
    Call CarileriListele("")
End Sub

Private Sub Txt_Arama_Change()
    ' Arama kutusuna her harf yazýldýðýnda listeyi filtreler
    Call CarileriListele(Txt_Arama.Text)
End Sub

' ?? CARÝLERÝ LÝSTELEYEN CANAVAR GÝBÝ YENÝ FONKSÝYON (DÝZÝ TABANLI)
Sub CarileriListele(Kriter As String)
    Dim ws As Worksheet
    Dim sonSatir As Long, x As Long, i As Long
    Dim GeciciDizi() As Variant
    Dim aramaMetni As String, kodMetni As String, bakMetni As String
    
    Set ws = ThisWorkbook.Sheets("Cari Kartlar")
    
    ' ?? TABLO SINIRLARINI YIKIYORUZ: A sütunundaki en son dolu cari satýrýný bul
    sonSatir = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' ListBox Ýlk Ayarlarý
    Lst_Stoklar.Clear
    Lst_Stoklar.ColumnCount = 10
    Lst_Stoklar.ColumnHeads = False
    
    ' Sütun geniþliklerini senin verdiðin ölçülere göre sýfýrlýyoruz kankam
    Lst_Stoklar.ColumnWidths = "70;150;60;100;60;60;90;90;50;200"
    
    ' Eðer baþlýk satýrýndan baþka veri yoksa çýk
    If sonSatir < 2 Then Exit Sub
    
    ' Filtreye uyan kaç cari var düz hücre mantýðýyla sayalým
    Dim Sayac As Long
    Sayac = 0
    
    For x = 2 To sonSatir
        ' Arama yapýlacak sütunlarý güvenli string formatýna çekiyoruz
        kodMetni = UCase(Trim(CStr(ws.Cells(x, 5).Text)))  ' 1. Sütun (Cari Adý veya Kodu)
        aramaMetni = UCase(Trim(CStr(ws.Cells(x, 1).Text))) ' 5. Sütun
        bakMetni = UCase(Trim(CStr(ws.Cells(x, 6).Text)))   ' 6. Sütun
        
        If Kriter = "" Or InStr(1, kodMetni, UCase(Kriter)) > 0 Or _
           InStr(1, aramaMetni, UCase(Kriter)) > 0 Or _
           InStr(1, bakMetni, UCase(Kriter)) > 0 Then
            Sayac = Sayac + 1
        End If
    Next x
    
    ' Eþleþen cari yoksa fonksiyondan çýk
    If Sayac = 0 Then Exit Sub
    
    ' Hafýzada sanal cari tablomuzu açýyoruz (Satýr Sayýsý, 10 Sütun)
    ReDim GeciciDizi(0 To Sayac - 1, 0 To 9)
    
    ' Dizinin içini Excel hücre adreslerine göre hatasýz dolduruyoruz
    i = 0
    For x = 2 To sonSatir
        kodMetni = UCase(Trim(CStr(ws.Cells(x, 1).Text)))
        aramaMetni = UCase(Trim(CStr(ws.Cells(x, 5).Text)))
        bakMetni = UCase(Trim(CStr(ws.Cells(x, 6).Text)))
        
        If Kriter = "" Or InStr(1, kodMetni, UCase(Kriter)) > 0 Or _
           InStr(1, aramaMetni, UCase(Kriter)) > 0 Or _
           InStr(1, bakMetni, UCase(Kriter)) > 0 Then
            
            ' Hücre boþsa veya tuhaf bir veri tipi varsa sað tarafý kesmesin diye zýrh
            On Error Resume Next
            
            ' 0. Sütun: Çift týklama eþleþmesi için sanal çizgisiz saf veri kalýyor
            GeciciDizi(i, 0) = ws.Cells(x, 5).Text
            
            ' Diðer sütunlara o þýk görsel ayýrýcý çizgiyi ekliyoruz
            GeciciDizi(i, 1) = " |  " & ws.Cells(x, 1).Text
            GeciciDizi(i, 2) = " |  " & ws.Cells(x, 4).Text
            GeciciDizi(i, 3) = " |  " & ws.Cells(x, 6).Text
            GeciciDizi(i, 4) = " |  " & ws.Cells(x, 7).Text
            GeciciDizi(i, 5) = " |  " & ws.Cells(x, 8).Text
            GeciciDizi(i, 6) = " |  " & ws.Cells(x, 9).Text
            GeciciDizi(i, 7) = " |  " & ws.Cells(x, 10).Text
            GeciciDizi(i, 8) = " |  " & ws.Cells(x, 14).Text
            GeciciDizi(i, 9) = " |  " & ws.Cells(x, 15).Text
            
            On Error GoTo 0
            i = i + 1
        End If
    Next x
    
    ' ?? Hafýzadaki pürüzsüz tabloyu tek hamlede ListBox'a fýrlatýyoruz!
    Lst_Stoklar.List = GeciciDizi
End Sub

' ?? ÇÝFT TIKLANDIÐINDA FORM VE FATURALARA VERÝ DAÐITAN COKLU MEKANÝZMA
Private Sub Lst_Stoklar_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Lst_Stoklar.ListIndex = -1 Then Exit Sub ' Seçili satýr yoksa çýk
    
    Dim ws As Worksheet, wsFatura As Worksheet
    Dim sonSatir As Long, x As Long
    Dim anaFormAcikMi As Boolean, carihareketacik As Boolean
    
    ' Formlarýn açýklýk durumlarýný güvenle kontrol et
    anaFormAcikMi = False
    carihareketacik = False
    On Error Resume Next
    If UserForm2.Visible = True Then anaFormAcikMi = True
    If CariHareket.Visible = True Then carihareketacik = True
    On Error GoTo 0
    
    Set ws = ThisWorkbook.Sheets("Cari Kartlar")
    Set wsFatura = ThisWorkbook.Sheets("Fatura Modülü")
    sonSatir = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    ' Sayfada eþleþen cariyi bul ve ilgili tüm formlara/hücrelere daðýt
    For x = 2 To sonSatir
        ' Ýlk sütunu saf býraktýðýmýz için buradaki eþleþme milimetrik çalýþacak
        If Lst_Stoklar.Column(0) = ws.Cells(x, 5).Text Then
            
            ' DURUM 1: Eðer UserForm2 (Ana Kayýt Ekraný vb.) açýksa kutularý doldur
            If anaFormAcikMi Then
                UserForm2.carikodutext.Text = ws.Cells(x, 5).Text
                UserForm2.cariaditext.Text = ws.Cells(x, 1).Text
                UserForm2.cariunvanitext.Text = ws.Cells(x, 6).Text
                UserForm2.tckimliknotext.Text = ws.Cells(x, 7).Text
                UserForm2.verginotext.Text = ws.Cells(x, 8).Text
                UserForm2.combocarigrubu.Text = ws.Cells(x, 9).Text
                UserForm2.combocarialtgrubu.Text = ws.Cells(x, 10).Text
                UserForm2.cariozelkodu1text.Text = ws.Cells(x, 11).Text
                UserForm2.cariozelkodu2text.Text = ws.Cells(x, 12).Text
                UserForm2.cariozelkodu3text.Text = ws.Cells(x, 13).Text
                UserForm2.caritelefontext.Text = ws.Cells(x, 14).Text
                UserForm2.cariadresitext.Text = ws.Cells(x, 15).Text
                UserForm2.carimailtext.Text = ws.Cells(x, 16).Text
                UserForm2.textili.Text = ws.Cells(x, 17).Text
                UserForm2.textilcesi.Text = ws.Cells(x, 18).Text
                UserForm2.Label24.Caption = ws.Cells(x, 4).Text
                
            ' DURUM 2: UserForm2 kapalýysa, Fatura Modülü sayfasýna verileri yazdýr
            Else
                wsFatura.Range("B2").Value = ws.Cells(x, 5).Text   ' Cari Kodu
                wsFatura.Range("B3").Value = ws.Cells(x, 1).Text   ' Cari Adý-Soyadý
                wsFatura.Range("B4").Value = ws.Cells(x, 6).Text   ' Cari Ünvaný
                wsFatura.Range("B5").Value = ws.Cells(x, 7).Text   ' TC Kimlik No
                wsFatura.Range("B6").Value = ws.Cells(x, 8).Text   ' Vergi No
                wsFatura.Range("B7").Value = ws.Cells(x, 15).Text  ' Adresi
                wsFatura.Range("B11").Value = ws.Cells(x, 16).Text ' Maili
            End If
            
            ' DURUM 3: Eðer arkada ek olarak CariHareket formu da açýksa onun labellarýný besle
            If carihareketacik Then
                CariHareket.Label6.Caption = ws.Cells(x, 5).Text
                CariHareket.Label7.Caption = ws.Cells(x, 1).Text
                CariHareket.Label8.Caption = ws.Cells(x, 7).Text
                CariHareket.Label9.Caption = ws.Cells(x, 8).Text
                CariHareket.Label67.Caption = ws.Cells(x, 4).Text
            End If
            
            Exit For ' Cari bulundu ve iþlendi, döngüyü bitir
        End If
    Next x
    
    ' Ýþlem tamamlanýnca arama formunu kapat
    Unload Me
End Sub

