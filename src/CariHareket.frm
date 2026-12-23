VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} CariHareket 
   Caption         =   "Cari Hareket Giriþi"
   ClientHeight    =   6645
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13290
   OleObjectBlob   =   "CariHareket.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "CariHareket"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim SayiKutulari As New Collection
Dim TarihKutulari As New Collection
'textbox to update
Dim dateControl As Control

'current date of the calendar
Dim currentDate As Date

'creates the caledar for the month / year
Sub buildCalendar(Optional iYear As Integer, Optional iMonth As Integer)

    Dim startOfMonth As Date: Dim trackingDate As Date
    Dim iStartofMonthDay As Integer: Dim cDay As Control
    
    'if the year or month isn't passed in, then assume current year and month
    If iYear = 0 Or iMonth = 0 Then
        iYear = VBA.Year(Now())
        iMonth = VBA.Month(Now())
    End If
    
    'set the month and year in the calendar
    Me.Controls("lblmonth").Caption = VBA.MonthName(iMonth, True)
    Me.Controls("lblyear").Caption = iYear
    
    'calcuate the start of the month and the start of the calendar (top left day)
    startOfMonth = VBA.DateSerial(iYear, iMonth, 1)
    currentDate = startOfMonth
    iStartofMonthDay = VBA.Weekday(startOfMonth, vbSunday)
    trackingDate = DateAdd("d", -iStartofMonthDay + 1, startOfMonth)
    
    'loop through all the day controls
    For i = 1 To 42
        
        'get and set the day controls
        Set cDay = Me.Controls("day" & i)
        cDay.Caption = VBA.Day(trackingDate)
        cDay.Tag = trackingDate
        
        'make the days not in the current month gray
        If VBA.Month(trackingDate) <> iMonth Then
            cDay.ForeColor = 8421504
        Else
            cDay.ForeColor = 0
        End If
        
        'move to the next day
        trackingDate = VBA.DateAdd("d", 1, trackingDate)
    
    Next i

End Sub

'all the click events call into here with the control id
Sub dayClick(i As Integer)
    dateControl.Text = Me.Controls("day" & i).Tag
    frameDatePicker.Visible = False
End Sub

'move calendar to the previous month
Private Sub btnLastMonth_Click()
    currentDate = DateAdd("m", -1, currentDate)
    buildCalendar VBA.Year(currentDate), VBA.Month(currentDate)
End Sub

'move calendar to the next month
Private Sub btnNextMonth_Click()
    currentDate = DateAdd("m", 1, currentDate)
    buildCalendar VBA.Year(currentDate), VBA.Month(currentDate)
End Sub

'close the form on the ok button
Private Sub btnOK_Click()
    Unload Me
End Sub

Private Sub CommandButton1_Click()
Frm_CariBul.Show
End Sub

Private Sub CommandButton2_Click()
TextBox2.Text = "TAHSÝLAT"
CariHareket.BackColor = &HFFFF80
End Sub

Private Sub CommandButton3_Click()
TextBox2.Text = "TEDÝYE"
CariHareket.BackColor = &HC0E0FF
End Sub

Private Sub CommandButton4_Click()
Dim ws As Worksheet
    Dim yeniSatir As ListRow
    Dim ctrl As Control
    If belgenotext.Text = "" Then
    belgenotext.Text = YeniNumaraVer("Cari Hareket")
    End If
    
    
    
    If Label6.Caption = "" Then
    MsgBox "Cari Eklemeyi Unutmayýnýz !", vbInformation
    Exit Sub
    End If
    If TextBox2.Text = "" Then
    MsgBox "TAHSÝLAT YA DA TEDÝYE SEÇÝNÝZ !", vbInformation
    Exit Sub
    End If
    
    Set ws = ThisWorkbook.Sheets("Cari Hareketler")
    Set yeniSatir = ws.ListObjects("CariHareket").ListRows.Add
    
    yeniSatir.Range(1) = TextBox1.Text       ' A Sütunu (Tarih)
    yeniSatir.Range(2) = Label7.Caption   ' B Sütunu (Ürün Kodu)
    yeniSatir.Range(5) = TextBox4.Text      ' C Sütunu (Miktar)
    yeniSatir.Range(6) = "Cari Hareket"
    yeniSatir.Range(7) = ComboBox1.Text
    yeniSatir.Range(8) = belgenotext.Text
    yeniSatir.Range(9) = Label6.Caption
    
    If TextBox2.Text = "TEDÝYE" Then
    yeniSatir.Range(3) = TextBox3.Text
    End If
    If TextBox2.Text = "TAHSÝLAT" Then
    yeniSatir.Range(4) = TextBox3.Text
    End If
    
    
    
    For Each ctrl In Me.Controls
        ' Kontrol bir TextBox ise içini temizler
        If TypeName(ctrl) = "TextBox" Or _
            TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
    TextBox1.Text = Format(Date, "dd.mm.yyyy")
    
    MsgBox "Kayýt baþarýyla eklendi!", vbInformation
End Sub

'date button for textbox 1
Private Sub dateButton1_Click()
    toggleDatePicker TextBox1
End Sub

'date button for textbox 2
Private Sub dateButton2_Click()
    toggleDatePicker TextBox2
End Sub

'shows / hides date picker
Private Sub toggleDatePicker(oControl As Control)
    
    'check if its visible
    If frameDatePicker.Visible Then
        
        'already there, so toggle it off
        frameDatePicker.Visible = False
        
    Else
        
        'check if there is already a date in the text box
        If VBA.IsDate(oControl.Text) Then
        
            'load the calendar with that date
            buildCalendar VBA.Year(oControl.Text), VBA.Month(oControl.Text)
            
        Else
            
            'no date
            buildCalendar
            
        End If
        
        'set the global control so when the calendar gets clicked
        'we know what textbox to update
        Set dateControl = oControl
        
        'set the position of the calendar
        frameDatePicker.Top = dateControl.Top
        
        'show the calendar
        frameDatePicker.Visible = True
        
    End If
End Sub

'click events for the days
Private Sub day1_Click(): dayClick (1): End Sub
Private Sub day2_Click(): dayClick (2): End Sub
Private Sub day3_Click(): dayClick (3): End Sub
Private Sub day4_Click(): dayClick (4): End Sub
Private Sub day5_Click(): dayClick (5): End Sub
Private Sub day6_Click(): dayClick (6): End Sub
Private Sub day7_Click(): dayClick (7): End Sub
Private Sub day8_Click(): dayClick (8): End Sub
Private Sub day9_Click(): dayClick (9): End Sub
Private Sub day10_Click(): dayClick (10): End Sub
Private Sub day11_Click(): dayClick (11): End Sub
Private Sub day12_Click(): dayClick (12): End Sub
Private Sub day13_Click(): dayClick (13): End Sub
Private Sub day14_Click(): dayClick (14): End Sub
Private Sub day15_Click(): dayClick (15): End Sub
Private Sub day16_Click(): dayClick (16): End Sub
Private Sub day17_Click(): dayClick (17): End Sub
Private Sub day18_Click(): dayClick (18): End Sub
Private Sub day19_Click(): dayClick (19): End Sub
Private Sub day20_Click(): dayClick (20): End Sub
Private Sub day21_Click(): dayClick (21): End Sub
Private Sub day22_Click(): dayClick (22): End Sub
Private Sub day23_Click(): dayClick (23): End Sub
Private Sub day24_Click(): dayClick (24): End Sub
Private Sub day25_Click(): dayClick (25): End Sub
Private Sub day26_Click(): dayClick (26): End Sub
Private Sub day27_Click(): dayClick (27): End Sub
Private Sub day28_Click(): dayClick (28): End Sub
Private Sub day29_Click(): dayClick (29): End Sub
Private Sub day30_Click(): dayClick (30): End Sub
Private Sub day31_Click(): dayClick (31): End Sub
Private Sub day32_Click(): dayClick (32): End Sub
Private Sub day33_Click(): dayClick (33): End Sub
Private Sub day34_Click(): dayClick (34): End Sub
Private Sub day35_Click(): dayClick (35): End Sub
Private Sub day36_Click(): dayClick (36): End Sub
Private Sub day37_Click(): dayClick (37): End Sub
Private Sub day38_Click(): dayClick (38): End Sub
Private Sub day39_Click(): dayClick (39): End Sub
Private Sub day40_Click(): dayClick (40): End Sub
Private Sub day41_Click(): dayClick (41): End Sub
Private Sub day42_Click(): dayClick (42): End Sub

Private Sub Label7_Click()

End Sub

'init the date picker


Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()
Dim obje As clsGirdiKontrol
    
    ' ==========================================================
    ' ?? SADECE SAYI GÝRÝLECEK TEXTBOX'LARI BURAYA ELÝNLE YAZ:
    ' ==========================================================
    
    ' Örneðin TextBox1 miktar kutun olsun:
    Set obje = New clsGirdiKontrol
    Set obje.SayiTextBox = Me.TextBox3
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
    Set obje = New clsGirdiKontrol
    Set obje.TarihTextBox = Me.TextBox1
    TarihKutulari.Add obje
    
    ' Baþka tarih kutun varsa yine altýna ekle kankam:
    ' Set obje = New clsGirdiKontrol
    ' Set obje.TarihTextBox = Me.TextBox4
    ' TarihKutulari.Add obje


buildCalendar
TextBox1.Text = Format(Date, "dd.mm.yyyy")
End Sub


Private Sub CommandButton_CariSil_Click()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim belgeNo As String
    Dim onay As VbMsgBoxResult
    Dim silinenAdet As Long
    
    ' 1. Adým: Belge No kontrolü
    belgeNo = Trim(belgenotext.Text)
    If belgeNo = "" Then
        MsgBox "Lütfen silmek istediðiniz kayda ait Belge Numarasýný giriniz!", vbExclamation, "Belge No Eksik"
        Exit Sub
    End If
    
    ' 2. Adým: Tablo tanýmlamalarý (Cari Hareketler sayfasý ve tablosu)
    Set ws = ThisWorkbook.Sheets("Cari Hareketler")
    Set tbl = ws.ListObjects("CariHareket")
    
    ' Kullanýcýdan net bir onay alýyoruz
    onay = MsgBox(belgeNo & " numaralý belgeye ait TÜM cari hareketler silinecektir. Onaylýyor musunuz?", vbYesNo + vbQuestion, "Cari Kayýt Silme Onayý")
    
    If onay = vbYes Then
        silinenAdet = 0
        
        ' 3. Adým: Tablo satýrlarýný EN ALTTAN EN ÜSTE doðru tarýyoruz ??
        ' Belge numarasý senin kodunda 8. sütuna yazýlýyor.
        For i = tbl.ListRows.Count To 1 Step -1
            If Trim(tbl.ListRows(i).Range(8).Text) = belgeNo Then
                tbl.ListRows(i).Delete
                silinenAdet = silinenAdet + 1
            End If
        Next i
        
        ' 4. Adým: Ýþlem Sonucu
        If silinenAdet > 0 Then
            MsgBox belgeNo & " numaralý belgeye ait toplam " & silinenAdet & " adet cari hareket baþarýyla silindi!", vbInformation, "Ýþlem Baþarýlý"
            ' Formdaki kutularý temizler
            Call FormuTemizle
        Else
            MsgBox "Aranan Belge Numarasýna ait herhangi bir cari hareket bulunamadý!", vbCritical, "Kayýt Yok"
        End If
    End If
End Sub

Private Sub CommandButton_CariDuzenle_Click()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim tblRow As ListRow
    Dim bulunanSatir As ListRow
    Dim belgeNo As String
    
    ' 1. Adým: Güvenlik Kontrolleri
    belgeNo = Trim(belgenotext.Text)
    If belgeNo = "" Then
        MsgBox "Düzenleme yapabilmek için geçerli bir Belge Numarasý olmalýdýr!", vbExclamation, "Belge No Eksik"
        Exit Sub
    End If
    
    If Label6.Caption = "" Then
        MsgBox "Cari Eklemeyi Unutmayýnýz !", vbInformation
        Exit Sub
    End If
    
    If TextBox2.Text = "" Then
        MsgBox "TAHSÝLAT YA DA TEDÝYE SEÇÝNÝZ !", vbInformation
        Exit Sub
    End If
    
    ' 2. Adým: Tablo tanýmlamalarý
    Set ws = ThisWorkbook.Sheets("Cari Hareketler")
    Set tbl = ws.ListObjects("CariHareket")
    
    ' 3. Adým: Tabloda ilgili satýrý 8. Sütundaki Belge No ile eþleþtir ??
    For Each tblRow In tbl.ListRows
        If Trim(tblRow.Range(8).Text) = belgeNo Then
            Set bulunanSatir = tblRow
            Exit For ' Düzenlemede ilk bulduðunu güncellesin (Eðer tek satýrlý bir yapýysa)
        End If
    Next tblRow
    
    ' 4. Adým: Satýr bulunduysa senin cari þemana göre verileri güncelle
    If Not bulunanSatir Is Nothing Then
        
        bulunanSatir.Range(1) = TextBox1.Text        ' A Sütunu (Tarih)
        bulunanSatir.Range(2) = Label7.Caption       ' B Sütunu
        bulunanSatir.Range(5) = TextBox4.Text        ' E Sütunu
        bulunanSatir.Range(6) = "Cari Hareket"       ' F Sütunu
        bulunanSatir.Range(7) = ComboBox1.Text       ' G Sütunu
        bulunanSatir.Range(8) = belgenotext.Text     ' H Sütunu (Belge No)
        bulunanSatir.Range(9) = Label6.Caption       ' I Sütunu
        
        ' ?? Ýþlem Türüne Göre Tediye/Tahsilat Hücrelerini Güncelleme ve Sýfýrlama
        If TextBox2.Text = "TEDÝYE" Then
            bulunanSatir.Range(3) = TextBox3.Text    ' C Sütunu (Tediye)
            bulunanSatir.Range(4) = ""               ' D Sütununu temizle ki çakýþmasýn
        ElseIf TextBox2.Text = "TAHSÝLAT" Then
            bulunanSatir.Range(4) = TextBox3.Text    ' D Sütunu (Tahsilat)
            bulunanSatir.Range(3) = ""               ' C Sütununu temizle ki çakýþmasýn
        End If
        
        MsgBox "Cari hareket baþarýyla güncellendi!", vbInformation, "Güncelleme Tamamlandý"
        
        ' Temizlik
        Call FormuTemizle
    Else
        MsgBox "Düzenlenmek istenen belge numarasýna ait orijinal satýr tabloda bulunamadý!", vbCritical, "Hata"
    End If
End Sub

Sub FormuTemizle()
    Dim ctrl As Control
    For Each ctrl In Me.Controls
        If TypeName(ctrl) = "TextBox" Or TypeName(ctrl) = "ComboBox" Then
            ctrl.Text = ""
        End If
    Next ctrl
    TextBox1.Text = Format(Date, "dd.mm.yyyy")
End Sub
