VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Sayfa1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Worksheet_Change(ByVal Target As Range)
    ' 14. satýrdan aþaðýsýný ve tek bir hücreyi kontrol ediyoruz (F11 ve F12 hücreleri hariç)
    If Target.Row < 14 And Target.Address <> "$F$11" And Target.Address <> "$F$12" Then Exit Sub
    If Target.Cells.Count > 1 Then Exit Sub
    
    Dim Satir As Long
    Satir = Target.Row
    
    Dim wsStok As Worksheet
    Dim rBul As Range
    Dim genelKdvTipi As String, satýrKdvTipi As String
    
    ' Excel'in kendi kendini tetiklemesini (sonsuz döngüyü) engelleme kalkaný
    On Error GoTo HataCoz
    Application.EnableEvents = False
    
    Set wsStok = ThisWorkbook.Sheets("Stok Kartlarý")
    
    ' F12 hüviresinden Genel KDV Tipini alýyoruz (Varsayýlan: HARÝÇ)
    genelKdvTipi = UCase(Trim(CStr(Range("F12").Value)))
    If genelKdvTipi <> "DAHÝL" And genelKdvTipi <> "HARÝÇ" Then genelKdvTipi = "HARÝÇ"
    
    ' =========================================================================
    ' ?? TOPLU DEÐÝÞÝM: GENEL KDV TÝPÝ (F12) VEYA GENEL KDV ORANI (F11) DEÐÝÞTÝÐÝNDE
    ' =========================================================================
    If Target.Address = "$F$12" Or Target.Address = "$F$11" Then
        Dim sonSatir As Long, s As Long
        sonSatir = Cells(Rows.Count, "A").End(xlUp).Row
        If sonSatir >= 14 Then
            For s = 14 To sonSatir
                If Cells(s, "A").Value <> "" Then
                    Satir = s
                    ' Eðer Genel KDV Tipi (F12) deðiþtiyse, tüm satýrlarýn L sütununu güncelle
                    If Target.Address = "$F$12" Then Range("L" & Satir).Value = genelKdvTipi
                    
                    ' Eðer Genel KDV Oraný (F11) deðiþtiyse ve satýrýn KDV'si boþsa veya toplu ezilmek isteniyorsa
                    If Target.Address = "$F$11" Then Range("G" & Satir).Value = Range("F11").Value
                    
                    GoTo HesaplaSatir
GeriDon:
                End If
            Next s
        End If
        GoTo HataCoz
    End If
    
    ' =========================================================================
    ' ?? BARKOD GÝRÝLDÝÐÝNDE (A SÜTUNU)
    ' =========================================================================
    If Target.Column = 1 Then
        If Target.Value = "" Then
            ' Barkod silindiyse o satýrý tamamen temizle
            Range("B" & Satir & ":I" & Satir).ClearContents
            Range("K" & Satir & ":L" & Satir).ClearContents
        Else
            ' Stok Kartlarý sayfasýnda Barkodu arýyoruz
            Set rBul = wsStok.Columns("A").Find(Target.Value, LookIn:=xlValues, LookAt:=xlWhole)
            
            If Not rBul Is Nothing Then
                Range("B" & Satir).Value = rBul.Offset(0, 1).Value  ' Ürün Adý
                Range("K" & Satir).Value = rBul.Offset(0, 5).Value  ' STOK KODU
                Range("E" & Satir).Value = rBul.Offset(0, 7).Value  ' SATIÞ FÝYATI
                Range("D" & Satir).Value = rBul.Offset(0, 13).Value ' BÝRÝMÝ
                Range("G" & Satir).Value = rBul.Offset(0, 14).Value ' KDV ORANI (Öncelikli olarak stoktan geliyor)
                
                ' Barkod ilk basýldýðýnda satýrýn L sütununa varsayýlan olarak F12'deki deðeri getiriyoruz
                Range("L" & Satir).Value = genelKdvTipi
                
                ' Miktar boþsa otomatik 1 yap ki matematik baþlasýn
                If Range("C" & Satir).Value = "" Then Range("C" & Satir).Value = 1
                
                GoTo HesaplaSatir
            Else
                MsgBox "Bu barkod stok kartlarýnda bulunamadý kanka!", vbExclamation, "Stok Bulunamadý"
            End If
        End If
    End If
    
    ' =========================================================================
    ' ?? SATIR ÝÇÝ HESAPLAMA DÝNAMÝÐÝ (C, E, G VEYA L SÜTUNLARI DEÐÝÞTÝÐÝNDE)
    ' =========================================================================
    If Target.Column = 3 Or Target.Column = 5 Or Target.Column = 7 Or Target.Column = 12 Then
HesaplaSatir:
        Dim miktar As Double, birimFiyat As Double, kdvOrani As Double
        Dim brütToplam As Double, kdvTutari As Double, genelToplam As Double, araToplam As Double
        
        miktar = SafeVal(Range("C" & Satir).Value)
        birimFiyat = SafeVal(Range("E" & Satir).Value)
        
        ' 1. Öncelik: Satýrýn kendi KDV oraný (Stoktan gelen veya elle yazýlan G sütunu)
        ' 2. Öncelik: Eðer satýrdaki KDV boþsa Genel KDV oraný (F11)
        If SafeVal(Range("G" & Satir).Value) > 0 Then
            kdvOrani = SafeVal(Range("G" & Satir).Value)
        Else
            kdvOrani = SafeVal(Range("F11").Value)
            ' Eðer F11'den beslendiyse hücreye görsel olarak da yazalým boþ kalmasýn
            If kdvOrani > 0 Then Range("G" & Satir).Value = kdvOrani
        End If
        
        If kdvOrani >= 1 Then kdvOrani = kdvOrani / 100
        brütToplam = miktar * birimFiyat
        
        ' Bu satýrýn KDV tipini L sütunundan oku (Eðer satýrdaki boþ kalmýþsa F12'deki genel tipe bak)
        satýrKdvTipi = UCase(Trim(CStr(Range("L" & Satir).Value)))
        If satýrKdvTipi <> "DAHÝL" And satýrKdvTipi <> "HARÝÇ" Then satýrKdvTipi = genelKdvTipi
        
        If miktar > 0 And birimFiyat > 0 Then
            If satýrKdvTipi = "HARÝÇ" Then
                ' --- SATIR BAZLI KDV HARÝÇ MATEMATÝÐÝ ---
                araToplam = brütToplam
                kdvTutari = araToplam * kdvOrani
                genelToplam = araToplam + kdvTutari
            Else
                ' --- SATIR BAZLI KDV DAHÝL MATEMATÝÐÝ ---
                genelToplam = brütToplam
                araToplam = genelToplam / (1 + kdvOrani)
                kdvTutari = genelToplam - araToplam
            End If
            
            ' Sonuçlarý basýyoruz
            Range("F" & Satir).Value = Round(araToplam, 2)
            Range("H" & Satir).Value = Round(kdvTutari, 2)
            Range("I" & Satir).Value = Round(genelToplam, 2)
        End If
        
        ' Eðer üstteki F11/F12 toplu döngüsünden buraya yönlendirildiysek bir sonraki satýra dön
        If Target.Address = "$F$12" Or Target.Address = "$F$11" Then GoTo GeriDon
    End If
    
    ' =========================================================================
    ' ?? GENEL TOPLAMA ELLE MÜDAHALE EDÝLDÝÐÝNDE (I SÜTUNU)
    ' =========================================================================
    If Target.Column = 9 Then
        Dim gToplam As Double, kdvOran As Double, yAraToplam As Double, yBirimFiyat As Double
        Dim adet As Double
        
        gToplam = SafeVal(Target.Value)
        adet = SafeVal(Range("C" & Satir).Value)
        
        If SafeVal(Range("G" & Satir).Value) > 0 Then
            kdvOran = SafeVal(Range("G" & Satir).Value)
        Else
            kdvOran = SafeVal(Range("F11").Value)
        End If
        
        If kdvOran >= 1 Then kdvOran = kdvOran / 100
        If adet = 0 Then adet = 1
        
        satýrKdvTipi = UCase(Trim(CStr(Range("L" & Satir).Value)))
        If satýrKdvTipi <> "DAHÝL" And satýrKdvTipi <> "HARÝÇ" Then satýrKdvTipi = genelKdvTipi
        
        If gToplam > 0 Then
            yAraToplam = gToplam / (1 + kdvOran)
            
            Range("F" & Satir).Value = Round(yAraToplam, 2)
            Range("H" & Satir).Value = Round(gToplam - yAraToplam, 2)
            
            ' Seçili tipe göre birim fiyatý tersten doðru ayýkla
            If satýrKdvTipi = "HARÝÇ" Then
                yBirimFiyat = yAraToplam / adet
            Else
                yBirimFiyat = gToplam / adet
            End If
            
            Range("E" & Satir).Value = Round(yBirimFiyat, 4)
        End If
    End If

HataCoz:
    Application.EnableEvents = True
End Sub

Function SafeVal(ByVal HucDeger As Variant) As Double
    If IsError(HucDeger) Then
        SafeVal = 0
    ElseIf IsNumeric(HucDeger) Then
        SafeVal = CDbl(HucDeger)
    Else
        SafeVal = 0
    End If
End Function
