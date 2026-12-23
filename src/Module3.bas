Attribute VB_Name = "Module3"

Function YeniNumaraVer(ModulAdi As String) As String
    Dim wsParam As Worksheet
    Dim x As Long, sonNumara As Long
    Dim onEk As String, tamKod As String
    
    Set wsParam = ThisWorkbook.Sheets("PARAMETRELER")
    
    ' Parametreler sayfasýndaki tabloyu tarýyoruz
    For x = 2 To 10 ' Maks 10 satýr parametre olduðunu varsaydýk
        If wsParam.Cells(x, 1).Value = ModulAdi Then
            
            ' 1. Mevcut ön eki ve sayacý alýyoruz
            onEk = wsParam.Cells(x, 2).Value
            sonNumara = wsParam.Cells(x, 3).Value
            
            ' 2. Sayacý 1 artýrýyoruz
            sonNumara = sonNumara + 1
            
            ' 3. Yeni sayacý tabloya geri kaydediyoruz (Güncelleniyor)
            wsParam.Cells(x, 3).Value = sonNumara
            
            ' 4. Numarayý formatlýyoruz (Örn: FAT001001 yapmak için Format fonksiyonu)
            ' "000000" ifadesi sayýnýn soluna sýfýr doldurur.
            tamKod = onEk & Format(sonNumara, "000000")
            
            ' Fonksiyonun çýktýsý olarak bu kodu fýrlatýyoruz
            YeniNumaraVer = tamKod
            Exit Function
        End If
    Next x
End Function

