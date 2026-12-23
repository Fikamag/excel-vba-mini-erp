Attribute VB_Name = "Module4"
Sub Secim_Satis_Faturasi()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Fatura Modülü")
    
    ' Ekran yenilemeyi geçici olarak kapatýyoruz ki renk geçiþi pürüzsüz olsun
    Application.ScreenUpdating = False
    
    ' 1. Fatura Türünü Yazdýrýyoruz (Örn: F2 Hücresine)
    ws.Range("A1").Value = "SATIÞ FATURASI"
    
    ' 2. Satýþ Faturasý için Renk Tanýmlamalarý (Tatlý bir Mavi/Açýk Deniz Tonu)
    ' Baþlýk Þeridinin (A1:K1 arasý veya senin ana þeridinin) rengini deðiþtiriyoruz
    With ws.Cells.Interior
        .Pattern = xlSolid
        .Color = RGB(185, 205, 229) ' Þýk bir kurumsal mavi
    End With
    
    ' Fatura Türü hücre arka planýný da maviye uyduralým
    ws.Range("A1").Interior.Color = RGB(214, 234, 248) ' Açýk mavi dolgu
    ws.Range("A1").Font.Color = RGB(41, 128, 185) ' Koyu mavi yazý
    ws.Range("A1").Font.Bold = True
    
    Application.ScreenUpdating = True
    MsgBox "Satýþ Faturasý Moduna Geçildi!", vbInformation, "Sistem Bilgisi"
End Sub

Sub Secim_Alis_Faturasi()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Fatura Modülü")
    
    Application.ScreenUpdating = False
    
    ' 1. Fatura Türünü Yazdýrýyoruz
    ws.Range("A1").Value = "ALIÞ FATURASI"
    
    ' 2. Alýþ Faturasý için Renk Tanýmlamalarý (Þýk ve dikkat çeken bir Turuncu)
    With ws.Cells.Interior
        .Pattern = xlSolid
        .Color = RGB(230, 185, 184) ' Canlý kurumsal bir turuncu
    End With
    
    ' Fatura Türü hücre arka planýný da turuncuya uyduralým
    ws.Range("A1").Interior.Color = RGB(250, 229, 211) ' Açýk turuncu dolgu
    ws.Range("A1").Font.Color = RGB(211, 84, 0) ' Koyu turuncu yazý
    ws.Range("A1").Font.Bold = True
    
    Application.ScreenUpdating = True
    MsgBox "Alýþ Faturasý Moduna Geçildi!", vbInformation, "Sistem Bilgisi"
End Sub



Sub Faturayi_Kaydet()
    Dim wsFat As Worksheet, wsFah As Worksheet, wsParam As Worksheet, wsCar As Worksheet
    Dim wsRap As Worksheet, wsHar As Worksheet
    Dim sonSatirHar As Long, sonSatirFah As Long, sonSatirRap As Long, sonSatirCar As Long
    Dim i As Long, kayitSayac As Long
    Dim toplamMiktar As Double, faturaGenelToplam As Double
    Dim fatNo As String, fatTarihi As Variant, cariKodu As String, cariAdi As String
    Dim aciklama As String, odemeSekli As String, odendiBilgisi As String
    Dim cariUnvani As String, tcKimlikNo As String, vergiNo As String, adresi As String, maili As String
    Dim fatTuru As String, harTur As String, carBorc As Double, carAlacak As Double
    Dim seriNo As String, siraNo As Long
    Dim paramSatir As Long, rParam As Long
    
    ' ==========================================================
    ' ?? EXCEL KORUMA VE HIZLANDIRMA KALKANI
    ' ==========================================================
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    ' Sayfa Tanýmlamalarý
    Set wsFat = ThisWorkbook.Sheets("Fatura Modülü")
    Set wsHar = ThisWorkbook.Sheets("Stok Hareketleri")
    Set wsCar = ThisWorkbook.Sheets("Cari Hareketler")
    Set wsRap = ThisWorkbook.Sheets("Fatura Rapor")
    Set wsFah = ThisWorkbook.Sheets("Fatura Hareket")
    
    On Error Resume Next
    Set wsParam = ThisWorkbook.Sheets("PARAMETRELER")
    On Error GoTo HataKolu
    
    ' ==========================================================
    ' ?? 1. TÜM BAÞLIK VE CARÝ BÝLGÝLERÝNÝN ALINMASI
    ' ==========================================================
    cariKodu = SafeStr(wsFat.Range("B2").Value)
    cariAdi = SafeStr(wsFat.Range("B3").Value)
    cariUnvani = SafeStr(wsFat.Range("B4").Value)
    tcKimlikNo = SafeStr(wsFat.Range("B5").Value)
    vergiNo = SafeStr(wsFat.Range("B6").Value)
    adresi = SafeStr(wsFat.Range("B7").Value)
    maili = SafeStr(wsFat.Range("B11").Value) ' Ýstediðin Mail Hücresi
    
    fatNo = SafeStr(wsFat.Range("F2").Value)
    
    ' ?? Dinamik Fatura Türü Tespiti
   Dim baslikMetni As String
    baslikMetni = UCase(wsFat.Range("A1").Value)
    
    If InStr(1, baslikMetni, "ALIÞ") > 0 Then
        fatTuru = "ALIÞ"
        harTur = "GÝRÝÞ"
    ElseIf InStr(1, baslikMetni, "SATIÞ") > 0 Then
        fatTuru = "SATIÞ"
        harTur = "ÇIKIÞ"
    Else
        ' Eðer sayfada baþlýk metni bir þekilde silindiyse, Rapor sayfasýnda bu fatura no daha önce ne olarak kaydedildiyse onu bulur
        Dim rBul As Long
        fatTuru = "SATIÞ" ' En kötü ihtimal varsayýlan
        harTur = "ÇIKIÞ"
        For rBul = 2 To wsRap.Cells(wsRap.Rows.Count, "A").End(xlUp).Row
            If Trim(CStr(wsRap.Cells(rBul, "A").Value)) = Trim(fatNo) Then
                fatTuru = SafeStr(wsRap.Cells(rBul, "I").Value) ' Kayýtlý türü geri alýyoruz (ALIÞ/SATIÞ)
                If fatTuru = "ALIÞ" Then harTur = "GÝRÝÞ" Else harTur = "ÇIKIÞ"
                Exit For
            End If
        Next rBul
    End If
    
    ' ??? Sayaç Tablosuna Göre Fatura No Üretme ve Baþýna 0 Koyma Düzeni
    If fatNo = "" Then
        If Not wsParam Is Nothing Then
            paramSatir = 0
            For rParam = 2 To 10
                If InStr(1, UCase(wsParam.Cells(rParam, "A").Value), fatTuru) > 0 Then
                    paramSatir = rParam
                    Exit For
                End If
            Next rParam
            
            If paramSatir > 0 Then
                If IsNumeric(wsParam.Cells(paramSatir, "C").Value) Then
                    siraNo = CLng(wsParam.Cells(paramSatir, "C").Value)
                    seriNo = SafeStr(wsParam.Cells(paramSatir, "B").Value)
                    
                    ' Sira nosunu toplamda 6 hane olacak þekilde sýfýrlarla tamamlar (Örn: SF000001)
                    fatNo = seriNo & Format(siraNo, "000000")
                    wsFat.Range("F2").Value = fatNo
                Else
                    MsgBox fatTuru & " Faturasý için PARAMETRELER sayfasýndaki sayaç deðeri geçersiz!", vbCritical, "Eksik Bilgi"
                    GoTo SayfayiCoz
                End If
            Else
                MsgBox "PARAMETRELER sayfasýnda '" & fatTuru & " Fatura' satýrý bulunamadý!", vbCritical, "Eksik Konfigürasyon"
                GoTo SayfayiCoz
            End If
        Else
            MsgBox "Fatura numarasý girilmedi ve PARAMETRELER sayfasý bulunamadý!", vbCritical, "Eksik Bilgi"
            GoTo SayfayiCoz
        End If
    End If
    
    If IsDate(wsFat.Range("F3").Value) Then
        fatTarihi = wsFat.Range("F3").Value
    Else
        fatTarihi = Date
    End If
    
    odendiBilgisi = SafeStr(wsFat.Range("F5").Value)
    odemeSekli = SafeStr(wsFat.Range("F6").Value)
    aciklama = SafeStr(wsFat.Range("F7").Value)
    
    ' Veri Doðrulama Kontrolleri
    If cariKodu = "" Then
        MsgBox "Cari seçilmeden fatura kaydedilemez!", vbCritical, "Eksik Bilgi"
        GoTo SayfayiCoz
    End If
    
    If SafeStr(wsFat.Range("A14").Value) = "" And SafeStr(wsFat.Range("K14").Value) = "" Then
        MsgBox "Boþ fatura kaydedilemez! Lütfen stok satýrlarýný doldurun.", vbExclamation, "Eksik Stok Satýrý"
        GoTo SayfayiCoz
    End If
    
    ' Döngü ile Toplam Hesaplamalarý
    i = 14
    toplamMiktar = 0
    faturaGenelToplam = 0
    Do While SafeStr(wsFat.Cells(i, "A").Value) <> "" Or SafeStr(wsFat.Cells(i, "K").Value) <> ""
        toplamMiktar = toplamMiktar + SafeVal(wsFat.Cells(i, "C").Value)
        faturaGenelToplam = faturaGenelToplam + SafeVal(wsFat.Cells(i, "I").Value)
        i = i + 1
    Loop
    
    If faturaGenelToplam <= 0 Or toplamMiktar <= 0 Then
        MsgBox "Miktar veya Genel Toplam sýfýr ya da negatif olamaz!", vbCritical, "Geçersiz Tutar/Miktar"
        GoTo SayfayiCoz
    End If
    
    ' Onay Mekanizmasý
    Dim faturaMevcutMu As Boolean, rRap As Long
    Dim mesajMetni As String, onayBasligi As String, onayKayit As VbMsgBoxResult
    
    faturaMevcutMu = False
    sonSatirRap = wsRap.Cells(wsRap.Rows.Count, "A").End(xlUp).Row
    For rRap = 2 To sonSatirRap
        If SafeStr(wsRap.Cells(rRap, "A").Value) = Trim(fatNo) Then
            faturaMevcutMu = True
            Exit For
        End If
    Next rRap
    
    If faturaMevcutMu Then
        mesajMetni = fatNo & " nolu fatura zaten kayýtlý. DÜZENLEMEK (Üzerine Yazmak) istiyor musunuz?"
        onayBasligi = "Fatura Güncelleme Onayý"
    Else
        mesajMetni = fatNo & " nolu faturayý yeni fatura olarak KAYDETMEK istiyor musunuz?"
        onayBasligi = "Yeni Fatura Kayýt Onayý"
    End If
    
    onayKayit = MsgBox(mesajMetni, vbYesNo + vbQuestion, onayBasligi)
    If onayKayit = vbNo Then GoTo SayfayiCoz
    
    ' Eski Satýrlarý Temizle (Mükerrer Kayýt Önleme Zýrhý)
    Fatura_Satirlarini_Temizle fatNo
    
    ' ==========================================================
    ' ?? 2. VERÝTABANLARINA YAZMA DÖNGÜSÜ
    ' ==========================================================
    i = 14
    kayitSayac = 0
    Do While SafeStr(wsFat.Cells(i, "A").Value) <> "" Or SafeStr(wsFat.Cells(i, "K").Value) <> ""
        kayitSayac = kayitSayac + 1
        wsFat.Cells(i, "J").Value = kayitSayac ' Fatura Sýra No hücresine sayaç basar
        
        sonSatirHar = wsHar.Cells(wsHar.Rows.Count, "A").End(xlUp).Row + 1
        sonSatirFah = wsFah.Cells(wsFah.Rows.Count, "A").End(xlUp).Row + 1
        
        ' --- A) STOK HAREKETLERÝ KAYIT ---
        wsHar.Cells(sonSatirHar, "A").Value = fatTarihi
        wsHar.Cells(sonSatirHar, "B").Value = SafeStr(wsFat.Cells(i, "A").Value) ' Barkod
        wsHar.Cells(sonSatirHar, "C").Value = SafeVal(wsFat.Cells(i, "C").Value) ' Miktar
        wsHar.Cells(sonSatirHar, "D").Value = SafeStr(wsFat.Cells(i, "B").Value) ' Stok Adý
        wsHar.Cells(sonSatirHar, "E").Value = "FATHR"
        wsHar.Cells(sonSatirHar, "F").Value = SafeVal(wsFat.Cells(i, "E").Value) ' Birim Fiyat
        wsHar.Cells(sonSatirHar, "G").Value = SafeVal(wsFat.Cells(i, "I").Value) ' Toplam Tutar
        wsHar.Cells(sonSatirHar, "H").Value = harTur
        wsHar.Cells(sonSatirHar, "I").Value = odendiBilgisi
        wsHar.Cells(sonSatirHar, "J").Value = cariKodu
        wsHar.Cells(sonSatirHar, "K").Value = cariAdi
        wsHar.Cells(sonSatirHar, "L").Value = SafeStr(wsFat.Cells(i, "K").Value) ' Ýlgili Stok Kodu
        wsHar.Cells(sonSatirHar, "M").Value = fatNo
        
        ' --- B) FATURA HAREKET KAYIT (Tüm Detaylar Dahil) ---
        wsFah.Cells(sonSatirFah, "A").Value = fatNo
        wsFah.Cells(sonSatirFah, "B").Value = cariKodu
        wsFah.Cells(sonSatirFah, "C").Value = fatTarihi
        wsFah.Cells(sonSatirFah, "D").Value = odendiBilgisi
        wsFah.Cells(sonSatirFah, "E").Value = odemeSekli
        wsFah.Cells(sonSatirFah, "F").Value = fatTuru
        wsFah.Cells(sonSatirFah, "G").Value = SafeStr(wsFat.Cells(i, "B").Value)  ' Stok Adý
        wsFah.Cells(sonSatirFah, "H").Value = SafeStr(wsFat.Cells(i, "A").Value)  ' Barkod
        wsFah.Cells(sonSatirFah, "I").Value = SafeVal(wsFat.Cells(i, "C").Value)  ' Miktar
        wsFah.Cells(sonSatirFah, "J").Value = SafeVal(wsFat.Cells(i, "E").Value)  ' Birim Fiyatý
        wsFah.Cells(sonSatirFah, "K").Value = SafeVal(wsFat.Cells(i, "G").Value)  ' KDV Oraný
        wsFah.Cells(sonSatirFah, "L").Value = SafeStr(wsFat.Cells(i, "D").Value)  ' Birimi
        wsFah.Cells(sonSatirFah, "M").Value = SafeVal(wsFat.Cells(i, "H").Value)  ' KDV Toplamý
        wsFah.Cells(sonSatirFah, "N").Value = SafeVal(wsFat.Cells(i, "I").Value)  ' Genel Toplam
        wsFah.Cells(sonSatirFah, "O").Value = SafeStr(wsFat.Cells(i, "K").Value)  ' Ýlgili Stok Kodu
        wsFah.Cells(sonSatirFah, "P").Value = kayitSayac                        ' Fatura Sýra No veri tabaný izi
        wsFah.Cells(sonSatirFah, "Q").Value = SafeVal(wsFat.Cells(i, "F").Value)
        wsFah.Cells(sonSatirFah, "R").Value = SafeStr(wsFat.Cells(i, "L").Value)
        
        i = i + 1
    Loop
    
    ' --- C) FATURA RAPOR TABLOSUNA KAYIT (Geniþletilmiþ Cari Künyesi) ---
    sonSatirRap = wsRap.Cells(wsRap.Rows.Count, "A").End(xlUp).Row + 1
    wsRap.Cells(sonSatirRap, "A").Value = fatNo
    wsRap.Cells(sonSatirRap, "B").Value = cariKodu
    wsRap.Cells(sonSatirRap, "C").Value = cariAdi
    wsRap.Cells(sonSatirRap, "D").Value = fatTarihi
    wsRap.Cells(sonSatirRap, "E").Value = toplamMiktar
    wsRap.Cells(sonSatirRap, "F").Value = faturaGenelToplam
    wsRap.Cells(sonSatirRap, "G").Value = odendiBilgisi
    wsRap.Cells(sonSatirRap, "H").Value = odemeSekli
    wsRap.Cells(sonSatirRap, "I").Value = fatTuru
    wsRap.Cells(sonSatirRap, "J").Value = cariUnvani
    wsRap.Cells(sonSatirRap, "K").Value = tcKimlikNo
    wsRap.Cells(sonSatirRap, "L").Value = vergiNo
    wsRap.Cells(sonSatirRap, "M").Value = adresi
    wsRap.Cells(sonSatirRap, "N").Value = maili ' Mail Rapor Sayfasýna iþleniyor
    
    ' --- D) CARÝ HAREKETLER TABLOSUNA KAYIT ---
    If fatTuru = "SATIÞ" Then
        carBorc = faturaGenelToplam: carAlacak = 0
    Else
        carBorc = 0: carAlacak = faturaGenelToplam
    End If
    
    sonSatirCar = wsCar.Cells(wsCar.Rows.Count, "A").End(xlUp).Row + 1
    wsCar.Cells(sonSatirCar, "A").Value = fatTarihi
    wsCar.Cells(sonSatirCar, "B").Value = cariAdi
    wsCar.Cells(sonSatirCar, "C").Value = carBorc
    wsCar.Cells(sonSatirCar, "D").Value = carAlacak
    wsCar.Cells(sonSatirCar, "E").Value = aciklama
    wsCar.Cells(sonSatirCar, "F").Value = "FATHR"
    wsCar.Cells(sonSatirCar, "G").Value = fatTuru & " FATURASI"
    wsCar.Cells(sonSatirCar, "H").Value = fatNo
    wsCar.Cells(sonSatirCar, "I").Value = cariKodu
    
    ' SAYAÇ ARTIRMA MECHANISM
    If Not faturaMevcutMu And Not wsParam Is Nothing And paramSatir > 0 Then
        If IsNumeric(wsParam.Cells(paramSatir, "C").Value) Then
            wsParam.Cells(paramSatir, "C").Value = wsParam.Cells(paramSatir, "C").Value + 1
        End If
    End If
    
    
' Fatura_Ekrani_Temizle wsFat
    MsgBox fatNo & " nolu " & fatTuru & " faturasý baþarýyla sisteme kaydedildi.", vbInformation, "Ýþlem Baþarýlý"
    GoTo SayfayiCoz

HataKolu:
    MsgBox "Kritik bir hata meydana geldi: " & Err.Description, vbCritical, "Sistem Hatasý"
SayfayiCoz:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ==========================================================
' ?? FATURAYI GERÝ GETÝRME (ÇAÐIRMA) MAKROSU (MÝLÝMETRÝK UYUMLU)
' ==========================================================
Sub Fatura_Getir()
    Dim wsFat As Worksheet, wsFah As Worksheet, wsRap As Worksheet
    Dim fatNo As String
    Dim sonSatirRap As Long, sonSatirFah As Long, r As Long, i As Long
    Dim faturaBulundu As Boolean
    Dim fattur As String
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    Set wsFat = ThisWorkbook.Sheets("Fatura Modülü")
    Set wsRap = ThisWorkbook.Sheets("Fatura Rapor")
    Set wsFah = ThisWorkbook.Sheets("Fatura Hareket")
    
    fatNo = Trim(CStr(wsFat.Range("F2").Value))
   
    If fatNo = "" Then
        MsgBox "Lütfen F2 hücresine çaðýrmak istediðiniz Fatura No'yu yazýn!", vbExclamation, "Eksik Fatura No"
        GoTo Cikis
    End If
    
    ' Ekrandaki eski verileri güvenle boþalt (Aranan F2 hücresi hariç!)
    wsFat.Range("B2:B7").Value = ""
    wsFat.Range("B11").Value = "" ' Mail Alaný temizleniyor
    wsFat.Range("F3:F7").Value = ""
    wsFat.Range("A14:L100").ClearContents
 
    ' 1. Baþlýklarý Rapor sayfasýndan çaðýrýp ekrana dizme
    faturaBulundu = False
    sonSatirRap = wsRap.Cells(wsRap.Rows.Count, "A").End(xlUp).Row
    For r = 2 To sonSatirRap
        If Trim(CStr(wsRap.Cells(r, "A").Value)) = fatNo Then
            wsFat.Range("B2").Value = wsRap.Cells(r, "B").Value   ' Cari Kodu
            wsFat.Range("B3").Value = wsRap.Cells(r, "C").Value   ' Cari Adý
            wsFat.Range("F3").Value = wsRap.Cells(r, "D").Value   ' Tarih
            wsFat.Range("F5").Value = wsRap.Cells(r, "G").Value   ' Ödendi Bilgisi
            wsFat.Range("F6").Value = wsRap.Cells(r, "H").Value   ' Ödeme Þekli
            wsFat.Range("B4").Value = wsRap.Cells(r, "J").Value   ' Cari Ünvaný
            wsFat.Range("B5").Value = wsRap.Cells(r, "K").Value   ' TC Kimlik No
            wsFat.Range("B6").Value = wsRap.Cells(r, "L").Value   ' Vergi No
            wsFat.Range("B7").Value = wsRap.Cells(r, "M").Value   ' Adresi
            wsFat.Range("B11").Value = wsRap.Cells(r, "N").Value  ' Mail Hücresi Geri Geldi!
            fattur = wsRap.Cells(r, "I").Value
            If fattur = "SATIÞ" Then
            Secim_Satis_Faturasi
            Else
            Secim_Alis_Faturasi
            End If
            
            faturaBulundu = True
            Exit For
        End If
    Next r
    
    If Not faturaBulundu Then
        MsgBox fatNo & " nolu fatura sistem kayýtlarýnda bulunamadý!", vbCritical, "Kayýt Bulunamadý"
        GoTo Cikis
    End If
    
    ' 2. Kalemleri Formülleri bozmadan hücrelere yerleþtirme
    sonSatirFah = wsFah.Cells(wsFah.Rows.Count, "A").End(xlUp).Row
    i = 14
    For r = 2 To sonSatirFah
        If Trim(CStr(wsFah.Cells(r, "A").Value)) = fatNo Then
            wsFat.Cells(i, "A").Value = wsFah.Cells(r, "H").Value  ' Stok Barkodu
            wsFat.Cells(i, "B").Value = wsFah.Cells(r, "G").Value  ' Stok Adý
            wsFat.Cells(i, "C").Value = wsFah.Cells(r, "I").Value  ' Miktar
            wsFat.Cells(i, "D").Value = wsFah.Cells(r, "L").Value  ' Birimi
            wsFat.Cells(i, "E").Value = wsFah.Cells(r, "J").Value  ' Birim Fiyatý
            wsFat.Cells(i, "F").Value = wsFah.Cells(r, "Q").Value
            wsFat.Cells(i, "G").Value = wsFah.Cells(r, "K").Value  ' KDV Oraný
            wsFat.Cells(i, "H").Value = wsFah.Cells(r, "M").Value
            wsFat.Cells(i, "I").Value = wsFah.Cells(r, "N").Value
            wsFat.Cells(i, "J").Value = wsFah.Cells(r, "P").Value  ' Fatura Sýra No (Geri çaðýrma izi)
            wsFat.Cells(i, "K").Value = wsFah.Cells(r, "O").Value  ' Ýlgili Stok Kodu
            wsFat.Cells(i, "L").Value = wsFah.Cells(r, "R").Value
            i = i + 1
        End If
    Next r
    
    MsgBox fatNo & " nolu fatura tüm bilgileri ve müþteri detaylarýyla ekrana getirildi.", vbInformation, "Yükleme Baþarýlý"
Cikis:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ==========================================================
' ?? FATURAYI SÝSTEMDEN KALICI SÝLME MAKROSU
' ==========================================================
Sub Faturayi_Sistemden_Sil()
    Dim wsFat As Worksheet
    Dim fatNo As String
    Dim ilkOnay As VbMsgBoxResult, sonOnay As VbMsgBoxResult
    
    Set wsFat = ThisWorkbook.Sheets("Fatura Modülü")
    fatNo = Trim(CStr(wsFat.Range("F2").Value))
    
    If fatNo = "" Then
        MsgBox "Silinecek faturanýn numarasý F2 hüviresinde yazmalýdýr!", vbExclamation, "Fatura No Eksik"
        Exit Sub
    End If
    
    ilkOnay = MsgBox(fatNo & " nolu faturayý tüm sistem veritabanýndan KALICI OLARAK SÝLMEK istediðinize emin misiniz?", vbYesNo + vbCritical, "Kritik Sistem Onayý")
    If ilkOnay = vbNo Then Exit Sub
    
    sonOnay = MsgBox("DÝKKAT! Bu iþlem veri tabanýndan satýrlarý yok eder ve geri alýnamaz. Onaylýyor musunuz?", vbYesNo + vbWarning, "Son Kritik Teyit")
    If sonOnay = vbNo Then Exit Sub
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    
    Fatura_Satirlarini_Temizle fatNo
    Fatura_Ekrani_Temizle wsFat
    
    MsgBox fatNo & " nolu fatura ve tüm kayýt hareketleri baþarýyla temizlendi.", vbInformation, "Silme Tamamlandý"
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
End Sub

' ==========================================================
' ?? ARKA MOTORLAR VE YARDIMCI GÜVENLÝK FONKSÝYONLARI
' ==========================================================
Sub Fatura_Satirlarini_Temizle(ByVal FaturaNo As String)
    Dim wsHar As Worksheet, wsFah As Worksheet, wsRap As Worksheet, wsCar As Worksheet
    Dim r As Long
    Set wsHar = ThisWorkbook.Sheets("Stok Hareketleri")
    Set wsFah = ThisWorkbook.Sheets("Fatura Hareket")
    Set wsRap = ThisWorkbook.Sheets("Fatura Rapor")
    Set wsCar = ThisWorkbook.Sheets("Cari Hareketler")
    
    For r = wsHar.Cells(wsHar.Rows.Count, "M").End(xlUp).Row To 2 Step -1
        If Trim(CStr(wsHar.Cells(r, "M").Value)) = FaturaNo Then wsHar.Rows(r).Delete
    Next r
    For r = wsFah.Cells(wsFah.Rows.Count, "A").End(xlUp).Row To 2 Step -1
        If Trim(CStr(wsFah.Cells(r, "A").Value)) = FaturaNo Then wsFah.Rows(r).Delete
    Next r
    For r = wsRap.Cells(wsRap.Rows.Count, "A").End(xlUp).Row To 2 Step -1
        If Trim(CStr(wsRap.Cells(r, "A").Value)) = FaturaNo Then wsRap.Rows(r).Delete
    Next r
    For r = wsCar.Cells(wsCar.Rows.Count, "H").End(xlUp).Row To 2 Step -1
        If Trim(CStr(wsCar.Cells(r, "H").Value)) = FaturaNo Then wsCar.Rows(r).Delete
    Next r
End Sub

Sub Fatura_Ekrani_Temizle(ByRef ws As Worksheet)
    ws.Range("B2:B7").Value = ""
    ws.Range("B11").Value = "" ' Mail alaný temizliði
    ws.Range("F2").Value = ""
    ws.Range("F3").Value = Date
    ws.Range("F5:F7").Value = ""
    ' Formülleri ezmemek için sadece girdi alanlarýný boþaltýr
    ws.Range("A14:L100").ClearContents
    ws.Range("G14:G100").ClearContents
    ws.Range("J14:K100").ClearContents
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

Function SafeStr(ByVal HucDeger As Variant) As String
    If IsError(HucDeger) Then
        SafeStr = ""
    ElseIf IsNull(HucDeger) Then
        SafeStr = ""
    Else
        SafeStr = Trim(CStr(HucDeger))
    End If
End Function

Sub Buton_Fatura_Temizle()
    Dim wsFat As Worksheet
    Set wsFat = ThisWorkbook.Sheets("Fatura Modülü")
    
    ' Esas temizlik motorunu, sayfayý belirterek çaðýrýyoruz
    Fatura_Ekrani_Temizle wsFat
    
    MsgBox "Fatura ekraný baþarýyla temizlendi.", vbInformation, "Ekran Sýfýrlandý"
End Sub
