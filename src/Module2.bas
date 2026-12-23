Attribute VB_Name = "Module2"
Sub TumKodlariDisaAktar()
    Dim comp As Object
    Dim klasor As String
    
    klasor = ThisWorkbook.Path & "\src\"
    If Dir(klasor, vbDirectory) = "" Then MkDir klasor
    
    For Each comp In ThisWorkbook.VBProject.VBComponents
        If comp.CodeModule.CountOfLines > 0 Then
            Select Case comp.Type
                Case 1: comp.Export klasor & comp.Name & ".bas" ' Modüller
                Case 2: comp.Export klasor & comp.Name & ".cls" ' Sýnýflar
                Case 3: comp.Export klasor & comp.Name & ".frm" ' UserFormlar
                Case 100: comp.Export klasor & comp.Name & ".cls" ' Kod içeren Sayfalar
            End Select
        End If
    Next comp
    
    MsgBox "Tüm kodlar 'src' klasörüne aktarýldý!"
End Sub
