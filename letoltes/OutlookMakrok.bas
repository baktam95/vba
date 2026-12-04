Attribute VB_Name = "OutlookMakrok"
' Outlook-makró: személyre szabott meghívók piszkozatként (csak klasszikus Outlook)

Sub MeghivoLevelek()
    Dim nevek As Variant, cimek As Variant
    Dim i As Integer
    Dim level As Outlook.MailItem
    nevek = Array("Anna", "Bence", "Csilla")
    cimek = Array("anna@example.com", "bence@example.com", "csilla@example.com")
    For i = LBound(nevek) To UBound(nevek)
        Set level = Application.CreateItem(olMailItem)
        level.To = cimek(i)
        level.Subject = "Meghívó a karácsonyi vásárra"
        level.Body = "Kedves " & nevek(i) & "!" & vbCrLf & vbCrLf & _
                     "Szeretettel várunk az iskolai karácsonyi vásáron."
        level.Display   ' elõbb megnézzük, csak utána küldjük el
    Next i
End Sub
