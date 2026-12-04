Attribute VB_Name = "WordMakrok"
' Word-makrók a karácsonyi vásár programfüzetéhez (vasar_program.docm)

Sub DuplaSzokozokTorlese()
    With ActiveDocument.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = "  "              ' két szóköz
        .Replacement.Text = " "   ' egy szóköz
        .Execute Replace:=wdReplaceAll
    End With
End Sub

Sub CimsorokEgysegesitese()
    Dim bek As Paragraph
    For Each bek In ActiveDocument.Paragraphs
        If bek.Range.Bold = True And Len(bek.Range.Text) < 60 Then
            bek.Style = ActiveDocument.Styles(wdStyleHeading1)
        End If
    Next bek
End Sub

' Kódnyomozó 3. kártya – megoldás
Sub BekezdesSzamlalo()
    Dim db As Long
    db = ActiveDocument.Paragraphs.Count
    MsgBox "A dokumentumban " & db & " bekezdés van."
End Sub
