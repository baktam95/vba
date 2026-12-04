Attribute VB_Name = "PowerPointMakrok"
' PowerPoint-makrók a karácsonyi vásár bemutatójához (vasar_diak.pptm)

Sub DiakListabol()
    Dim programok As Variant, szinek As Variant
    Dim i As Integer
    Dim dia As Slide
    programok = Array("Megnyitó", "Kézmûves vásár", "Kórusmûsor", "Tombola")
    szinek = Array(RGB(31, 58, 46), RGB(178, 58, 72), _
                   RGB(47, 95, 143), RGB(30, 127, 134))
    For i = LBound(programok) To UBound(programok)
        Set dia = ActivePresentation.Slides.Add( _
            ActivePresentation.Slides.Count + 1, ppLayoutTitleOnly)
        With dia.Shapes.Title.TextFrame.TextRange
            .Text = programok(i)
            .Font.Color.RGB = RGB(255, 255, 255)   ' fehér cím
        End With
        dia.FollowMasterBackground = msoFalse       ' saját háttér
        dia.Background.Fill.Solid
        dia.Background.Fill.ForeColor.RGB = szinek(i)
        dia.SlideShowTransition.EntryEffect = ppEffectFadeSmoothly
        dia.SlideShowTransition.Duration = 1        ' 1 mp áttûnés
    Next i
End Sub

' Kódnyomozó 1. rejtély – a plusz kérdés megoldásával
Sub CimmeretEgysegesitese()
    Dim dia As Slide
    For Each dia In ActivePresentation.Slides
        If dia.Shapes.HasTitle Then
            dia.Shapes.Title.TextFrame.TextRange.Font.Size = 40
        End If
    Next dia
End Sub
