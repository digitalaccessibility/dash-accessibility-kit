Sub ReplaceRedWithAccessibleDarkRed()
    ' Replace bright red (#FF0000) with accessible dark red (#B30000)
    Dim sld As Slide
    Dim shp As Shape
    Dim accRed As Long
    Dim oldRed As Long
    Dim row As Long
    Dim col As Long

    accRed = RGB(179, 0, 0)     ' New accessible dark red (#B30000)
    oldRed = RGB(255, 0, 0)     ' Old bright red (#FF0000)

    On Error Resume Next  ' Prevents crashes on unsupported shapes

    For Each sld In ActivePresentation.Slides
        For Each shp In sld.Shapes

            ' --- circles / filled shapes ---
            If shp.Fill.Type <> msoFillMixed Then
                If shp.Fill.ForeColor.RGB = oldRed Then
                    shp.Fill.ForeColor.RGB = accRed
                End If
            End If

            ' --- outlines / lines ---
            If shp.Line.ForeColor.RGB = oldRed Then
                shp.Line.ForeColor.RGB = accRed
            End If

            ' --- text boxes, shapes ---
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    If shp.TextFrame.TextRange.Font.Color.RGB = oldRed Then
                        shp.TextFrame.TextRange.Font.Color.RGB = accRed
                    End If
                End If
            End If

            ' --- text within tables ---
            If shp.HasTable Then
                For row = 1 To shp.Table.Rows.Count
                    For col = 1 To shp.Table.Columns.Count
                        If shp.Table.Cell(row, col).Shape.HasTextFrame Then
                            If shp.Table.Cell(row, col).Shape.TextFrame.HasText Then
                                If shp.Table.Cell(row, col).Shape.TextFrame.TextRange.Font.Color.RGB = oldRed Then
                                    shp.Table.Cell(row, col).Shape.TextFrame.TextRange.Font.Color.RGB = accRed
                                End If
                            End If
                        End If
                    Next col
                Next row
            End If

        Next shp
    Next sld

    On Error GoTo 0
    MsgBox "All bright red has been changed to an accessible shade.", vbInformation
End Sub
