Attribute VB_Name = "Merge"
Option Explicit

Sub EnableMergeTextAndShape(control As IRibbonControl, ByRef returnedVal)
    Dim picked As ShapeRange

    On Error GoTo Fail
    Set picked = SelectedShapes(SelectionMultiple)
    If picked Is Nothing Then
        returnedVal = False
    Else
        returnedVal = Not MergeTextAndShapeTarget(picked) Is Nothing
    End If
    Exit Sub
Fail:
    returnedVal = False
End Sub

Sub MergeTextAndShape(control As IRibbonControl)
    Dim picked As ShapeRange
    Dim ordered As Collection
    Dim target As Shape
    Dim shp As Shape
    Dim mergeTextBoxes As Boolean
    Dim minLeft As Single
    Dim maxRight As Single
    Dim maxBottom As Single
    Dim i As Long

    On Error GoTo Fail
    Set picked = SelectedShapes(SelectionMultiple)
    If picked Is Nothing Then Exit Sub
    Set target = MergeTextAndShapeTarget(picked)
    If target Is Nothing Then Exit Sub
    Set ordered = ShapesInReadingOrder(picked)
    mergeTextBoxes = IsTextOnly(target)

    If mergeTextBoxes Then
        minLeft = target.Left
        maxRight = target.Left + target.Width
        maxBottom = target.Top + target.Height
        For i = 1 To picked.Count
            If picked(i).Left < minLeft Then minLeft = picked(i).Left
            If picked(i).Left + picked(i).Width > maxRight Then maxRight = picked(i).Left + picked(i).Width
            If picked(i).Top + picked(i).Height > maxBottom Then maxBottom = picked(i).Top + picked(i).Height
        Next i
    End If

    Application.StartNewUndoEntry
    For Each shp In ordered
        If shp.Name <> target.Name Then AppendShapeText target, shp
    Next shp

    If mergeTextBoxes Then
        target.Left = minLeft
        target.Width = maxRight - minLeft
        If maxBottom > target.Top + target.Height Then target.Height = maxBottom - target.Top
    End If

    For Each shp In ordered
        If shp.Name <> target.Name Then shp.Delete
    Next shp
    Exit Sub
Fail:
    ReportError "merge the selected text", Err.Number, Err.Description
End Sub

Private Function MergeTextAndShapeTarget(ByVal picked As ShapeRange) As Shape
    Dim ordered As Collection
    Dim shp As Shape
    Dim container As Shape
    Dim textCount As Long
    Dim containerCount As Long
    Dim i As Long

    For i = 1 To picked.Count
        Set shp = picked(i)
        If shp.Type = msoGroup Or shp.HasTable = msoTrue Then Exit Function
        If IsTextOnly(shp) Then
            If Len(CleanText(shp.TextFrame2.TextRange.Text)) = 0 Then Exit Function
            textCount = textCount + 1
        ElseIf HasVisibleShape(shp) And shp.HasTextFrame = msoTrue Then
            Set container = shp
            containerCount = containerCount + 1
        Else
            Exit Function
        End If
    Next i

    If containerCount = 0 And textCount = picked.Count Then
        Set ordered = ShapesInReadingOrder(picked)
        Set MergeTextAndShapeTarget = ordered(1)
    ElseIf containerCount = 1 And textCount = picked.Count - 1 Then
        Set MergeTextAndShapeTarget = container
    End If
End Function

Private Sub AppendShapeText(ByVal target As Shape, ByVal source As Shape)
    Dim sourceRange As TextRange2
    Dim targetRange As TextRange2
    Dim insertedRange As TextRange2
    Dim sourceCharacter As TextRange2
    Dim insertedCharacter As TextRange2
    Dim sourceText As String
    Dim prefix As String
    Dim offset As Long
    Dim i As Long

    Set sourceRange = source.TextFrame2.TextRange
    sourceText = CleanText(sourceRange.Text)
    If Len(sourceText) = 0 Then Exit Sub

    Set targetRange = target.TextFrame2.TextRange
    If Len(CleanText(targetRange.Text)) > 0 Then prefix = vbCr
    Set insertedRange = targetRange.InsertAfter(prefix & sourceText)
    offset = Len(prefix)

    For i = 1 To Len(sourceText)
        Set sourceCharacter = sourceRange.Characters(i, 1)
        Set insertedCharacter = insertedRange.Characters(offset + i, 1)
        CopyCharacterFormatting sourceCharacter.Font, insertedCharacter.Font
        If i = 1 Then
            CopyParagraphFormatting sourceCharacter.ParagraphFormat, insertedCharacter.ParagraphFormat
        ElseIf sourceRange.Characters(i - 1, 1).Text = vbCr Then
            CopyParagraphFormatting sourceCharacter.ParagraphFormat, insertedCharacter.ParagraphFormat
        End If
    Next i
End Sub

Private Sub CopyCharacterFormatting(ByVal sourceFont As Font2, ByVal targetFont As Font2)
    With targetFont
        .Name = sourceFont.Name
        .Size = sourceFont.Size
        .Bold = sourceFont.Bold
        .Italic = sourceFont.Italic
        .UnderlineStyle = sourceFont.UnderlineStyle
        .Strike = sourceFont.Strike
        .Subscript = sourceFont.Subscript
        .Superscript = sourceFont.Superscript
        .BaselineOffset = sourceFont.BaselineOffset
        .Spacing = sourceFont.Spacing
        .Kerning = sourceFont.Kerning
        .Caps = sourceFont.Caps
        .Fill.Visible = sourceFont.Fill.Visible
        .Fill.ForeColor.RGB = sourceFont.Fill.ForeColor.RGB
        .Fill.Transparency = sourceFont.Fill.Transparency
    End With
End Sub

Private Sub CopyParagraphFormatting(ByVal sourceFormat As ParagraphFormat2, ByVal targetFormat As ParagraphFormat2)
    Dim sourceBullet As BulletFormat2
    Dim targetBullet As BulletFormat2

    With targetFormat
        .Alignment = sourceFormat.Alignment
        .FirstLineIndent = sourceFormat.FirstLineIndent
        .LeftIndent = sourceFormat.LeftIndent
        .RightIndent = sourceFormat.RightIndent
        .LineRuleWithin = sourceFormat.LineRuleWithin
        .SpaceWithin = sourceFormat.SpaceWithin
        .LineRuleBefore = sourceFormat.LineRuleBefore
        .SpaceBefore = sourceFormat.SpaceBefore
        .LineRuleAfter = sourceFormat.LineRuleAfter
        .SpaceAfter = sourceFormat.SpaceAfter
    End With

    Set sourceBullet = sourceFormat.Bullet
    Set targetBullet = targetFormat.Bullet
    targetBullet.Type = sourceBullet.Type
    targetBullet.Character = sourceBullet.Character
    targetBullet.RelativeSize = sourceBullet.RelativeSize
    targetBullet.UseTextColor = sourceBullet.UseTextColor
    targetBullet.Font.Name = sourceBullet.Font.Name
    targetBullet.Font.Size = sourceBullet.Font.Size
    targetBullet.Font.Fill.ForeColor.RGB = sourceBullet.Font.Fill.ForeColor.RGB
    targetBullet.Visible = sourceBullet.Visible
End Sub

Private Function ShapesInReadingOrder(ByVal picked As ShapeRange) As Collection
    Dim ordered As New Collection
    Dim shp As Shape
    Dim current As Shape
    Dim i As Long
    Dim position As Long
    Dim inserted As Boolean

    For i = 1 To picked.Count
        Set shp = picked(i)
        inserted = False
        For position = 1 To ordered.Count
            Set current = ordered(position)
            If ComesBefore(shp, current) Then
                ordered.Add shp, , position
                inserted = True
                Exit For
            End If
        Next position
        If Not inserted Then ordered.Add shp
    Next i

    Set ShapesInReadingOrder = ordered
End Function

Private Function ComesBefore(ByVal first As Shape, ByVal second As Shape) As Boolean
    If first.Top <> second.Top Then
        ComesBefore = (first.Top < second.Top)
    Else
        ComesBefore = (first.Left < second.Left)
    End If
End Function

Private Function IsTextOnly(ByVal shp As Shape) As Boolean
    If shp.HasTextFrame <> msoTrue Then Exit Function
    If shp.Type = msoTextBox Then
        IsTextOnly = True
    Else
        IsTextOnly = (shp.Fill.Visible = msoFalse And shp.Line.Visible = msoFalse)
    End If
End Function

Private Function HasVisibleShape(ByVal shp As Shape) As Boolean
    HasVisibleShape = (shp.Fill.Visible = msoTrue Or shp.Line.Visible = msoTrue)
End Function

Private Function CleanText(ByVal value As String) As String
    Do While Len(value) > 0
        If Right$(value, 1) <> vbCr And Right$(value, 1) <> vbLf Then Exit Do
        value = Left$(value, Len(value) - 1)
    Loop
    CleanText = value
End Function
