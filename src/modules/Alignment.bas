Attribute VB_Name = "Alignment"
Option Explicit

' Ribbon onAction callback: PowerPoint's own align, relative to the selection; control.Tag names the direction.
Sub AlignToSelection(control As IRibbonControl)
    Dim picked As ShapeRange
    Dim command As MsoAlignCmd

    On Error GoTo Fail
    Set picked = SelectedShapes(SelectionMultiple)
    If picked Is Nothing Then Exit Sub
    Select Case control.Tag
        Case "left": command = msoAlignLefts
        Case "center": command = msoAlignCenters
        Case "right": command = msoAlignRights
        Case "top": command = msoAlignTops
        Case "middle": command = msoAlignMiddles
        Case "bottom": command = msoAlignBottoms
        Case Else: Exit Sub
    End Select

    picked.Align command, msoFalse
    Exit Sub
Fail:
    ReportError "align the shapes", Err.Number, Err.Description
End Sub

' Ribbon onAction callback: align the selected shapes to their group, or the slide; control.Tag names the direction.
Sub AlignToContainer(control As IRibbonControl)
    Dim picked As ShapeRange
    Dim movable As Collection
    Dim horizontal As Boolean
    Dim anchor As AlignAnchor
    Dim starts() As Single, sizes() As Single
    Dim refStart As Single, refSize As Single
    Dim i As Long

    On Error GoTo Fail
    If Not ParseDirection(control.Tag, horizontal, anchor) Then Exit Sub
    Set picked = SelectedShapes(SelectionAny)
    If picked Is Nothing Then Exit Sub
    Set movable = MovableShapes(picked)
    If movable.Count = 0 Then Exit Sub

    ReadAxis movable, horizontal, starts, sizes
    ContainerExtent movable(1), horizontal, refStart, refSize

    For i = 1 To movable.Count
        MoveToStart movable(i), horizontal, AlignedStart(anchor, refStart, refSize, sizes(i))
    Next i
    Exit Sub
Fail:
    ReportError "align the shapes", Err.Number, Err.Description
End Sub

Private Function ParseDirection(ByVal direction As String, ByRef horizontal As Boolean, ByRef anchor As AlignAnchor) As Boolean
    ParseDirection = True
    Select Case direction
        Case "left": horizontal = True: anchor = AnchorStart
        Case "center": horizontal = True: anchor = AnchorCenter
        Case "right": horizontal = True: anchor = AnchorEnd
        Case "top": horizontal = False: anchor = AnchorStart
        Case "middle": horizontal = False: anchor = AnchorCenter
        Case "bottom": horizontal = False: anchor = AnchorEnd
        Case Else: ParseDirection = False
    End Select
End Function
