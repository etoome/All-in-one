Attribute VB_Name = "Spacing"
Option Explicit

' Points added to (or removed from) each gap between adjacent shapes per click (0.1 in).
Private Const SPACING_STEP As Single = 7.2

' Ribbon onAction callback: widen the horizontal gaps between selected shapes.
Sub IncreaseHorizontalSpacing(control As IRibbonControl)
    AdjustSpacing True, 1
End Sub

' Ribbon onAction callback: narrow the horizontal gaps between selected shapes.
Sub DecreaseHorizontalSpacing(control As IRibbonControl)
    AdjustSpacing True, -1
End Sub

' Ribbon onAction callback: widen the vertical gaps between selected shapes.
Sub IncreaseVerticalSpacing(control As IRibbonControl)
    AdjustSpacing False, 1
End Sub

' Ribbon onAction callback: narrow the vertical gaps between selected shapes.
Sub DecreaseVerticalSpacing(control As IRibbonControl)
    AdjustSpacing False, -1
End Sub

' Ribbon onAction callback: PowerPoint's own distribute, relative to the selection; control.Tag is "h" or "v".
Sub DistributeBetweenEnds(control As IRibbonControl)
    Dim picked As ShapeRange
    Dim command As MsoDistributeCmd

    On Error GoTo Fail
    Set picked = SelectedShapes(SelectionDistributable)
    If picked Is Nothing Then Exit Sub
    If control.Tag = "h" Then command = msoDistributeHorizontally Else command = msoDistributeVertically

    picked.Distribute command, msoFalse
    Exit Sub
Fail:
    ReportError "distribute the shapes", Err.Number, Err.Description
End Sub

' Ribbon onAction callback: equal gaps across the group, or the slide, including both edges; control.Tag is "h" or "v".
Sub DistributeSpaceAround(control As IRibbonControl)
    DistributeAcrossContainer (control.Tag = "h"), True
End Sub

' Ribbon onAction callback: equal gaps with the outer shapes flush to the group or slide edges; control.Tag is "h" or "v".
Sub DistributeNoSpaceAround(control As IRibbonControl)
    DistributeAcrossContainer (control.Tag = "h"), False
End Sub

Private Sub DistributeAcrossContainer(ByVal horizontal As Boolean, ByVal withEdgeGaps As Boolean)
    Dim picked As ShapeRange
    Dim movable As Collection
    Dim starts() As Single, sizes() As Single, newStarts() As Single
    Dim regionStart As Single, regionSize As Single
    Dim i As Long

    On Error GoTo Fail
    Set picked = SelectedShapes(SelectionAny)
    If picked Is Nothing Then Exit Sub
    Set movable = MovableShapes(picked)
    If movable.Count = 0 Then Exit Sub

    ReadAxis movable, horizontal, starts, sizes
    ContainerExtent movable(1), horizontal, regionStart, regionSize
    If Not SpreadAcrossRegion(starts, sizes, regionStart, regionSize, withEdgeGaps, newStarts) Then Exit Sub

    For i = 1 To movable.Count
        MoveToStart movable(i), horizontal, newStarts(i)
    Next i
    Exit Sub
Fail:
    ReportError "distribute the shapes", Err.Number, Err.Description
End Sub

' Changes each adjacent gap by sign * SPACING_STEP while keeping the group centered.
Private Sub AdjustSpacing(ByVal horizontal As Boolean, ByVal sign As Integer)
    Dim shapes As ShapeRange
    Dim centers() As Single
    Dim spread() As Single
    Dim i As Long

    On Error GoTo Fail
    Set shapes = SelectedShapes(SelectionMultiple)
    If shapes Is Nothing Then Exit Sub

    ReDim centers(1 To shapes.Count)
    For i = 1 To shapes.Count
        If horizontal Then
            centers(i) = shapes(i).Left + shapes(i).Width / 2
        Else
            centers(i) = shapes(i).Top + shapes(i).Height / 2
        End If
    Next i

    If Not SpreadCenters(centers, sign * SPACING_STEP, spread) Then Exit Sub

    For i = 1 To shapes.Count
        If horizontal Then
            shapes(i).Left = spread(i) - shapes(i).Width / 2
        Else
            shapes(i).Top = spread(i) - shapes(i).Height / 2
        End If
    Next i
    Exit Sub
Fail:
    ReportError "change the spacing", Err.Number, Err.Description
End Sub
