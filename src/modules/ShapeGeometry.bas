Attribute VB_Name = "ShapeGeometry"
Option Explicit

' Reads and moves shapes along one axis by their rotated outline, so rotated shapes line up by what is visible.

' Outline start and size of a shape along one axis.
Public Sub AxisExtent(ByVal shp As Shape, ByVal horizontal As Boolean, ByRef start As Single, ByRef size As Single)
    size = RotatedExtent(shp.Width, shp.Height, shp.Rotation, horizontal)
    If horizontal Then
        start = shp.Left + shp.Width / 2 - size / 2
    Else
        start = shp.Top + shp.Height / 2 - size / 2
    End If
End Sub

' Outline of the group the shape sits in, else of the slide.
Public Sub ContainerExtent(ByVal shp As Shape, ByVal horizontal As Boolean, ByRef start As Single, ByRef size As Single)
    Dim grp As Shape

    ' ParentGroup raises for a shape that is not inside a group.
    On Error Resume Next
    Set grp = shp.ParentGroup
    On Error GoTo 0

    If Not grp Is Nothing Then
        AxisExtent grp, horizontal, start, size
        Exit Sub
    End If

    start = 0
    If horizontal Then
        size = ActivePresentation.PageSetup.SlideWidth
    Else
        size = ActivePresentation.PageSetup.SlideHeight
    End If
End Sub

' Moves a shape so its outline starts at newStart along the axis.
Public Sub MoveToStart(ByVal shp As Shape, ByVal horizontal As Boolean, ByVal newStart As Single)
    Dim start As Single, size As Single

    AxisExtent shp, horizontal, start, size
    If horizontal Then
        shp.Left = shp.Left + (newStart - start)
    Else
        shp.Top = shp.Top + (newStart - start)
    End If
End Sub

' Outline starts and sizes of every shape in the collection, along one axis.
Public Sub ReadAxis(shapes As Collection, ByVal horizontal As Boolean, ByRef starts() As Single, ByRef sizes() As Single)
    Dim i As Long

    ReDim starts(1 To shapes.Count)
    ReDim sizes(1 To shapes.Count)
    For i = 1 To shapes.Count
        AxisExtent shapes(i), horizontal, starts(i), sizes(i)
    Next i
End Sub

' The shapes to move: connectors glued to other shapes are left out because they follow those shapes.
Public Function MovableShapes(picked As ShapeRange) As Collection
    Dim i As Long

    Set MovableShapes = New Collection
    For i = 1 To picked.Count
        If Not IsAttachedConnector(picked(i)) Then MovableShapes.Add picked(i)
    Next i
End Function

Private Function IsAttachedConnector(ByVal shp As Shape) As Boolean
    If shp.Connector = msoTrue Then
        IsAttachedConnector = (shp.ConnectorFormat.BeginConnected = msoTrue) Or (shp.ConnectorFormat.EndConnected = msoTrue)
    End If
End Function
