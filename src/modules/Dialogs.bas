Attribute VB_Name = "Dialogs"
Option Explicit

' Ribbon onAction callback: open the built-in Font dialog.
Sub ShowFontDialog(control As IRibbonControl)
    On Error GoTo Fail
    If Not CanUseActiveWindow() Then Exit Sub
    Application.CommandBars.ExecuteMso "FontDialogPowerPoint"
    Exit Sub
Fail:
    ReportError "open the Font dialog", Err.Number, Err.Description
End Sub

' Ribbon onAction callback: open the built-in Paragraph dialog.
Sub ShowParagraphDialog(control As IRibbonControl)
    On Error GoTo Fail
    If Not CanUseActiveWindow() Then Exit Sub
    Application.CommandBars.ExecuteMso "PowerPointParagraphDialog"
    Exit Sub
Fail:
    ReportError "open the Paragraph dialog", Err.Number, Err.Description
End Sub

' Ribbon onAction callback: open the built-in Format Shape (Object) dialog.
Sub ShowObjectFormatDialog(control As IRibbonControl)
    On Error GoTo Fail
    If SelectedShapes(SelectionAny) Is Nothing Then Exit Sub
    Application.CommandBars.ExecuteMso "ObjectFormatDialog"
    Exit Sub
Fail:
    ReportError "open the Format Shape dialog", Err.Number, Err.Description
End Sub

' Ribbon onAction callback: open the built-in Size and Position (Format Shape) dialog.
Sub ShowSizeAndPositionDialog(control As IRibbonControl)
    On Error GoTo Fail
    ' ExecuteMso raises 80004005 when the control is disabled (no shape selected).
    If SelectedShapes(SelectionAny) Is Nothing Then Exit Sub
    Application.CommandBars.ExecuteMso "ObjectSizeAndPositionDialog"
    Exit Sub
Fail:
    ReportError "open the Size and Position dialog", Err.Number, Err.Description
End Sub
