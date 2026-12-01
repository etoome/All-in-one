Attribute VB_Name = "Url"
Option Explicit

Private Const MSG_TITLE As String = "All-in-one"

' Only https links are ever opened.
Public Sub OpenUrl(ByVal url As String)
    If Left$(url, 8) <> "https://" Then Exit Sub
    On Error Resume Next
    ActivePresentation.FollowHyperlink url
    If Err.Number <> 0 Then MsgBox "Open this address in your browser:" & vbCrLf & url, vbInformation, MSG_TITLE
End Sub
