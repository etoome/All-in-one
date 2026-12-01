Attribute VB_Name = "RibbonEvents"
Option Explicit

Private Const ISSUES_URL As String = "https://github.com/etoome/All-in-one/issues/new"
Private Const MSG_TITLE As String = "All-in-one"
Private Const MAX_URL_LENGTH As Long = 8000
Private Const MAX_TITLE_CHARS As Long = 120
Private Const MAX_DESCRIPTION_CHARS As Long = 500
Private Const BODY_TRIM_STEP As Long = 200

' Cached ribbon reference so getEnabled callbacks can be re-evaluated on demand.
Public gRibbon As IRibbonUI

' Keeps the application event handler alive for the add-in's lifetime.
Private gAppEvents As AppEvents

' customUI onLoad callback: capture the ribbon and start listening for selection changes.
Sub RibbonOnLoad(ribbon As IRibbonUI)
    On Error Resume Next
    Set gRibbon = ribbon
    Set gAppEvents = New AppEvents
    ActivateAllInOneTab
    StartUpdateCheck
End Sub

' Re-runs every control's getEnabled callback so selection-dependent buttons activate.
Public Sub RefreshRibbon()
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
End Sub

' Selects the All-in-one tab; guarded because ActivateTab can raise on some Office builds.
' Skipped in Slide Master view so PowerPoint's contextual Slide Master tab stays selected.
Public Sub ActivateAllInOneTab()
    On Error Resume Next
    If IsSlideMasterView() Then Exit Sub
    If Not gRibbon Is Nothing Then gRibbon.ActivateTab "all-in-one"
End Sub

' Tells the user a command failed and offers a pre-filled GitHub issue; nothing is sent until they submit it.
' Callers pass Err's values explicitly because cleanup code may reset Err first.
Public Sub ReportError(ByVal action As String, ByVal errNumber As Long, ByVal errDescription As String)
    Dim shortDescription As String

    On Error Resume Next
    shortDescription = Truncate(errDescription, MAX_DESCRIPTION_CHARS)
    If MsgBox("Could not " & action & "." & vbCrLf & vbCrLf & shortDescription & vbCrLf & vbCrLf & _
              "Report this problem on GitHub?", vbYesNo + vbExclamation, MSG_TITLE) <> vbYes Then Exit Sub
    OpenUrl IssueUrl(action, errNumber, shortDescription)
End Sub

' Trims the raw body, not the encoded URL, so a cut never splits a %XX escape or a UTF-8 sequence.
Private Function IssueUrl(ByVal action As String, ByVal errNumber As Long, ByVal errDescription As String) As String
    Dim title As String
    Dim fullBody As String
    Dim body As String
    Dim keep As Long

    title = Truncate("[v" & APP_VERSION & "] Could not " & action, MAX_TITLE_CHARS)
    fullBody = ErrorContext(action, errNumber, errDescription)
    keep = Len(fullBody)
    Do
        If keep < Len(fullBody) Then body = Left$(fullBody, keep) & vbLf & "[truncated]" Else body = fullBody
        IssueUrl = ISSUES_URL & "?labels=bug&title=" & UrlEncode(title) & "&body=" & UrlEncode(body)
        If Len(IssueUrl) <= MAX_URL_LENGTH Or keep = 0 Then Exit Do
        keep = keep - BODY_TRIM_STEP
        If keep < 0 Then keep = 0
    Loop
End Function

' Environment facts only; no file names, paths or slide content.
Private Function ErrorContext(ByVal action As String, ByVal errNumber As Long, ByVal errDescription As String) As String
    ErrorContext = "### Context" & vbLf & _
        "- Action: " & action & vbLf & _
        "- Add-in version: " & APP_VERSION & vbLf & _
        "- PowerPoint: " & ContextValue("powerpoint") & vbLf & _
        "- OS: " & ContextValue("os") & vbLf & _
        "- UI language ID: " & ContextValue("ui") & vbLf & _
        "- Open presentations: " & ContextValue("presentations") & vbLf & _
        "- Document windows: " & ContextValue("windows") & vbLf & _
        "- Slideshow running: " & ContextValue("slideshow") & vbLf & _
        "- View type: " & ContextValue("view") & vbLf & _
        "- Selection type: " & ContextValue("selection") & vbLf & _
        "- Selected shapes: " & ContextValue("shapes") & vbLf & vbLf & _
        "### Error" & vbLf & _
        "- Number: " & errNumber & vbLf & _
        "- Description: " & errDescription & vbLf & vbLf & _
        "### Steps to reproduce" & vbLf & vbLf
End Function

' Any value PowerPoint refuses to give (no active window, slideshow, ...) stays "unknown".
Private Function ContextValue(ByVal key As String) As String
    ContextValue = "unknown"
    On Error Resume Next
    Select Case key
        Case "powerpoint": ContextValue = Application.Version & " (build " & Application.Build & ")"
        Case "os": ContextValue = Application.OperatingSystem
        Case "ui": ContextValue = Application.LanguageSettings.LanguageID(msoLanguageIDUI)
        Case "presentations": ContextValue = Application.Presentations.Count
        Case "windows": ContextValue = Application.Windows.Count
        Case "slideshow": ContextValue = IIf(Application.SlideShowWindows.Count > 0, "yes", "no")
        Case "view": ContextValue = ActiveWindow.ViewType
        Case "selection": ContextValue = ActiveWindow.Selection.Type
        Case "shapes"
            If ActiveWindow.Selection.Type = ppSelectionShapes Then ContextValue = ActiveWindow.Selection.ShapeRange.Count Else ContextValue = "0"
    End Select
End Function

Private Function Truncate(ByVal text As String, ByVal maxChars As Long) As String
    If Len(text) <= maxChars Then Truncate = text Else Truncate = Left$(text, maxChars - 3) & "..."
End Function

' Percent-encodes as UTF-8; Office error text is localised and may contain accents.
Private Function UrlEncode(ByVal text As String) As String
    Dim i As Long
    Dim code As Long
    Dim low As Long

    i = 1
    Do While i <= Len(text)
        code = CodeUnit(text, i)
        If code >= 55296 And code <= 57343 Then
            low = 0
            If code <= 56319 And i < Len(text) Then low = CodeUnit(text, i + 1)
            If low >= 56320 And low <= 57343 Then
                code = 65536 + (code - 55296) * 1024 + (low - 56320)
                i = i + 1
            Else
                code = 63 ' lone surrogate, e.g. from a cut: "?"
            End If
        End If
        UrlEncode = UrlEncode & EncodeCodePoint(code)
        i = i + 1
    Loop
End Function

Private Function CodeUnit(ByVal text As String, ByVal position As Long) As Long
    CodeUnit = AscW(Mid$(text, position, 1))
    If CodeUnit < 0 Then CodeUnit = CodeUnit + 65536
End Function

Private Function EncodeCodePoint(ByVal cp As Long) As String
    Select Case cp
        Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
            EncodeCodePoint = ChrW$(cp)
        Case Is < 128
            EncodeCodePoint = PercentByte(cp)
        Case Is < 2048
            EncodeCodePoint = PercentByte(192 + cp \ 64) & PercentByte(128 + (cp Mod 64))
        Case Is < 65536
            EncodeCodePoint = PercentByte(224 + cp \ 4096) & PercentByte(128 + (cp \ 64) Mod 64) & PercentByte(128 + (cp Mod 64))
        Case Else
            EncodeCodePoint = PercentByte(240 + cp \ 262144) & PercentByte(128 + (cp \ 4096) Mod 64) & PercentByte(128 + (cp \ 64) Mod 64) & PercentByte(128 + (cp Mod 64))
    End Select
End Function

Private Function PercentByte(ByVal value As Long) As String
    PercentByte = "%" & Right$("0" & Hex$(value), 2)
End Function
