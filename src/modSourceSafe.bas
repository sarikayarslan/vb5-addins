Attribute VB_Name = "modSourceSafe"
'==============================================================
' VB5Tools - runs Show Differences / Show History of the Visual
' SourceSafe add-in for the file selected in the Project window.
' It only presses those menu items; it never talks to SourceSafe.
'==============================================================
Option Explicit

Private Const BAR_MENU As Long = 1          ' msoBarTypeMenuBar
Private Const CTL_POPUP As Long = 10        ' msoControlPopup

' sKey: upper-case part of the menu caption, sLabel: name used in messages
Public Sub RunSourceSafe(ByVal sKey As String, ByVal sLabel As String)
    Dim bar As Object, itm As Object, lErr As Long, sErr As String

    ' looked up on every click: SourceSafe may load after us or rebuild its menu
    For Each bar In gVBInst.CommandBars
        If bar.Type = BAR_MENU Then
            Set itm = FindVssItem(bar.Controls, sKey, False, 0)
            If Not itm Is Nothing Then Exit For
        End If
    Next
    If itm Is Nothing Then
        MsgBox "Tools > SourceSafe > " & sLabel & " was not found." & vbCrLf & _
               "Check that the Visual SourceSafe add-in is loaded.", vbInformation, APP_TITLE
        Exit Sub
    End If

    On Error Resume Next
    itm.Execute
    lErr = Err.Number
    sErr = Err.Description
    On Error GoTo 0
    If lErr <> 0 Then
        MsgBox sLabel & " could not be run: " & sErr & vbCrLf & _
               "The selected file may not be under source control.", vbInformation, APP_TITLE
    End If
End Sub

' Finds the command inside a menu whose caption contains "SourceSafe"
Private Function FindVssItem(ByVal ctls As Object, ByVal sKey As String, ByVal bInVSS As Boolean, ByVal lDepth As Long) As Object
    Dim c As Object, itm As Object, sCap As String, lType As Long

    On Error Resume Next        ' some built-in controls do not expose every property
    For Each c In ctls
        sCap = ""
        lType = 0
        sCap = UCase$(ReplaceAll(c.Caption, "&", ""))
        lType = c.Type
        If lType = CTL_POPUP Then
            If lDepth < 4 Then
                Set itm = Nothing
                Set itm = FindVssItem(c.Controls, sKey, bInVSS Or InStr(sCap, "SOURCESAFE") > 0, lDepth + 1)
                If Not itm Is Nothing Then
                    Set FindVssItem = itm
                    Exit Function
                End If
            End If
        ElseIf bInVSS And InStr(sCap, sKey) > 0 Then
            Set FindVssItem = c
            Exit Function
        End If
    Next
End Function
