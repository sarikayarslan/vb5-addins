Attribute VB_Name = "modSourceSafe"
'==============================================================
' VB5Tools - runs the "Show Differences" command of the Visual
' SourceSafe add-in for the file selected in the Project window.
' It only presses that menu item; it never talks to SourceSafe.
'==============================================================
Option Explicit

Private Const BAR_MENU As Long = 1          ' msoBarTypeMenuBar
Private Const CTL_POPUP As Long = 10        ' msoControlPopup

Public Sub ShowDifferences()
    Dim bar As Object, itm As Object, lErr As Long, sErr As String

    ' looked up on every click: SourceSafe may load after us or rebuild its menu
    For Each bar In gVBInst.CommandBars
        If bar.Type = BAR_MENU Then
            Set itm = FindDiffItem(bar.Controls, False, 0)
            If Not itm Is Nothing Then Exit For
        End If
    Next
    If itm Is Nothing Then
        MsgBox "Tools > SourceSafe > Show Differences was not found." & vbCrLf & _
               "Check that the Visual SourceSafe add-in is loaded.", vbInformation, APP_TITLE
        Exit Sub
    End If

    On Error Resume Next
    itm.Execute
    lErr = Err.Number
    sErr = Err.Description
    On Error GoTo 0
    If lErr <> 0 Then
        MsgBox "SourceSafe could not show the differences: " & sErr & vbCrLf & _
               "The selected file may not be under source control.", vbInformation, APP_TITLE
    End If
End Sub

' Finds "Show Differences" inside a menu whose caption contains "SourceSafe"
Private Function FindDiffItem(ByVal ctls As Object, ByVal bInVSS As Boolean, ByVal lDepth As Long) As Object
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
                Set itm = FindDiffItem(c.Controls, bInVSS Or InStr(sCap, "SOURCESAFE") > 0, lDepth + 1)
                If Not itm Is Nothing Then
                    Set FindDiffItem = itm
                    Exit Function
                End If
            End If
        ElseIf bInVSS And InStr(sCap, "DIFFERENCE") > 0 Then
            Set FindDiffItem = c
            Exit Function
        End If
    Next
End Function
