Attribute VB_Name = "modErrorHandler"
'==============================================================
' VB5Tools - inserts the error handler template into the
' procedure under the cursor. Template: ErrorTemplate.txt
'==============================================================
Option Explicit

Public Sub InsertErrorHandler()
    Dim cp As VBIDE.CodePane, cm As VBIDE.CodeModule
    Dim L() As String, n As Long, i As Long
    Dim sl As Long, sc As Long, el As Long, ec As Long
    Dim pname As String, pk As vbext_ProcKind
    Dim startL As Long, bodyL As Long, declEnd As Long, endL As Long
    Dim sKind As String, sTop As String, sBottom As String, bHas As Boolean

    Set cp = gVBInst.ActiveCodePane
    If cp Is Nothing Then
        MsgBox "Open a code window first.", vbInformation, APP_TITLE
        Exit Sub
    End If
    Set cm = cp.CodeModule
    n = LoadLines(cm, L)
    If n = 0 Then Exit Sub

    cp.GetSelection sl, sc, el, ec
    If Not GetProcAt(cm, L, sl, pname, pk, startL, bodyL, declEnd, endL) Then
        MsgBox "Place the cursor inside a procedure.", vbInformation, APP_TITLE
        Exit Sub
    End If

    For i = declEnd + 1 To endL - 1
        If InStr(1, CodePart(L(i)), "On Error GoTo", vbTextCompare) > 0 Then
            bHas = True
            Exit For
        End If
    Next
    If bHas Then
        If MsgBox("'" & pname & "' already contains On Error GoTo." & vbCrLf & _
                  "Insert the template anyway?", vbQuestion + vbYesNo + vbDefaultButton2, APP_TITLE) = vbNo Then Exit Sub
    End If

    sKind = ProcKindWord(StripModifiers(UCase$(CodePart(L(bodyL)))))
    EnsureSettingsFiles
    If Not SettingsFileOK(TemplatePath()) Then Exit Sub
    LoadTemplate sTop, sBottom
    If Len(sTop) = 0 And Len(sBottom) = 0 Then
        MsgBox "The template has no text under [TOP] or [BOTTOM]:" & vbCrLf & TemplatePath(), vbExclamation, APP_TITLE
        Exit Sub
    End If
    sTop = FillPlaceholders(sTop, pname, sKind, cm.Parent.Name)
    sBottom = FillPlaceholders(sBottom, pname, sKind, cm.Parent.Name)

    ' bottom first, so declEnd stays valid
    If Len(sBottom) > 0 Then cm.InsertLines endL, sBottom
    If Len(sTop) > 0 Then cm.InsertLines declEnd + 1, sTop
End Sub

Private Sub LoadTemplate(sTop As String, sBottom As String)
    Dim v As Variant, i As Long, ln As String, t As String, sect As String

    v = SplitStr(ReplaceAll(ReadTextFile(TemplatePath()), vbCrLf, vbLf), vbLf)
    For i = 0 To UBound(v)
        ln = v(i)
        t = UCase$(TrimWS(ln))
        If t = "[TOP]" Then
            sect = "TOP"
        ElseIf t = "[BOTTOM]" Then
            sect = "BOTTOM"
        ElseIf sect = "TOP" Then
            sTop = sTop & ln & vbCrLf
        ElseIf sect = "BOTTOM" Then
            sBottom = sBottom & ln & vbCrLf
        End If
    Next
    sTop = TrimNewlines(sTop)
    sBottom = TrimNewlines(sBottom)
End Sub

Private Function TrimNewlines(ByVal s As String) As String
    Do While Right$(s, 2) = vbCrLf
        s = Left$(s, Len(s) - 2)
    Loop
    TrimNewlines = s
End Function

Private Function FillPlaceholders(ByVal s As String, ByVal sProc As String, ByVal sKind As String, ByVal sModule As String) As String
    s = ReplaceAll(s, "{PROC}", sProc)
    s = ReplaceAll(s, "{KIND}", sKind)
    s = ReplaceAll(s, "{MODULE}", sModule)
    s = ReplaceAll(s, "{PROJECT}", gVBInst.ActiveVBProject.Name)
    FillPlaceholders = s
End Function
