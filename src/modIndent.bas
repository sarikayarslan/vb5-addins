Attribute VB_Name = "modIndent"
'==============================================================
' VB5Tools - code indenter (procedure / module / project)
'==============================================================
Option Explicit

Private mStack() As String      ' open blocks: PROC IF FOR DO WHILE WITH SELECT CASE TYPE ENUM
Private mSP As Long

Public Sub IndentProcedure()
    Dim cp As VBIDE.CodePane, cm As VBIDE.CodeModule, L() As String
    Dim sl As Long, sc As Long, el As Long, ec As Long
    Dim pname As String, pk As vbext_ProcKind
    Dim startL As Long, bodyL As Long, declEnd As Long, endL As Long

    Set cp = gVBInst.ActiveCodePane
    If cp Is Nothing Then
        MsgBox "Open a code window first.", vbInformation, APP_TITLE
        Exit Sub
    End If
    Set cm = cp.CodeModule
    If LoadLines(cm, L) = 0 Then Exit Sub

    cp.GetSelection sl, sc, el, ec
    If Not GetProcAt(cm, L, sl, pname, pk, startL, bodyL, declEnd, endL) Then
        MsgBox "Place the cursor inside a procedure.", vbInformation, APP_TITLE
        Exit Sub
    End If
    ApplyIndent cm, L, startL, endL
End Sub

Public Sub IndentCurrentModule()
    Dim cp As VBIDE.CodePane
    Set cp = gVBInst.ActiveCodePane
    If cp Is Nothing Then
        MsgBox "Open a code window first.", vbInformation, APP_TITLE
        Exit Sub
    End If
    IndentModule cp.CodeModule
End Sub

Public Sub IndentProject()
    Dim comp As VBIDE.VBComponent, cm As VBIDE.CodeModule, nMods As Long, nLines As Long

    If gVBInst.ActiveVBProject Is Nothing Then Exit Sub
    If MsgBox("Indent every module of project '" & gVBInst.ActiveVBProject.Name & "'?", _
              vbQuestion + vbYesNo, APP_TITLE) = vbNo Then Exit Sub

    For Each comp In gVBInst.ActiveVBProject.VBComponents
        Set cm = Nothing
        On Error Resume Next
        Set cm = comp.CodeModule
        On Error GoTo 0
        If Not cm Is Nothing Then
            nLines = nLines + IndentModule(cm)
            nMods = nMods + 1
        End If
    Next
    MsgBox nMods & " module(s) processed, " & nLines & " line(s) changed.", vbInformation, APP_TITLE
End Sub

Private Function IndentModule(cm As VBIDE.CodeModule) As Long
    Dim L() As String, n As Long
    n = LoadLines(cm, L)
    If n > 0 Then IndentModule = ApplyIndent(cm, L, 1, n)
End Function

' Re-indents L(lo..hi) and writes back only the lines that changed
Private Function ApplyIndent(cm As VBIDE.CodeModule, L() As String, ByVal lo As Long, ByVal hi As Long) As Long
    Dim orig() As String, i As Long, nChanged As Long
    ReDim orig(lo To hi)
    For i = lo To hi
        orig(i) = L(i)
    Next
    IndentRange L, lo, hi
    For i = lo To hi
        If L(i) <> orig(i) Then
            cm.ReplaceLine i, L(i)
            nChanged = nChanged + 1
        End If
    Next
    ApplyIndent = nChanged
End Function

Public Sub IndentRange(L() As String, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, k As Long, w As Long, bFixedCont As Boolean
    Dim sCode As String, sLogical As String, sNum As String
    Dim lvl As Long, oldInd As Long, newInd As Long, ind As Long

    w = IniReadLong("Indent", "Width", 4)
    If w < 0 Then w = 0
    bFixedCont = (IniReadLong("Indent", "FixedContinuation", 0) = 1)
    ReDim mStack(31)
    mSP = 0

    i = lo
    Do While i <= hi
        sCode = CodePart(L(i))
        sLogical = LogicalCode(L, i, hi, j)
        ' a comment ending in " _" swallows the next line
        If CommentContinues(L(j)) Then
            Do While j < hi
                j = j + 1
                If Right$(TrimWS(L(j)), 2) <> " _" Then Exit Do
            Loop
        End If

        oldInd = Len(L(i)) - Len(LTrimWS(L(i)))
        If Len(TrimWS(L(i))) = 0 Then
            L(i) = ""
            newInd = 0
        ElseIf Len(sCode) = 0 Then
            ' comment-only line: current level
            newInd = mSP * w
            L(i) = Space$(newInd) & TrimWS(L(i))
        ElseIf IsLabel(sCode) Then
            newInd = 0
            L(i) = TrimWS(L(i))
        ElseIf IsNumeric(Left$(sCode, 1)) Then
            ' line number: keep it in column 1, indent the statement
            sNum = FirstIdent(sCode)
            lvl = Classify(Mid$(sLogical, Len(sNum) + 1))
            newInd = IMax(lvl * w, Len(sNum) + 1)
            L(i) = sNum & Space$(newInd - Len(sNum)) & TrimWS(Mid$(TrimWS(L(i)), Len(sNum) + 1))
        Else
            lvl = Classify(sLogical)
            newInd = lvl * w
            L(i) = Space$(newInd) & TrimWS(L(i))
        End If

        ' continuation lines
        For k = i + 1 To j
            If bFixedCont Then
                ind = newInd + w
            Else
                ind = IMax(0, Len(L(k)) - Len(LTrimWS(L(k))) + (newInd - oldInd))
            End If
            L(k) = Space$(ind) & TrimWS(L(k))
        Next
        i = j + 1
    Loop
End Sub

' Returns the indent level of a logical line and updates the block stack.
' Every ":"-separated statement counts, so "For ...: x: Next" is balanced.
Private Function Classify(ByVal sLogical As String) As Long
    Dim p As Long, lvl As Long, bRest As Boolean, sStmt As String
    Do
        p = StatementEnd(sLogical)
        If p = 0 Then
            sStmt = sLogical
        Else
            sStmt = Left$(sLogical, p - 1)
        End If
        lvl = ClassifyStatement(sStmt, p > 0)
        If Not bRest Then Classify = lvl
        bRest = True
        If p = 0 Then Exit Do
        ' the rest of a single-line If belongs to that If
        If StartsWithWord(UCase$(TrimWS(sStmt)), "IF") Then Exit Do
        sLogical = Mid$(sLogical, p + 1)
    Loop
End Function

' Position of the ":" that ends the first statement (":=" does not count), or 0
Private Function StatementEnd(ByVal s As String) As Long
    Dim p As Long
    p = InStr(1, s, ":")
    Do While p > 0
        If Mid$(s, p + 1, 1) <> "=" Then Exit Do
        p = InStr(p + 1, s, ":")
    Loop
    StatementEnd = p
End Function

Private Function ClassifyStatement(ByVal sStmt As String, ByVal bMore As Boolean) As Long
    Dim u As String, i As Long, n As Long

    u = UCase$(TrimWS(sStmt))
    ClassifyStatement = mSP
    If Len(u) = 0 Then Exit Function
    If Left$(u, 1) = "#" Then Exit Function

    ' members of a Type/Enum may be named like keywords ("Type As Long")
    If TopKind() = "TYPE" Or TopKind() = "ENUM" Then
        If StartsWithWord(u, "END " & TopKind()) Then PopTo TopKind()
        ClassifyStatement = mSP
        Exit Function
    End If
    u = StripModifiers(u)

    If StartsWithWord(u, "END") Then
        If StartsWithWord(u, "END SUB") Or StartsWithWord(u, "END FUNCTION") Or StartsWithWord(u, "END PROPERTY") Then
            PopTo "PROC"
        ElseIf StartsWithWord(u, "END IF") Then
            PopTo "IF"
        ElseIf StartsWithWord(u, "END SELECT") Then
            PopTo "SELECT"
        ElseIf StartsWithWord(u, "END WITH") Then
            PopTo "WITH"
        ElseIf StartsWithWord(u, "END TYPE") Then
            PopTo "TYPE"
        ElseIf StartsWithWord(u, "END ENUM") Then
            PopTo "ENUM"
        End If
        ClassifyStatement = mSP
    ElseIf StartsWithWord(u, "NEXT") Then
        n = 1
        For i = 1 To Len(u)
            If Mid$(u, i, 1) = "," Then n = n + 1
        Next
        For i = 1 To n
            PopTo "FOR"
        Next
        ClassifyStatement = mSP
    ElseIf StartsWithWord(u, "LOOP") Then
        PopTo "DO"
        ClassifyStatement = mSP
    ElseIf StartsWithWord(u, "WEND") Then
        PopTo "WHILE"
        ClassifyStatement = mSP
    ElseIf StartsWithWord(u, "ELSEIF") Or StartsWithWord(u, "ELSE") Then
        If TopKind() = "IF" Then ClassifyStatement = mSP - 1
    ElseIf StartsWithWord(u, "CASE") Then
        If TopKind() = "CASE" Then mSP = mSP - 1
        ClassifyStatement = mSP
        Push "CASE"
    ElseIf StartsWithWord(u, "SELECT") Then
        Push "SELECT"
    ElseIf StartsWithWord(u, "SUB") Or StartsWithWord(u, "FUNCTION") Or StartsWithWord(u, "PROPERTY") Then
        Push "PROC"
    ElseIf StartsWithWord(u, "TYPE") Then
        Push "TYPE"
    ElseIf StartsWithWord(u, "ENUM") Then
        Push "ENUM"
    ElseIf StartsWithWord(u, "IF") Then
        If EndsWithWord(u, "THEN") And Not bMore Then Push "IF"     ' block If only
    ElseIf StartsWithWord(u, "FOR") Then
        Push "FOR"
    ElseIf StartsWithWord(u, "DO") Then
        Push "DO"
    ElseIf StartsWithWord(u, "WHILE") Then
        Push "WHILE"
    ElseIf StartsWithWord(u, "WITH") Then
        Push "WITH"
    End If
End Function

Private Function IsLabel(ByVal sCode As String) As Boolean
    Dim sId As String
    If Right$(sCode, 1) <> ":" Then Exit Function
    sId = FirstIdent(sCode)
    If Len(sId) = 0 Or Len(sId) <> Len(sCode) - 1 Then Exit Function
    If IsNumeric(Left$(sId, 1)) Then Exit Function
    Select Case UCase$(sId)
    Case "ELSE", "LOOP", "WEND", "NEXT", "DO", "END", "RESUME", "RETURN", "STOP", "BEEP"
        Exit Function
    End Select
    IsLabel = True
End Function

Private Sub Push(ByVal sKind As String)
    If mSP > UBound(mStack) Then ReDim Preserve mStack(mSP * 2)
    mStack(mSP) = sKind
    mSP = mSP + 1
End Sub

Private Function TopKind() As String
    If mSP > 0 Then TopKind = mStack(mSP - 1)
End Function

' Pops up to and including the nearest block of the given kind.
' Unmatched closers are ignored so broken code does not wreck the layout.
Private Sub PopTo(ByVal sKind As String)
    Dim i As Long
    For i = mSP - 1 To 0 Step -1
        If mStack(i) = sKind Then
            mSP = i
            Exit Sub
        End If
    Next
End Sub
