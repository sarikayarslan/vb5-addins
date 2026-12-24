Attribute VB_Name = "modUtil"
'==============================================================
' VB5Tools - shared helpers.
' VB5 has no Split/Join/Replace/InStrRev, so simple versions
' live here.
'==============================================================
Option Explicit

Private Declare Function GetPrivateProfileString Lib "kernel32" Alias "GetPrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Private Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long

Private Const MAX_CHOICES As Long = 15       ' an InputBox prompt holds about 1024 characters

'==== Paths ===================================================

Public Function AddSlash(ByVal s As String) As String
    If Right$(s, 1) <> "\" Then s = s & "\"
    AddSlash = s
End Function

Public Function IniPath() As String
    IniPath = AddSlash(App.Path) & "VB5Tools.ini"
End Function

Public Function TemplatePath() As String
    TemplatePath = AddSlash(App.Path) & "ErrorTemplate.txt"
End Function

Public Function TempDir() As String
    Dim buf As String, n As Long
    buf = String$(260, 0)
    n = GetTempPath(Len(buf), buf)
    If n > 0 Then
        TempDir = AddSlash(Left$(buf, n))
    Else
        TempDir = AddSlash(App.Path)
    End If
End Function

'==== Settings ================================================

Public Function IniRead(ByVal sSection As String, ByVal sKey As String, ByVal sDef As String) As String
    Dim buf As String, n As Long
    buf = String$(1024, 0)
    n = GetPrivateProfileString(sSection, sKey, sDef, buf, Len(buf), IniPath())
    IniRead = TrimWS(Left$(buf, n))
End Function

Public Function IniReadLong(ByVal sSection As String, ByVal sKey As String, ByVal lDef As Long) As Long
    Dim s As String
    s = IniRead(sSection, sKey, CStr(lDef))
    If IsNumeric(s) Then
        IniReadLong = CLng(s)
    Else
        IniReadLong = lDef
    End If
End Function

'==== Files ===================================================

Public Function FileExists(ByVal p As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(p)) > 0)
End Function

Public Function ReadTextFile(ByVal p As String) As String
    Dim f As Integer, s As String
    f = FreeFile
    Open p For Binary Access Read As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f
    ReadTextFile = s
End Function

Public Sub WriteTextFile(ByVal p As String, ByVal s As String)
    Dim f As Integer
    f = FreeFile
    Open p For Output As #f
    Print #f, s;
    Close #f
End Sub

Public Sub OpenInNotepad(ByVal p As String)
    Shell "notepad.exe """ & p & """", vbNormalFocus
End Sub

Public Sub ShowReport(ByVal sName As String, ByVal sText As String)
    Dim p As String
    p = TempDir() & "VB5Tools_" & sName & ".txt"
    WriteTextFile p, sText
    OpenInNotepad p
End Sub

'==== Strings =================================================

Public Function IMax(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then IMax = a Else IMax = b
End Function

' Split replacement; returns a 0-based String array in a Variant
Public Function SplitStr(ByVal s As String, ByVal d As String) As Variant
    Dim parts() As String, n As Long, p As Long, start As Long
    ReDim parts(63)
    start = 1
    Do
        If n > UBound(parts) Then ReDim Preserve parts(n * 2)
        p = InStr(start, s, d)
        If p = 0 Then
            parts(n) = Mid$(s, start)
            Exit Do
        End If
        parts(n) = Mid$(s, start, p - start)
        start = p + Len(d)
        n = n + 1
    Loop
    ReDim Preserve parts(n)
    SplitStr = parts
End Function

' Join L(lo..hi) with CRLF (fast: one buffer, no repeated concatenation)
Public Function JoinRange(L() As String, ByVal lo As Long, ByVal hi As Long) As String
    Dim i As Long, total As Long, pos As Long, s As String
    If hi < lo Then Exit Function
    For i = lo To hi
        total = total + Len(L(i)) + 2
    Next
    s = Space$(total)
    pos = 1
    For i = lo To hi
        If Len(L(i)) > 0 Then Mid$(s, pos, Len(L(i))) = L(i)
        pos = pos + Len(L(i))
        Mid$(s, pos, 2) = vbCrLf
        pos = pos + 2
    Next
    JoinRange = s
End Function

' Replace replacement (case-insensitive)
Public Function ReplaceAll(ByVal s As String, ByVal sFind As String, ByVal sRepl As String) As String
    Dim p As Long, start As Long, out As String
    If Len(sFind) = 0 Then ReplaceAll = s: Exit Function
    start = 1
    p = InStr(start, s, sFind, vbTextCompare)
    Do While p > 0
        out = out & Mid$(s, start, p - start) & sRepl
        start = p + Len(sFind)
        p = InStr(start, s, sFind, vbTextCompare)
    Loop
    ReplaceAll = out & Mid$(s, start)
End Function

' Trim that also removes tabs
Public Function LTrimWS(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch <> " " And ch <> vbTab Then Exit For
    Next
    LTrimWS = Mid$(s, i)
End Function

Public Function TrimWS(ByVal s As String) As String
    Dim i As Long, ch As String
    s = LTrimWS(s)
    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        If ch <> " " And ch <> vbTab Then Exit For
    Next
    TrimWS = Left$(s, i)
End Function

Public Function IsWordChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    IsWordChar = (ch Like "[A-Za-z0-9_]") Or (AscW(ch) > 127)
End Function

' Leading identifier of s ("Foo" from "Foo As Long", "x" from "x$")
Public Function FirstIdent(ByVal s As String) As String
    Dim i As Long
    s = TrimWS(s)
    For i = 1 To Len(s)
        If Not IsWordChar(Mid$(s, i, 1)) Then Exit For
    Next
    FirstIdent = Left$(s, i - 1)
End Function

' True if u starts with keyword kw as a whole word (u and kw upper case)
Public Function StartsWithWord(ByVal u As String, ByVal kw As String) As Boolean
    If Left$(u, Len(kw)) <> kw Then Exit Function
    If Len(u) = Len(kw) Then
        StartsWithWord = True
    Else
        StartsWithWord = Not IsWordChar(Mid$(u, Len(kw) + 1, 1))
    End If
End Function

Public Function EndsWithWord(ByVal u As String, ByVal kw As String) As Boolean
    If Right$(u, Len(kw)) <> kw Then Exit Function
    If Len(u) = Len(kw) Then
        EndsWithWord = True
    Else
        EndsWithWord = Not IsWordChar(Mid$(u, Len(u) - Len(kw), 1))
    End If
End Function

' Removes Public/Private/Friend/Global and "Static" before Sub/Function/Property.
' u must be upper case and trimmed.
Public Function StripModifiers(ByVal u As String) As String
    Dim again As Boolean, nxt As String
    Do
        again = False
        If StartsWithWord(u, "PUBLIC") Then u = TrimWS(Mid$(u, 7)): again = True
        If StartsWithWord(u, "PRIVATE") Then u = TrimWS(Mid$(u, 8)): again = True
        If StartsWithWord(u, "FRIEND") Then u = TrimWS(Mid$(u, 7)): again = True
        If StartsWithWord(u, "GLOBAL") Then u = TrimWS(Mid$(u, 7)): again = True
        If StartsWithWord(u, "STATIC") Then
            nxt = TrimWS(Mid$(u, 7))
            If StartsWithWord(nxt, "SUB") Or StartsWithWord(nxt, "FUNCTION") Or StartsWithWord(nxt, "PROPERTY") Then
                u = nxt
                again = True
            End If
        End If
    Loop While again
    StripModifiers = u
End Function

' Code part of a physical line: comment removed, string contents blanked,
' trimmed. Keeps a trailing " _" continuation.
Public Function CodePart(ByVal s As String) As String
    Dim i As Long, ch As String, inQ As Boolean, cut As Long, t As String
    cut = Len(s) + 1
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf inQ Then
            Mid$(s, i, 1) = " "
        ElseIf ch = "'" Then
            cut = i
            Exit For
        End If
    Next
    s = TrimWS(Left$(s, cut - 1))
    t = UCase$(s)
    If t = "REM" Or Left$(t, 4) = "REM " Then s = ""
    CodePart = s
End Function

Public Function HasContinuation(ByVal code As String) As Boolean
    HasContinuation = (code = "_") Or (Right$(code, 2) = " _")
End Function

' Code of the logical line that starts at L(i): " _" continuations are joined.
' j receives its last physical line (never past hi).
Public Function LogicalCode(L() As String, ByVal i As Long, ByVal hi As Long, j As Long) As String
    Dim s As String
    s = CodePart(L(i))
    j = i
    Do While HasContinuation(s) And j < hi
        j = j + 1
        s = Left$(s, Len(s) - 1) & " " & CodePart(L(j))
    Loop
    LogicalCode = s
End Function

' True if the line ends in a comment that continues on the next line
Public Function CommentContinues(ByVal s As String) As Boolean
    Dim i As Long, ch As String, inQ As Boolean
    s = TrimWS(s)
    If Right$(s, 2) <> " _" Then Exit Function
    If UCase$(Left$(s, 4)) = "REM " Then
        CommentContinues = True
        Exit Function
    End If
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf ch = "'" And Not inQ Then
            CommentContinues = True
            Exit Function
        End If
    Next
End Function

' Position of the first whole-word sWord in sText, or 0 (pass both upper case)
Public Function WordPos(ByVal sText As String, ByVal sWord As String) As Long
    Dim p As Long, bStart As Boolean
    If Len(sWord) = 0 Then Exit Function
    p = InStr(1, sText, sWord, vbBinaryCompare)
    Do While p > 0
        bStart = True
        If p > 1 Then bStart = Not IsWordChar(Mid$(sText, p - 1, 1))
        If bStart And Not IsWordChar(Mid$(sText, p + Len(sWord), 1)) Then
            WordPos = p
            Exit Function
        End If
        p = InStr(p + 1, sText, sWord, vbBinaryCompare)
    Loop
End Function

' Name declared by a Sub/Function/Property line, or "". u = upper-case code.
Public Function DeclaredProc(ByVal u As String) As String
    u = StripModifiers(u)
    If StartsWithWord(u, "SUB") Or StartsWithWord(u, "FUNCTION") Then
        DeclaredProc = FirstIdent(Mid$(u, Len(FirstIdent(u)) + 1))
    ElseIf StartsWithWord(u, "PROPERTY") Then
        u = TrimWS(Mid$(u, 9))                                      ' Get/Let/Set
        DeclaredProc = FirstIdent(Mid$(u, Len(FirstIdent(u)) + 1))
    End If
End Function

' Type of sNameU in a declaration: "DIM A, F AS NEW FRMX" -> "FRMX" for F.
' "" if the declaration gives no type. Both arguments upper case.
Public Function TypeOfName(ByVal u As String, ByVal sNameU As String) As String
    Dim p As Long, depth As Long, ch As String, s As String
    p = WordPos(u, sNameU)
    If p = 0 Then Exit Function
    u = TrimWS(Mid$(u, p + Len(sNameU)))
    If Left$(u, 1) = "(" Then
        ' skip array bounds or parameters
        For p = 1 To Len(u)
            ch = Mid$(u, p, 1)
            If ch = "(" Then depth = depth + 1
            If ch = ")" Then depth = depth - 1
            If depth = 0 Then Exit For
        Next
        u = TrimWS(Mid$(u, p + 1))
    End If
    If Not StartsWithWord(u, "AS") Then Exit Function
    u = TrimWS(Mid$(u, 3))
    If StartsWithWord(u, "NEW") Then u = TrimWS(Mid$(u, 4))
    s = FirstIdent(u)
    ' keep a library prefix, so ADODB.Recordset is not taken for a project class
    Do While Len(s) > 0 And Mid$(u, Len(s) + 1, 1) = "."
        s = s & "." & FirstIdent(Mid$(u, Len(s) + 2))
        If Right$(s, 1) = "." Then Exit Do
    Loop
    TypeOfName = s
End Function

' Whole-word occurrences of word in text (binary compare: pass both upper case)
Public Function CountWord(sText As String, ByVal sWord As String) As Long
    Dim p As Long, n As Long, L As Long
    L = Len(sWord)
    If L = 0 Then Exit Function
    p = InStr(1, sText, sWord, vbBinaryCompare)
    Do While p > 0
        If p = 1 Then
            If Not IsWordChar(Mid$(sText, p + L, 1)) Then n = n + 1
        ElseIf Not IsWordChar(Mid$(sText, p - 1, 1)) Then
            If Not IsWordChar(Mid$(sText, p + L, 1)) Then n = n + 1
        End If
        p = InStr(p + L, sText, sWord, vbBinaryCompare)
    Loop
    CountWord = n
End Function

'==== Dialogs =================================================

' Lets the user pick an item by number; returns 0 if cancelled
Public Function PickFromList(ByVal sPrompt As String, cItems As Collection) As Long
    Dim i As Long, s As String, sAns As String
    For i = 1 To cItems.Count
        If i > MAX_CHOICES Then
            s = s & "(" & (cItems.Count - MAX_CHOICES) & " more not shown)" & vbCrLf
            Exit For
        End If
        s = s & i & ")  " & cItems(i) & vbCrLf
    Next
    sAns = TrimWS(InputBox(sPrompt & vbCrLf & "Type the number to go to:" & vbCrLf & vbCrLf & s, APP_TITLE, "1"))
    If Len(sAns) = 0 Or Len(sAns) > 4 Then Exit Function
    If Not IsNumeric(sAns) Then Exit Function
    i = CLng(sAns)
    If i >= 1 And i <= cItems.Count Then PickFromList = i
End Function

' Shows the designer of a component, or its code if it has none
Public Sub OpenDesigner(comp As VBIDE.VBComponent)
    On Error Resume Next
    comp.Activate
    If Err.Number <> 0 Then comp.CodeModule.CodePane.Show
End Sub

'==== Code modules ============================================

' Loads all lines of a module into L(1..n); returns n
Public Function LoadLines(cm As VBIDE.CodeModule, L() As String) As Long
    Dim n As Long, i As Long, v As Variant
    n = cm.CountOfLines
    If n = 0 Then Exit Function
    v = SplitStr(cm.Lines(1, n), vbCrLf)
    ReDim L(1 To n)
    For i = 1 To n
        If i - 1 <= UBound(v) Then L(i) = v(i - 1)
    Next
    LoadLines = n
End Function

' Finds the procedure that contains lineNo.
' declEnd = last line of the (possibly continued) declaration,
' endL    = the End Sub/Function/Property line.
Public Function GetProcAt(cm As VBIDE.CodeModule, L() As String, ByVal lineNo As Long, pname As String, pk As vbext_ProcKind, startL As Long, bodyL As Long, declEnd As Long, endL As Long) As Boolean
    Dim lastL As Long, i As Long, u As String

    pname = cm.ProcOfLine(lineNo, pk)
    If Len(pname) = 0 Then Exit Function

    startL = cm.ProcStartLine(pname, pk)
    bodyL = cm.ProcBodyLine(pname, pk)
    lastL = startL + cm.ProcCountLines(pname, pk) - 1
    If lastL > UBound(L) Then lastL = UBound(L)

    declEnd = bodyL
    Do While declEnd < lastL And HasContinuation(CodePart(L(declEnd)))
        declEnd = declEnd + 1
    Loop

    endL = 0
    For i = lastL To declEnd + 1 Step -1
        u = UCase$(CodePart(L(i)))
        If StartsWithWord(u, "END SUB") Or StartsWithWord(u, "END FUNCTION") Or StartsWithWord(u, "END PROPERTY") Then
            endL = i
            Exit For
        End If
    Next
    GetProcAt = (endL > 0)
End Function

' "Sub", "Function" or "Property" from an upper-case, modifier-free declaration
Public Function ProcKindWord(ByVal declU As String) As String
    If StartsWithWord(declU, "FUNCTION") Then
        ProcKindWord = "Function"
    ElseIf StartsWithWord(declU, "PROPERTY") Then
        ProcKindWord = "Property"
    Else
        ProcKindWord = "Sub"
    End If
End Function
