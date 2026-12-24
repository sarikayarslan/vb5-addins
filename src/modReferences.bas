Attribute VB_Name = "modReferences"
'==============================================================
' VB5Tools - Procedure Callers / Find References.
' Lists every line in the active project that uses the name
' under the cursor (comments and string contents are ignored).
'==============================================================
Option Explicit

Public Sub FindReferences()
    Dim cp As VBIDE.CodePane, prj As VBIDE.VBProject, comp As VBIDE.VBComponent
    Dim cm As VBIDE.CodeModule
    Dim sName As String, sNameU As String, sReport As String, sSection As String
    Dim L() As String, n As Long, i As Long, nDecl As Long
    Dim pname As String, pk As vbext_ProcKind, sWhere As String, sMark As String
    Dim nHits As Long, nMods As Long, sQual As String
    Dim u As String, sProcU As String, bUses As Boolean, bEvents As Boolean

    Set cp = gVBInst.ActiveCodePane
    If cp Is Nothing Then
        MsgBox "Open a code window and place the cursor on a name.", vbInformation, APP_TITLE
        Exit Sub
    End If
    sName = NameAtCursor(cp, sQual)
    If Len(sName) = 0 Then
        MsgBox "Place the cursor on a procedure or variable name.", vbInformation, APP_TITLE
        Exit Sub
    End If
    sNameU = UCase$(sName)
    Set prj = gVBInst.ActiveVBProject

    For Each comp In prj.VBComponents
        Set cm = Nothing
        On Error Resume Next
        Set cm = comp.CodeModule
        On Error GoTo 0
        If Not cm Is Nothing Then
            n = LoadLines(cm, L)
            nDecl = cm.CountOfDeclarationLines
            sSection = ""
            ' Name_Xxx procedures belong to the name if it is a control here,
            ' a WithEvents variable or an implemented interface
            bEvents = (Len(ControlClass(comp, sNameU)) > 0)
            For i = 1 To n
                u = UCase$(CodePart(L(i)))
                sMark = ""
                bUses = (CountWord(u, sNameU) > 0)
                If i <= nDecl Then
                    If bUses And (StartsWithWord(u, "IMPLEMENTS") Or CountWord(u, "WITHEVENTS") > 0) Then bEvents = True
                Else
                    sProcU = DeclaredProc(u)
                    If sProcU = sNameU Then
                        sMark = "* definition  "
                    ElseIf bEvents And Left$(sProcU, Len(sNameU) + 1) = sNameU & "_" Then
                        sMark = "* event  "
                        bUses = True
                    End If
                End If
                If bUses Then
                    If i <= nDecl Then
                        sWhere = "(Declarations)"
                    Else
                        pname = cm.ProcOfLine(i, pk)
                        sWhere = pname
                    End If
                    sSection = sSection & "  Line " & PadRight(CStr(i), 6) & PadRight("[" & sWhere & "]", 32) & _
                               sMark & TrimWS(L(i)) & vbCrLf
                    nHits = nHits + 1
                End If
            Next
            If Len(sSection) > 0 Then
                sReport = sReport & "== " & comp.Name & " ==" & vbCrLf & sSection & vbCrLf
                nMods = nMods + 1
            End If
        End If
    Next

    If nHits = 0 Then sReport = "No references found." & vbCrLf
    sReport = "VB5Tools - references to '" & sName & "'" & vbCrLf & _
              "Project : " & prj.Name & vbCrLf & _
              "Found   : " & nHits & " line(s) in " & nMods & " module(s)" & vbCrLf & _
              "Note    : matched by name, so members of other objects with the same" & vbCrLf & _
              "          name (for example .Caption) are listed too." & vbCrLf & _
              String$(60, "-") & vbCrLf & vbCrLf & sReport
    ShowReport "References", sReport
End Sub

' Selected text if a single-line selection exists, otherwise the identifier under the cursor.
' sQual receives the object before a dot ("frmMain" for frmMain.Foo), "" if there is
' no dot, or "." if the object is not a plain name (.Foo, a.b.Foo, x(1).Foo).
Public Function NameAtCursor(cp As VBIDE.CodePane, sQual As String) As String
    Dim sl As Long, sc As Long, el As Long, ec As Long, s As String, a As Long, b As Long, q As Long

    sQual = ""
    cp.GetSelection sl, sc, el, ec
    s = cp.CodeModule.Lines(sl, 1)

    If sl = el And ec > sc Then
        a = sc
        NameAtCursor = FirstIdent(Mid$(s, sc, ec - sc))
    Else
        ' cursor sits before character sc; walk left and right over word characters
        a = sc
        Do While a > 1
            If Not IsWordChar(Mid$(s, a - 1, 1)) Then Exit Do
            a = a - 1
        Loop
        b = sc
        Do While b <= Len(s)
            If Not IsWordChar(Mid$(s, b, 1)) Then Exit Do
            b = b + 1
        Loop
        If b > a Then NameAtCursor = Mid$(s, a, b - a)
    End If

    ' qualifier: identifier right before a "."
    If a > 1 Then
        If Mid$(s, a - 1, 1) = "." Then
            q = a - 1
            Do While q > 1
                If Not IsWordChar(Mid$(s, q - 1, 1)) Then Exit Do
                q = q - 1
            Loop
            sQual = Mid$(s, q, a - 1 - q)
            If Len(sQual) = 0 Then
                sQual = "."
            ElseIf q > 1 Then
                If Mid$(s, q - 1, 1) = "." Then sQual = "."
            End If
        End If
    End If
End Function

Private Function PadRight(ByVal s As String, ByVal w As Long) As String
    If Len(s) < w Then s = s & Space$(w - Len(s))
    PadRight = s & " "
End Function
