Attribute VB_Name = "modGoto"
'==============================================================
' VB5Tools - Go to Definition.
' Jumps to where the name under the cursor is declared.
' Foo      : locals/parameters, current module and its controls, then
'            what other modules make visible everywhere.
' frmX.Foo : only that component. For a variable (f.Foo) its declared
'            type decides; As Object/Form lists every match.
'==============================================================
Option Explicit

Private Const MAX_CHOICES As Long = 15

Private mHits As Collection     ' items: Array(componentName, line, description)

Public Sub GoToDefinition()
    Dim cp As VBIDE.CodePane, cm As VBIDE.CodeModule, prj As VBIDE.VBProject
    Dim sName As String, sNameU As String, sQual As String, sCur As String, sType As String
    Dim sl As Long, sc As Long, el As Long, ec As Long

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
    Set cm = cp.CodeModule
    sCur = cm.Parent.Name
    Set prj = gVBInst.ActiveVBProject
    Set mHits = New Collection

    cp.GetSelection sl, sc, el, ec

    If UCase$(sQual) = "ME" Then sQual = sCur
    If Len(sQual) = 0 Then
        FindUnqualified prj, cm, sNameU, sl
        If mHits.Count = 0 And ComponentExists(prj, sName) Then AddHit sName, 0, "component"
    ElseIf ComponentExists(prj, sQual) Then
        SearchComponent prj, sQual, sNameU, sCur
    Else
        sType = QualifierType(prj, cm, UCase$(sQual), sl)
        Select Case sType
        Case "", "OBJECT", "VARIANT", "FORM", "MDIFORM", "CONTROL"
            SearchEverywhere prj, sNameU            ' type unknown: offer all matches
        Case Else
            If ComponentExists(prj, sType) Then SearchComponent prj, sType, sNameU, sCur
        End Select
    End If

    ShowResult prj, sName
End Sub

'---- search scopes -------------------------------------------

' A name without a qualifier, following VB's own scope rules
Private Sub FindUnqualified(prj As VBIDE.VBProject, cm As VBIDE.CodeModule, ByVal sNameU As String, ByVal lineNo As Long)
    Dim comp As VBIDE.VBComponent, other As VBIDE.CodeModule, L() As String
    Dim pname As String, pk As vbext_ProcKind, startL As Long, bodyL As Long, declEnd As Long, endL As Long

    If LoadLines(cm, L) > 0 Then
        If GetProcAt(cm, L, lineNo, pname, pk, startL, bodyL, declEnd, endL) Then
            SearchLocals cm.Parent.Name, L, bodyL, declEnd, endL, sNameU
        End If
    End If
    If mHits.Count = 0 Then SearchModule cm, sNameU, False, False
    If mHits.Count = 0 Then SearchControls cm.Parent, sNameU
    If mHits.Count > 0 Then Exit Sub

    ' Public members of forms and classes need a qualifier, their Types/Enums do not
    For Each comp In prj.VBComponents
        If UCase$(comp.Name) <> UCase$(cm.Parent.Name) Then
            Set other = ModuleOf(comp)
            If Not other Is Nothing Then SearchModule other, sNameU, True, (comp.Type <> CT_STDMODULE)
        End If
    Next
End Sub

Private Sub SearchComponent(prj As VBIDE.VBProject, ByVal sComp As String, ByVal sNameU As String, ByVal sCur As String)
    Dim comp As VBIDE.VBComponent, cm As VBIDE.CodeModule
    Set comp = prj.VBComponents(sComp)
    Set cm = ModuleOf(comp)
    If Not cm Is Nothing Then SearchModule cm, sNameU, (UCase$(sComp) <> UCase$(sCur)), False
    If mHits.Count = 0 Then SearchControls comp, sNameU
End Sub

Private Sub SearchEverywhere(prj As VBIDE.VBProject, ByVal sNameU As String)
    Dim comp As VBIDE.VBComponent, cm As VBIDE.CodeModule
    For Each comp In prj.VBComponents
        Set cm = ModuleOf(comp)
        If Not cm Is Nothing Then SearchModule cm, sNameU, True, False
    Next
End Sub

' Declared type (upper case) of the variable or control before the dot, or ""
Private Function QualifierType(prj As VBIDE.VBProject, cm As VBIDE.CodeModule, ByVal sQualU As String, ByVal lineNo As Long) As String
    Dim h As Variant, comp As VBIDE.VBComponent, L() As String, n As Long, j As Long

    FindUnqualified prj, cm, sQualU, lineNo
    If mHits.Count > 0 Then
        h = mHits(1)
        Set comp = prj.VBComponents(CStr(h(0)))
        If h(1) = 0 Then
            QualifierType = UCase$(ControlClass(comp, sQualU))
        Else
            n = LoadLines(comp.CodeModule, L)
            QualifierType = TypeOfName(UCase$(LogicalCode(L, CLng(h(1)), n, j)), sQualU)
        End If
    End If
    Set mHits = New Collection
End Function

Private Function ModuleOf(comp As VBIDE.VBComponent) As VBIDE.CodeModule
    On Error Resume Next        ' resource files etc. have no code module
    Set ModuleOf = comp.CodeModule
End Function

'---- result handling -----------------------------------------

Private Sub AddHit(ByVal sComp As String, ByVal lineNo As Long, ByVal sDesc As String)
    mHits.Add Array(sComp, lineNo, sDesc)
End Sub

Private Sub ShowResult(prj As VBIDE.VBProject, ByVal sName As String)
    Dim i As Long, s As String, sAns As String, h As Variant

    If mHits.Count = 0 Then
        MsgBox "No definition of '" & sName & "' found in this project." & vbCrLf & _
               "It may come from VB itself, a reference or a control library.", vbInformation, APP_TITLE
        Exit Sub
    End If

    If mHits.Count = 1 Then
        GoToHit prj, mHits(1), sName
        Exit Sub
    End If

    For i = 1 To mHits.Count
        If i > MAX_CHOICES Then
            s = s & "(" & (mHits.Count - MAX_CHOICES) & " more not shown)" & vbCrLf
            Exit For
        End If
        h = mHits(i)
        s = s & i & ")  " & h(0) & IIf(h(1) > 0, "  line " & h(1), "") & "  -  " & h(2) & vbCrLf
    Next
    sAns = InputBox("'" & sName & "' is defined in more than one place." & vbCrLf & _
                    "Type the number to go to:" & vbCrLf & vbCrLf & s, APP_TITLE, "1")
    If Len(sAns) = 0 Then Exit Sub
    If Not IsNumeric(sAns) Then Exit Sub
    i = CLng(sAns)
    If i >= 1 And i <= mHits.Count Then GoToHit prj, mHits(i), sName
End Sub

Private Sub GoToHit(prj As VBIDE.VBProject, h As Variant, ByVal sName As String)
    Dim comp As VBIDE.VBComponent, cm As VBIDE.CodeModule, lineNo As Long, col As Long, sNameU As String

    Set comp = prj.VBComponents(CStr(h(0)))
    lineNo = h(1)
    If lineNo <= 0 Then
        ' component or control: show its designer if it has one, else its code
        On Error Resume Next
        comp.Activate
        If Err.Number <> 0 Then comp.CodeModule.CodePane.Show
        Exit Sub
    End If

    sNameU = UCase$(sName)
    Set cm = comp.CodeModule
    cm.CodePane.Show
    col = WordPos(UCase$(cm.Lines(lineNo, 1)), sNameU)
    ' the name may be on a continuation line of the declaration
    Do While col = 0 And lineNo < cm.CountOfLines
        If Not HasContinuation(CodePart(cm.Lines(lineNo, 1))) Then Exit Do
        lineNo = lineNo + 1
        col = WordPos(UCase$(cm.Lines(lineNo, 1)), sNameU)
    Loop
    If col = 0 Then
        lineNo = h(1)
        col = 1
    End If
    cm.CodePane.TopLine = IMax(1, lineNo - 3)
    cm.CodePane.SetSelection lineNo, col, lineNo, col + Len(sName)
End Sub

'---- searching -----------------------------------------------

Private Function ComponentExists(prj As VBIDE.VBProject, ByVal sName As String) As Boolean
    Dim comp As VBIDE.VBComponent
    On Error Resume Next
    Set comp = prj.VBComponents(sName)
    ComponentExists = Not (comp Is Nothing)
End Function

Private Sub CheckName(ByVal sFound As String, ByVal sNameU As String, ByVal sComp As String, ByVal lineNo As Long, ByVal sDesc As String)
    If Len(sFound) > 0 Then
        If UCase$(sFound) = sNameU Then AddHit sComp, lineNo, sDesc
    End If
End Sub

' Parameters (declaration lines bodyL..declEnd) and Dim/Static/Const in the body
Private Sub SearchLocals(ByVal sComp As String, L() As String, ByVal bodyL As Long, ByVal declEnd As Long, ByVal endL As Long, ByVal sNameU As String)
    Dim i As Long, j As Long, sDecl As String, sCode As String, u As String, p As Long, depth As Long
    Dim ch As String, sPiece As String, nm As Variant, w As String

    ' parameters: text between the first "(" and its matching ")"
    For i = bodyL To declEnd
        sCode = CodePart(L(i))
        If HasContinuation(sCode) Then sCode = Left$(sCode, Len(sCode) - 1)
        sDecl = sDecl & " " & sCode
    Next
    p = InStr(sDecl, "(")
    If p > 0 Then
        For p = p + 1 To Len(sDecl)
            ch = Mid$(sDecl, p, 1)
            If ch = "(" Then depth = depth + 1
            If ch = ")" Then depth = depth - 1
            If depth < 0 Or (depth = 0 And ch = ",") Then
                ' drop Optional/ByVal/ByRef/ParamArray
                sPiece = TrimWS(sPiece)
                Do
                    w = UCase$(FirstIdent(sPiece))
                    If w = "OPTIONAL" Or w = "BYVAL" Or w = "BYREF" Or w = "PARAMARRAY" Then
                        sPiece = TrimWS(Mid$(sPiece, Len(w) + 1))
                    Else
                        Exit Do
                    End If
                Loop
                CheckName FirstIdent(sPiece), sNameU, sComp, bodyL, "Parameter"
                sPiece = ""
                If depth < 0 Then Exit For
            Else
                sPiece = sPiece & ch
            End If
        Next
    End If

    ' local declarations
    For i = declEnd + 1 To endL
        sCode = LogicalCode(L, i, endL, j)
        u = UCase$(sCode)
        If StartsWithWord(u, "DIM") Or StartsWithWord(u, "STATIC") Or StartsWithWord(u, "CONST") Then
            For Each nm In DeclNames(Mid$(sCode, Len(FirstIdent(sCode)) + 1))
                CheckName CStr(nm), sNameU, sComp, i, "Local " & LCase$(FirstIdent(u))
            Next
        End If
    Next
End Sub

' Declarations section and procedures of one module.
' bOther: not the current module, so Private members are skipped.
' bTypesOnly: look only for Type/Enum names and Enum members.
Private Sub SearchModule(cm As VBIDE.CodeModule, ByVal sNameU As String, ByVal bOther As Boolean, ByVal bTypesOnly As Boolean)
    Dim L() As String, n As Long, i As Long, j As Long, nDecl As Long, sComp As String
    Dim sCode As String, u As String, u2 As String, sRest As String, r As String
    Dim bPrivate As Boolean, sBlock As String, bSkipBlock As Boolean, nm As Variant
    Dim lineNo As Long, pname As String, pk As vbext_ProcKind, startL As Long, cnt As Long, bodyL As Long
    Dim sLastProp As String

    n = LoadLines(cm, L)
    If n = 0 Then Exit Sub
    sComp = cm.Parent.Name
    nDecl = cm.CountOfDeclarationLines
    If nDecl > n Then nDecl = n

    For i = 1 To nDecl
        sCode = LogicalCode(L, i, nDecl, j)
        u = UCase$(sCode)
        If Len(sBlock) > 0 Then
            If StartsWithWord(u, "END " & sBlock) Then
                sBlock = ""
            ElseIf sBlock = "ENUM" And Not bSkipBlock Then
                CheckName FirstIdent(sCode), sNameU, sComp, i, "Enum member"
            End If
        ElseIf Len(u) > 0 Then
            bPrivate = StartsWithWord(u, "PRIVATE") Or StartsWithWord(u, "DIM")
            u2 = StripModifiers(u)
            sRest = Right$(sCode, Len(u2))
            If StartsWithWord(u2, "DIM") Then
                sRest = TrimWS(Mid$(sRest, 4))
                u2 = UCase$(sRest)
            End If

            If StartsWithWord(u2, "TYPE") Or StartsWithWord(u2, "ENUM") Then
                sBlock = FirstIdent(u2)
                bSkipBlock = (bOther And bPrivate)
                If Not bSkipBlock Then CheckName FirstIdent(Mid$(sRest, Len(sBlock) + 1)), sNameU, sComp, i, LCase$(sBlock)
            ElseIf bTypesOnly Or (bOther And bPrivate) Then
                ' not visible from the current module
            ElseIf StartsWithWord(u2, "DECLARE") Then
                r = TrimWS(Mid$(sRest, 8))
                r = TrimWS(Mid$(r, Len(FirstIdent(r)) + 1))
                CheckName FirstIdent(r), sNameU, sComp, i, "API declaration"
            ElseIf StartsWithWord(u2, "CONST") Then
                For Each nm In DeclNames(Mid$(sRest, 6))
                    CheckName CStr(nm), sNameU, sComp, i, "Constant"
                Next
            ElseIf StartsWithWord(u2, "EVENT") Then
                CheckName FirstIdent(Mid$(sRest, 6)), sNameU, sComp, i, "Event"
            ElseIf StartsWithWord(u2, "WITHEVENTS") Then
                CheckName FirstIdent(Mid$(sRest, 11)), sNameU, sComp, i, "Variable (WithEvents)"
            ElseIf u2 <> u Or StartsWithWord(u, "DIM") Then
                For Each nm In DeclNames(sRest)
                    CheckName CStr(nm), sNameU, sComp, i, "Variable"
                Next
            End If
        End If
    Next

    If bTypesOnly Then Exit Sub
    lineNo = nDecl + 1
    Do While lineNo <= n
        pname = cm.ProcOfLine(lineNo, pk)
        If Len(pname) = 0 Then
            lineNo = lineNo + 1
        Else
            startL = cm.ProcStartLine(pname, pk)
            cnt = cm.ProcCountLines(pname, pk)
            bodyL = cm.ProcBodyLine(pname, pk)
            If UCase$(pname) = sNameU And UCase$(pname) <> sLastProp Then
                If Not (bOther And StartsWithWord(UCase$(CodePart(L(bodyL))), "PRIVATE")) Then
                    AddHit sComp, bodyL, ProcDesc(pk, L(bodyL))
                    ' Property Get/Let/Set share a name: list it once
                    If pk <> vbext_pk_Proc Then sLastProp = UCase$(pname)
                End If
            End If
            If startL + cnt > lineNo Then
                lineNo = startL + cnt
            Else
                lineNo = lineNo + 1
            End If
        End If
    Loop
End Sub

Private Function ProcDesc(ByVal pk As vbext_ProcKind, ByVal sDeclLine As String) As String
    Select Case pk
    Case vbext_pk_Get: ProcDesc = "Property Get"
    Case vbext_pk_Let: ProcDesc = "Property Let"
    Case vbext_pk_Set: ProcDesc = "Property Set"
    Case Else: ProcDesc = ProcKindWord(StripModifiers(UCase$(CodePart(sDeclLine))))
    End Select
End Function

' Class name of a control on a form / user control / property page / user document, or ""
Public Function ControlClass(comp As VBIDE.VBComponent, ByVal sNameU As String) As String
    Dim des As Object, ctl As Object, sFound As String
    On Error Resume Next
    Set des = comp.Designer
    If des Is Nothing Then Exit Function
    For Each ctl In des.VBControls
        sFound = ""
        sFound = ctl.Properties("Name").Value
        If UCase$(sFound) = sNameU Then
            ControlClass = "control"            ' in case ClassName fails
            ControlClass = ctl.ClassName
            Exit Function
        End If
    Next
End Function

Private Sub SearchControls(comp As VBIDE.VBComponent, ByVal sNameU As String)
    Dim sCls As String
    sCls = ControlClass(comp, sNameU)
    If Len(sCls) > 0 Then AddHit comp.Name, 0, "Control (" & sCls & ")"
End Sub
