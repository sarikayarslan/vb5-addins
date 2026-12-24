Attribute VB_Name = "modAudit"
'==============================================================
' VB5Tools - project audit. Writes a text report and opens it
' in Notepad. Checks are switched on/off in VB5Tools.ini [Audit].
'==============================================================
Option Explicit

' vbext_ComponentType values
Private Const CT_STDMODULE As Long = 1
Private Const CT_CLASSMODULE As Long = 2
Private Const CT_VBFORM As Long = 5
Private Const CT_VBMDIFORM As Long = 6
Private Const CT_PROPPAGE As Long = 7
Private Const CT_USERCONTROL As Long = 8
Private Const CT_DOCOBJECT As Long = 9

Private mSection As String      ' findings of the current component
Private mCount As Long

Public Sub AuditProject()
    Dim prj As VBIDE.VBProject, comp As VBIDE.VBComponent
    Dim sProjU As String, sReport As String

    Set prj = gVBInst.ActiveVBProject
    If prj Is Nothing Then
        MsgBox "No active project.", vbInformation, APP_TITLE
        Exit Sub
    End If
    EnsureSettingsFiles

    If IniReadLong("Audit", "CheckUnusedProcedures", 1) = 1 Then sProjU = BuildProjectText(prj)
    mCount = 0
    For Each comp In prj.VBComponents
        mSection = ""
        AuditComponent comp, sProjU
        If Len(mSection) > 0 Then
            sReport = sReport & "== " & comp.Name & " (" & TypeLabel(comp.Type) & ") ==" & vbCrLf & mSection & vbCrLf
        End If
    Next

    If mCount = 0 Then sReport = "No findings." & vbCrLf
    sReport = "VB5Tools audit report" & vbCrLf & _
              "Project : " & prj.Name & vbCrLf & _
              "Date    : " & Format$(Now, "yyyy-mm-dd hh:nn") & vbCrLf & _
              "Findings: " & mCount & vbCrLf & _
              String$(60, "-") & vbCrLf & vbCrLf & sReport & vbCrLf & _
              "Note: 'Unused' findings are heuristic. Check before deleting anything." & vbCrLf
    ShowReport "Audit", sReport
End Sub

Private Sub AddIssue(ByVal sCat As String, ByVal sText As String)
    mSection = mSection & "  [" & sCat & "] " & sText & vbCrLf
    mCount = mCount + 1
End Sub

Private Function TypeLabel(ByVal t As Long) As String
    Select Case t
    Case CT_STDMODULE:   TypeLabel = "Module"
    Case CT_CLASSMODULE: TypeLabel = "Class"
    Case CT_VBFORM:      TypeLabel = "Form"
    Case CT_VBMDIFORM:   TypeLabel = "MDIForm"
    Case CT_PROPPAGE:    TypeLabel = "PropertyPage"
    Case CT_USERCONTROL: TypeLabel = "UserControl"
    Case CT_DOCOBJECT:   TypeLabel = "UserDocument"
    Case Else:           TypeLabel = "Other"
    End Select
End Function

' Upper-case code of the whole project (comments and strings removed)
Private Function BuildProjectText(prj As VBIDE.VBProject) As String
    Dim comp As VBIDE.VBComponent, cm As VBIDE.CodeModule
    Dim L() As String, n As Long, i As Long, s As String
    For Each comp In prj.VBComponents
        Set cm = Nothing
        On Error Resume Next
        Set cm = comp.CodeModule
        On Error GoTo 0
        If Not cm Is Nothing Then
            n = LoadLines(cm, L)
            If n > 0 Then
                For i = 1 To n
                    L(i) = CodePart(L(i))
                Next
                s = s & JoinRange(L, 1, n)
            End If
        End If
    Next
    BuildProjectText = UCase$(s)
End Function

Private Sub AuditComponent(comp As VBIDE.VBComponent, sProjU As String)
    Dim cm As VBIDE.CodeModule, L() As String, S() As String
    Dim n As Long, i As Long, nDecl As Long, bFound As Boolean, sModU As String

    If IniReadLong("Audit", "CheckNaming", 1) = 1 Then
        CheckComponentName comp
        Select Case comp.Type
        Case CT_VBFORM, CT_VBMDIFORM, CT_USERCONTROL, CT_PROPPAGE, CT_DOCOBJECT
            CheckControlNames comp
        End Select
    End If

    On Error Resume Next
    Set cm = comp.CodeModule
    On Error GoTo 0
    If cm Is Nothing Then Exit Sub
    n = LoadLines(cm, L)
    If n = 0 Then Exit Sub

    ReDim S(1 To n)
    For i = 1 To n
        S(i) = CodePart(L(i))
    Next
    sModU = UCase$(JoinRange(S, 1, n))
    nDecl = cm.CountOfDeclarationLines
    If nDecl > n Then nDecl = n

    If IniReadLong("Audit", "CheckOptionExplicit", 1) = 1 Then
        For i = 1 To nDecl
            If UCase$(S(i)) = "OPTION EXPLICIT" Then
                bFound = True
                Exit For
            End If
        Next
        If Not bFound Then AddIssue "Option Explicit", "missing"
    End If

    If IniReadLong("Audit", "CheckUnusedVariables", 1) = 1 Then CheckModuleLevel S, nDecl, sModU
    CheckProcedures comp, cm, S, n, sModU, sProjU
End Sub

'---- naming --------------------------------------------------

Private Function HasPrefix(ByVal sName As String, ByVal sList As String) As Boolean
    Dim v As Variant, i As Long, p As String
    v = SplitStr(sList, ",")
    For i = 0 To UBound(v)
        p = TrimWS(v(i))
        If Len(p) > 0 Then
            If LCase$(Left$(sName, Len(p))) = LCase$(p) Then
                HasPrefix = True
                Exit Function
            End If
        End If
    Next
End Function

Private Sub CheckComponentName(comp As VBIDE.VBComponent)
    Dim sPre As String
    sPre = IniRead("ComponentPrefixes", TypeLabel(comp.Type), "")
    If Len(sPre) = 0 Then Exit Sub
    If Not HasPrefix(comp.Name, sPre) Then
        AddIssue "Naming", TypeLabel(comp.Type) & " name should start with: " & sPre
    End If
End Sub

Private Sub CheckControlNames(comp As VBIDE.VBComponent)
    Dim des As Object, ctl As Object, seen As New Collection
    Dim sCls As String, sName As String, sPre As String, bNew As Boolean

    On Error Resume Next
    Set des = comp.Designer
    If des Is Nothing Then Exit Sub

    For Each ctl In des.VBControls
        sCls = ""
        sName = ""
        sCls = ctl.ClassName
        If Len(sCls) = 0 Then sCls = TypeName(ctl.ControlObject)
        sName = ctl.Properties("Name").Value
        If Len(sCls) > 0 And Len(sName) > 0 Then
            ' control arrays share one name: report it once
            Err.Clear
            seen.Add sName, LCase$(sName)
            bNew = (Err.Number = 0)
            Err.Clear
            If bNew Then
                sPre = IniRead("ControlPrefixes", sCls, "")
                If Len(sPre) > 0 Then
                    If Not HasPrefix(sName, sPre) Then
                        AddIssue "Naming", sName & " (" & sCls & ") should start with: " & sPre
                    End If
                End If
            End If
        End If
    Next
End Sub

'---- unused declarations -------------------------------------

' Names declared by "a As Long, b(10) As String, c$" / "A = 1, B = 2"
Public Function DeclNames(ByVal sRest As String) As Collection
    Dim c As New Collection, i As Long, depth As Long, ch As String, sPiece As String
    For i = 1 To Len(sRest)
        ch = Mid$(sRest, i, 1)
        If ch = "(" Then depth = depth + 1
        If ch = ")" Then depth = depth - 1
        If depth = 0 And (ch = "," Or ch = ":") Then
            AddDeclName c, sPiece
            sPiece = ""
            If ch = ":" Then Exit For         ' next statement starts here
        Else
            sPiece = sPiece & ch
        End If
    Next
    AddDeclName c, sPiece
    Set DeclNames = c
End Function

Private Sub AddDeclName(c As Collection, ByVal sPiece As String)
    Dim sName As String
    sPiece = TrimWS(sPiece)
    If StartsWithWord(UCase$(sPiece), "WITHEVENTS") Then Exit Sub
    sName = FirstIdent(sPiece)
    If Len(sName) > 0 Then c.Add sName
End Sub

Private Sub ReportIfUnused(ByVal sName As String, ByVal sWhat As String, sTextU As String, ByVal lineNo As Long)
    If Len(sName) = 0 Then Exit Sub
    If CountWord(sTextU, UCase$(sName)) <= 1 Then
        AddIssue "Unused", sWhat & " '" & sName & "' (line " & lineNo & ")"
    End If
End Sub

' Private/Dim variables, constants and API declarations in the declarations section
Private Sub CheckModuleLevel(S() As String, ByVal nDecl As Long, sModU As String)
    Dim i As Long, u As String, sRest As String, uRest As String, bInBlock As Boolean
    Dim nm As Variant, sLine As String, j As Long

    For i = 1 To nDecl
        sLine = LogicalCode(S, i, nDecl, j)
        u = UCase$(sLine)
        If bInBlock Then
            If StartsWithWord(u, "END TYPE") Or StartsWithWord(u, "END ENUM") Then bInBlock = False
        ElseIf StartsWithWord(u, "PRIVATE") Or StartsWithWord(u, "DIM") Then
            sRest = TrimWS(Mid$(sLine, Len(FirstIdent(sLine)) + 1))
            uRest = UCase$(sRest)
            If StartsWithWord(uRest, "TYPE") Or StartsWithWord(uRest, "ENUM") Then
                bInBlock = True
            ElseIf StartsWithWord(uRest, "DECLARE") Then
                sRest = TrimWS(Mid$(sRest, 8))                         ' after Declare
                sRest = TrimWS(Mid$(sRest, Len(FirstIdent(sRest)) + 1)) ' after Sub/Function
                ReportIfUnused FirstIdent(sRest), "API declaration", sModU, i
            ElseIf StartsWithWord(uRest, "CONST") Then
                For Each nm In DeclNames(Mid$(sRest, 6))
                    ReportIfUnused CStr(nm), "Constant", sModU, i
                Next
            ElseIf StartsWithWord(uRest, "WITHEVENTS") Or StartsWithWord(uRest, "EVENT") Or StartsWithWord(uRest, "IMPLEMENTS") Then
                ' skip: used through event procedures / interfaces
            Else
                For Each nm In DeclNames(sRest)
                    ReportIfUnused CStr(nm), "Module variable", sModU, i
                Next
            End If
        Else
            u = StripModifiers(u)
            If StartsWithWord(u, "TYPE") Or StartsWithWord(u, "ENUM") Then bInBlock = True
        End If
    Next
End Sub

' Unused locals, unused procedures, missing error handlers
Private Sub CheckProcedures(comp As VBIDE.VBComponent, cm As VBIDE.CodeModule, S() As String, ByVal n As Long, sModU As String, sProjU As String)
    Dim lineNo As Long, pname As String, pk As vbext_ProcKind
    Dim startL As Long, bodyL As Long, endL As Long, cnt As Long
    Dim sProcU As String, sNameU As String, nUses As Long
    Dim bVars As Boolean, bProcs As Boolean, bErr As Boolean

    bVars = (IniReadLong("Audit", "CheckUnusedVariables", 1) = 1)
    bProcs = (IniReadLong("Audit", "CheckUnusedProcedures", 1) = 1)
    bErr = (IniReadLong("Audit", "CheckErrorHandlers", 0) = 1)

    lineNo = cm.CountOfDeclarationLines + 1
    Do While lineNo <= n
        pname = cm.ProcOfLine(lineNo, pk)
        If Len(pname) = 0 Then
            lineNo = lineNo + 1
        Else
            startL = cm.ProcStartLine(pname, pk)
            cnt = cm.ProcCountLines(pname, pk)
            bodyL = cm.ProcBodyLine(pname, pk)
            endL = startL + cnt - 1
            If endL > n Then endL = n
            sProcU = UCase$(JoinRange(S, bodyL, endL))
            sNameU = UCase$(pname)

            If bVars Then CheckLocals S, bodyL, endL, pname, sProcU

            ' event handlers / interface members contain "_"; Sub Main is the entry point
            If bProcs And pk = vbext_pk_Proc And InStr(pname, "_") = 0 And sNameU <> "MAIN" Then
                If StartsWithWord(UCase$(S(bodyL)), "PRIVATE") Then
                    nUses = CountWord(sModU, sNameU) - CountWord(sProcU, sNameU)
                    If nUses <= 0 Then AddIssue "Unused", "Private procedure '" & pname & "' (line " & bodyL & ")"
                ElseIf comp.Type = CT_STDMODULE Or comp.Type = CT_VBFORM Or comp.Type = CT_VBMDIFORM Then
                    If Len(sProjU) > 0 Then
                        nUses = CountWord(sProjU, sNameU) - CountWord(sProcU, sNameU)
                        If nUses <= 0 Then AddIssue "Unused?", "Public procedure '" & pname & "' is not referenced in this project (line " & bodyL & ")"
                    End If
                End If
            End If

            If bErr Then
                If InStr(sProcU, "ON ERROR") = 0 Then AddIssue "No error handler", pname & " (line " & bodyL & ")"
            End If

            If startL + cnt > lineNo Then
                lineNo = startL + cnt
            Else
                lineNo = lineNo + 1
            End If
        End If
    Loop
End Sub

Private Sub CheckLocals(S() As String, ByVal bodyL As Long, ByVal endL As Long, ByVal pname As String, sProcU As String)
    Dim i As Long, j As Long, u As String, nm As Variant, sLine As String
    For i = bodyL + 1 To endL
        sLine = LogicalCode(S, i, endL, j)
        u = UCase$(sLine)
        If StartsWithWord(u, "DIM") Or StartsWithWord(u, "STATIC") Then
            For Each nm In DeclNames(Mid$(sLine, Len(FirstIdent(sLine)) + 1))
                ReportIfUnused CStr(nm), "Variable in " & pname & ":", sProcU, i
            Next
        End If
    Next
End Sub
