VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Connect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "VB5Tools - error handler, indenter and code audit"
'==============================================================
' VB5Tools - add-in entry point.
' Adds a "VB5 Tools" submenu to the Add-Ins menu.
'==============================================================
Option Explicit

Implements IDTExtensibility

Private mPopup As Object            ' CommandBarPopup holding our menu items
Private mHandlers As Collection     ' MenuHandler objects (must stay alive)
Private mExtra As Collection        ' our items on the right-click menus

Private Const ITEM_TAG As String = "VB5Tools.Item"

Private Sub IDTExtensibility_OnConnection(ByVal VBInst As Object, ByVal ConnectMode As vbext_ConnectMode, ByVal AddInInst As VBIDE.AddIn, custom() As Variant)
    Dim bar As Object
    On Error GoTo Fail

    Set gVBInst = VBInst
    EnsureSettingsFiles
    Set mHandlers = New Collection

    ' Prefer the Add-Ins menu; fall back to the main menu bar
    On Error Resume Next
    Set bar = VBInst.CommandBars("Add-Ins")
    On Error GoTo Fail
    If bar Is Nothing Then Set bar = VBInst.CommandBars(1)

    Set mPopup = bar.Controls.Add(10)       ' 10 = msoControlPopup
    mPopup.Caption = "VB5 &Tools"

    AddItem "Insert &Error Handler", "ERR", False
    AddItem "Go to &Definition", "GOTO", True
    AddItem "Find &References", "REFS", False
    AddItem "&Find Form by Caption...", "FORM", False
    AddItem "Indent &Procedure", "IND_PROC", True
    AddItem "Indent &Module", "IND_MOD", False
    AddItem "Indent Pro&ject", "IND_PRJ", False
    AddItem "&Audit Project", "AUDIT", True
    AddItem "&Settings...", "SETTINGS", True
    AddItem "Edit Error &Template...", "TEMPLATE", False
    AddRightClickItems
    Exit Sub

Fail:
    MsgBox "VB5Tools could not start: " & Err.Description, vbExclamation, APP_TITLE
End Sub

Private Sub AddItem(ByVal sCaption As String, ByVal sCmd As String, ByVal bBeginGroup As Boolean)
    Dim btn As Object
    Set btn = AddButton(mPopup.Controls, sCaption, sCmd, bBeginGroup)
End Sub

Private Function AddButton(ByVal ctls As Object, ByVal sCaption As String, ByVal sCmd As String, ByVal bBeginGroup As Boolean) As Object
    Dim btn As Object
    Dim h As MenuHandler

    Set btn = ctls.Add(1)                   ' 1 = msoControlButton
    btn.Caption = sCaption
    btn.BeginGroup = bBeginGroup

    Set h = New MenuHandler
    h.CommandId = sCmd
    Set h.Evt = gVBInst.Events.CommandBarEvents(btn)
    mHandlers.Add h
    Set AddButton = btn
End Function

' Items on the right-click menus of the Project and code windows.
' A failure here must not stop the rest of the add-in.
Private Sub AddRightClickItems()
    Dim bar As Object, sName As String, bCode As Boolean, bVSS As Boolean

    On Error Resume Next
    Set mExtra = New Collection
    bCode = (IniReadLong("RightClick", "CodeWindow", 1) = 1)
    bVSS = (IniReadLong("RightClick", "SourceSafe", 1) = 1)

    For Each bar In gVBInst.CommandBars
        sName = ""
        sName = bar.Name
        If InStr(sName, "Break") = 0 And InStr(sName, "Insert") = 0 Then
            If Left$(sName, 14) = "Project Window" Then
                RemoveLeftovers bar
                If bVSS Then
                    AddRightClick bar, "Show Differences (SourceSafe)", "DIFF", True
                    AddRightClick bar, "Show History (SourceSafe)", "HIST", False
                End If
            ElseIf Left$(sName, 11) = "Code Window" Then
                RemoveLeftovers bar
                If bCode Then
                    AddRightClick bar, "Go to Definition (VB5 Tools)", "GOTO", True
                    AddRightClick bar, "Find References", "REFS", False
                    AddRightClick bar, "Insert Error Handler", "ERR", False
                    AddRightClick bar, "Indent Procedure", "IND_PROC", False
                End If
            End If
        End If
    Next
End Sub

Private Sub AddRightClick(ByVal bar As Object, ByVal sCaption As String, ByVal sCmd As String, ByVal bBeginGroup As Boolean)
    Dim btn As Object
    On Error Resume Next
    Set btn = AddButton(bar.Controls, sCaption, sCmd, bBeginGroup)
    If btn Is Nothing Then Exit Sub
    btn.Tag = ITEM_TAG
    mExtra.Add btn
End Sub

' Items left behind by a VB session that crashed
Private Sub RemoveLeftovers(ByVal bar As Object)
    Dim i As Long, sTag As String
    On Error Resume Next
    For i = bar.Controls.Count To 1 Step -1
        sTag = ""
        sTag = bar.Controls(i).Tag
        If sTag = ITEM_TAG Then bar.Controls(i).Delete
    Next
End Sub

Private Sub IDTExtensibility_OnDisconnection(ByVal RemoveMode As vbext_DisconnectMode, custom() As Variant)
    Dim btn As Object
    On Error Resume Next
    Set mHandlers = Nothing
    If Not mExtra Is Nothing Then
        For Each btn In mExtra
            btn.Delete
        Next
    End If
    Set mExtra = Nothing
    If Not mPopup Is Nothing Then mPopup.Delete
    Set mPopup = Nothing
    Set gVBInst = Nothing
End Sub

Private Sub IDTExtensibility_OnStartupComplete(custom() As Variant)
    ' not used
End Sub

Private Sub IDTExtensibility_OnAddInsUpdate(custom() As Variant)
    ' not used
End Sub
