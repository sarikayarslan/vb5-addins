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
    AddItem "Indent &Procedure", "IND_PROC", True
    AddItem "Indent &Module", "IND_MOD", False
    AddItem "Indent Pro&ject", "IND_PRJ", False
    AddItem "&Audit Project", "AUDIT", True
    AddItem "&Settings...", "SETTINGS", True
    AddItem "Edit Error &Template...", "TEMPLATE", False
    Exit Sub

Fail:
    MsgBox "VB5Tools could not start: " & Err.Description, vbExclamation, APP_TITLE
End Sub

Private Sub AddItem(ByVal sCaption As String, ByVal sCmd As String, ByVal bBeginGroup As Boolean)
    Dim btn As Object
    Dim h As MenuHandler

    Set btn = mPopup.Controls.Add(1)        ' 1 = msoControlButton
    btn.Caption = sCaption
    btn.BeginGroup = bBeginGroup

    Set h = New MenuHandler
    h.CommandId = sCmd
    Set h.Evt = gVBInst.Events.CommandBarEvents(btn)
    mHandlers.Add h
End Sub

Private Sub IDTExtensibility_OnDisconnection(ByVal RemoveMode As vbext_DisconnectMode, custom() As Variant)
    On Error Resume Next
    Set mHandlers = Nothing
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
