VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "MenuHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================
' VB5Tools - receives the click of one menu item.
'==============================================================
Option Explicit

Public WithEvents Evt As VBIDE.CommandBarEvents
Public CommandId As String

Private Sub Evt_Click(ByVal CommandBarControl As Object, handled As Boolean, CancelDefault As Boolean)
    RunCommand CommandId
    handled = True
End Sub
