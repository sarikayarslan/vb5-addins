Attribute VB_Name = "modMain"
'==============================================================
' VB5Tools - command dispatcher, default settings, registration
'==============================================================
Option Explicit

Private Declare Function WritePrivateProfileString Lib "kernel32" Alias "WritePrivateProfileStringA" (ByVal lpApplicationName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Long

Public Const APP_TITLE As String = "VB5Tools"

Public gVBInst As VBIDE.VBE

Public Sub RunCommand(ByVal sCmd As String)
    On Error GoTo Fail
    Select Case sCmd
    Case "ERR":      InsertErrorHandler
    Case "GOTO":     GoToDefinition
    Case "REFS":     FindReferences
    Case "IND_PROC": IndentProcedure
    Case "IND_MOD":  IndentCurrentModule
    Case "IND_PRJ":  IndentProject
    Case "AUDIT":    AuditProject
    Case "FORM":     FindForm
    Case "DIFF":     RunSourceSafe "DIFFERENCE", "Show Differences"
    Case "HIST":     RunSourceSafe "HISTORY", "Show History"
    Case "SETTINGS"
        EnsureSettingsFiles
        If SettingsFileOK(IniPath()) Then OpenInNotepad IniPath()
    Case "TEMPLATE"
        EnsureSettingsFiles
        If SettingsFileOK(TemplatePath()) Then OpenInNotepad TemplatePath()
    End Select
    Exit Sub
Fail:
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, APP_TITLE
End Sub

' EnsureSettingsFiles cannot write next to a DLL in a protected folder: say so
Public Function SettingsFileOK(ByVal sPath As String) As Boolean
    SettingsFileOK = FileExists(sPath)
    If Not SettingsFileOK Then
        MsgBox "This file is missing and could not be created:" & vbCrLf & sPath & vbCrLf & vbCrLf & _
               "Move VB5Tools.dll to a folder you can write to and register it again.", vbExclamation, APP_TITLE
    End If
End Function

'--------------------------------------------------------------
' Run once from the Immediate window (type: AddToINI) after
' File > Make VB5Tools.dll. It adds the add-in to VBADDIN.INI so
' it shows up in Add-Ins > Add-In Manager.
'--------------------------------------------------------------
Public Sub AddToINI()
    WritePrivateProfileString "Add-Ins32", "VB5Tools.Connect", "0", "VBADDIN.INI"
    MsgBox "VB5Tools registered. Restart VB and enable it in Add-Ins > Add-In Manager.", vbInformation, APP_TITLE
End Sub

'--------------------------------------------------------------
' Creates VB5Tools.ini and ErrorTemplate.txt next to the DLL if
' they do not exist yet.
'--------------------------------------------------------------
Public Sub EnsureSettingsFiles()
    Dim s As String
    On Error Resume Next

    If Not FileExists(IniPath()) Then
        s = "; VB5Tools settings. Save the file; changes apply to the next command." & vbCrLf
        s = s & vbCrLf & "[Indent]" & vbCrLf
        s = s & "Width=4" & vbCrLf
        s = s & "; 1 = continuation lines get one extra level, 0 = keep their relative alignment" & vbCrLf
        s = s & "FixedContinuation=0" & vbCrLf
        s = s & vbCrLf & "[Audit]" & vbCrLf
        s = s & "CheckOptionExplicit=1" & vbCrLf
        s = s & "CheckUnusedVariables=1" & vbCrLf
        s = s & "CheckUnusedProcedures=1" & vbCrLf
        s = s & "CheckNaming=1" & vbCrLf
        s = s & "CheckErrorHandlers=0" & vbCrLf
        s = s & vbCrLf & "; Items on the right-click menus, 1 = on (restart VB after a change)" & vbCrLf
        s = s & "[RightClick]" & vbCrLf
        s = s & "CodeWindow=1" & vbCrLf
        s = s & "SourceSafe=1" & vbCrLf
        s = s & vbCrLf & "; Allowed name prefixes, comma separated. Empty value = not checked." & vbCrLf
        s = s & "[ComponentPrefixes]" & vbCrLf
        s = s & "Form=frm" & vbCrLf
        s = s & "MDIForm=frm,mdi" & vbCrLf
        s = s & "Module=mod,bas" & vbCrLf
        s = s & "Class=cls" & vbCrLf
        s = s & "UserControl=ctl" & vbCrLf
        s = s & "PropertyPage=ppg" & vbCrLf
        s = s & "UserDocument=doc" & vbCrLf
        s = s & vbCrLf & "; Key = control class name, value = allowed prefixes" & vbCrLf
        s = s & "[ControlPrefixes]" & vbCrLf
        s = s & "TextBox=txt" & vbCrLf
        s = s & "Label=lbl" & vbCrLf
        s = s & "CommandButton=cmd" & vbCrLf
        s = s & "CheckBox=chk" & vbCrLf
        s = s & "OptionButton=opt" & vbCrLf
        s = s & "ComboBox=cbo" & vbCrLf
        s = s & "ListBox=lst" & vbCrLf
        s = s & "Frame=fra" & vbCrLf
        s = s & "PictureBox=pic" & vbCrLf
        s = s & "Image=img" & vbCrLf
        s = s & "Timer=tmr" & vbCrLf
        s = s & "HScrollBar=hsb" & vbCrLf
        s = s & "VScrollBar=vsb" & vbCrLf
        s = s & "DriveListBox=drv" & vbCrLf
        s = s & "DirListBox=dir" & vbCrLf
        s = s & "FileListBox=fil" & vbCrLf
        s = s & "Shape=shp" & vbCrLf
        s = s & "Line=lin" & vbCrLf
        s = s & "Data=dat" & vbCrLf
        s = s & "OLE=ole" & vbCrLf
        s = s & "Menu=mnu" & vbCrLf
        s = s & "CommonDialog=dlg" & vbCrLf
        s = s & "MSFlexGrid=flx,grd" & vbCrLf
        s = s & "DBGrid=dbg,grd" & vbCrLf
        s = s & "DBCombo=dbc" & vbCrLf
        s = s & "DBList=dbl" & vbCrLf
        s = s & "MaskEdBox=msk" & vbCrLf
        s = s & "RichTextBox=rtf" & vbCrLf
        s = s & "ListView=lvw" & vbCrLf
        s = s & "TreeView=tvw" & vbCrLf
        s = s & "ImageList=iml" & vbCrLf
        s = s & "Toolbar=tbr" & vbCrLf
        s = s & "StatusBar=sbr" & vbCrLf
        s = s & "ProgressBar=prg" & vbCrLf
        s = s & "Slider=sld" & vbCrLf
        s = s & "TabStrip=tab" & vbCrLf
        s = s & "SSTab=tab" & vbCrLf
        WriteTextFile IniPath(), s
    End If

    If Not FileExists(TemplatePath()) Then
        s = "Error handler template used by 'Insert Error Handler'." & vbCrLf
        s = s & "Lines above [TOP] are ignored." & vbCrLf
        s = s & "[TOP] goes right after the procedure declaration," & vbCrLf
        s = s & "[BOTTOM] goes right before End Sub / End Function / End Property." & vbCrLf
        s = s & "Placeholders: {PROC} {KIND} (Sub/Function/Property) {MODULE} {PROJECT}" & vbCrLf
        s = s & vbCrLf
        s = s & "[TOP]" & vbCrLf
        s = s & "    On Error GoTo ErrHandler" & vbCrLf
        s = s & vbCrLf
        s = s & "[BOTTOM]" & vbCrLf
        s = s & vbCrLf
        s = s & "ExitHere:" & vbCrLf
        s = s & "    Exit {KIND}" & vbCrLf
        s = s & "ErrHandler:" & vbCrLf
        s = s & "    MsgBox ""Error "" & Err.Number & "": "" & Err.Description, vbExclamation, ""{MODULE}.{PROC}""" & vbCrLf
        s = s & "    Resume ExitHere" & vbCrLf
        WriteTextFile TemplatePath(), s
    End If
End Sub
