Attribute VB_Name = "modFindForm"
'==============================================================
' VB5Tools - finds a form by its caption (title bar text) or name
' and opens its designer. Captions are read from the saved files,
' so forms do not have to be open.
'==============================================================
Option Explicit

Public Sub FindForm()
    Dim prj As VBIDE.VBProject, comp As VBIDE.VBComponent
    Dim sFind As String, sCap As String, i As Long
    Dim cNames As New Collection, cItems As New Collection

    Set prj = gVBInst.ActiveVBProject
    If prj Is Nothing Then
        MsgBox "No active project.", vbInformation, APP_TITLE
        Exit Sub
    End If
    sFind = TrimWS(InputBox("Part of the form's caption or name:", APP_TITLE))
    If Len(sFind) = 0 Then Exit Sub

    For Each comp In prj.VBComponents
        If comp.Type = CT_VBFORM Or comp.Type = CT_VBMDIFORM Then
            sCap = CaptionOf(comp)
            If InStr(1, sCap, sFind, vbTextCompare) > 0 Or InStr(1, comp.Name, sFind, vbTextCompare) > 0 Then
                cNames.Add comp.Name
                cItems.Add comp.Name & "  -  " & Left$(sCap, 35)
            End If
        End If
    Next

    If cNames.Count = 0 Then
        MsgBox "No form found with '" & sFind & "' in its caption or name." & vbCrLf & _
               "Captions set in code (Me.Caption = ...) are not searched.", vbInformation, APP_TITLE
        Exit Sub
    End If
    i = 1
    If cNames.Count > 1 Then i = PickFromList(cNames.Count & " forms match '" & sFind & "'.", cItems)
    If i > 0 Then OpenDesigner prj.VBComponents(CStr(cNames(i)))
End Sub

Private Function CaptionOf(comp As VBIDE.VBComponent) As String
    Dim sFile As String
    On Error Resume Next
    sFile = comp.FileNames(1)
    If Len(sFile) > 0 Then CaptionOf = FormCaption(ReadTextFile(sFile))
    ' new form that has not been saved yet
    If Len(sFile) = 0 Then CaptionOf = comp.Properties("Caption").Value
End Function

' Caption of the form itself (not of its controls) from the text of a .frm file
Public Function FormCaption(ByVal sText As String) As String
    Dim v As Variant, i As Long, p As Long, depth As Long, ln As String

    p = InStr(1, sText, "Attribute VB_Name", vbBinaryCompare)
    If p > 0 Then sText = Left$(sText, p - 1)
    v = SplitStr(sText, vbCrLf)
    For i = 0 To UBound(v)
        ln = TrimWS(v(i))
        If Left$(ln, 6) = "Begin " Then
            depth = depth + 1
        ElseIf ln = "End" Then
            depth = depth - 1
        ElseIf depth = 1 And FirstIdent(ln) = "Caption" Then
            ln = TrimWS(Mid$(ln, InStr(ln, "=") + 1))
            ' $"Form1.frx":0000 means the text is stored in the .frx file
            If Left$(ln, 1) = """" And Len(ln) > 1 Then
                ln = ReplaceAll(Mid$(ln, 2, Len(ln) - 2), """""", """")
                ' "&" marks the access key, "&&" is a real "&"
                ln = ReplaceAll(ReplaceAll(ln, "&&", vbTab), "&", "")
                FormCaption = ReplaceAll(ln, vbTab, "&")
            End If
            Exit Function
        End If
    Next
End Function
