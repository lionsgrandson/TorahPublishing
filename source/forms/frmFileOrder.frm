VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFileOrder 
   Caption         =   "UserForm3"
   ClientHeight    =   3040
   ClientLeft      =   105
   ClientTop       =   450
   ClientWidth     =   4590
   OleObjectBlob   =   "frmFileOrder.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmFileOrder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit
'Code-only replacement. Builder retains the original MSForms designer/resources.
Private Sub UserForm_Initialize()
    Me.Caption = "TorahPublishin - Arrange files (name | full path)"
    Me.Width = 490
    Me.Height = 310
    lstFiles.Left = 12
    lstFiles.Top = 12
    lstFiles.Width = 450
    lstFiles.Height = 210
    btnUp.Caption = "Move up"
    btnUp.Left = 12
    btnUp.Top = 235
    btnDown.Caption = "Move down"
    btnDown.Left = 110
    btnDown.Top = 235
    btnMerge.Caption = "Merge"
    btnMerge.Left = 365
    btnMerge.Top = 235
End Sub
Private Sub MoveRow(ByVal delta As Long)
    Dim current As Long, target As Long, column As Long, value As String
    current = lstFiles.ListIndex
    target = current + delta
    If current < 0 Or target < 0 Or target >= lstFiles.ListCount Then Exit Sub
    For column = 0 To 1
        value = lstFiles.List(current, column)
        lstFiles.List(current, column) = lstFiles.List(target, column)
        lstFiles.List(target, column) = value
    Next column
    lstFiles.ListIndex = target
End Sub
Private Sub btnUp_Click()
    MoveRow -1
End Sub
Private Sub btnDown_Click()
    MoveRow 1
End Sub
Private Sub btnMerge_Click()
    On Error GoTo Failed
    Dim paths As New Collection, i As Long, result As Document
    For i = 0 To lstFiles.ListCount - 1
        paths.Add CStr(lstFiles.List(i, 1))
    Next i
    Set result = TPMergePaths(paths)
    Unload Me
    TPMessageBox "Documents combined into a new unsaved document. Review formatting before saving.", vbInformation, TP_PRODUCT
    Exit Sub
Failed:
    TPMessageBox "Merge failed: " & Err.Description & vbCrLf & "Correct the selection or close this window.", vbExclamation, TP_PRODUCT
End Sub

