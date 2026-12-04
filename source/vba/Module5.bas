Attribute VB_Name = "Module5"
Option Explicit
Public Sub RunVisualMergeTool()
    On Error GoTo Failed
    Dim paths As Collection, path As Variant
    Set paths = TPPickDocuments("Select documents, then arrange the merge order")
    If paths.Count = 0 Then Exit Sub
    Load frmFileOrder
    frmFileOrder.lstFiles.Clear
    frmFileOrder.lstFiles.ColumnCount = 2
    frmFileOrder.lstFiles.ColumnWidths = "130 pt;300 pt"
    For Each path In paths
        frmFileOrder.lstFiles.AddItem Mid$(CStr(path), InStrRev(CStr(path), "\") + 1)
        frmFileOrder.lstFiles.List(frmFileOrder.lstFiles.ListCount - 1, 1) = CStr(path)
    Next path
    frmFileOrder.Show
    Exit Sub
Failed:
    Dim detail As String
    detail = Err.Description
    On Error Resume Next
    Unload frmFileOrder
    TPMessageBox detail, vbExclamation, TP_PRODUCT
End Sub

