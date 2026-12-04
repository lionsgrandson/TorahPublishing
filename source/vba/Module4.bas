Attribute VB_Name = "Module4"
Option Explicit
Public Sub VisualExplorerCombineDocuments()
    On Error GoTo Failed
    Dim paths As Collection, result As Document
    Set paths = TPPickDocuments("Combine in file-picker order; use Arrange files for exact ordering")
    If paths.Count = 0 Then Exit Sub
    Set result = TPMergePaths(paths)
    TPMessageBox "Combined " & paths.Count & " files into a new unsaved document." & vbCrLf & _
        "Review formatting, sections, headers and footers before saving.", vbInformation, TP_PRODUCT
    Exit Sub
Failed:
    TPMessageBox "Merge failed: " & Err.Description & vbCrLf & "Source files were not saved or changed.", vbExclamation, TP_PRODUCT
End Sub


