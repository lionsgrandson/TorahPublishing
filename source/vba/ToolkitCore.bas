Attribute VB_Name = "ToolkitCore"
Option Explicit
Public Function TPActiveDocument() As Document
    If Documents.Count = 0 Then Err.Raise vbObjectError + 2100, TP_PRODUCT, "Open a document first."
    Dim doc As Document
    Set doc = ActiveDocument
    If doc.Type = wdTypeTemplate Or StrComp(doc.FullName, ThisDocument.FullName, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 2101, TP_PRODUCT, "Open an ordinary document, not the add-in template."
    End If
    Set TPActiveDocument = doc
End Function
Public Function TPPickDocuments(ByVal title As String) As Collection
    Dim result As New Collection, fd As Office.FileDialog, item As Variant
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .title = title
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "Word documents", "*.doc;*.docx;*.docm"
        If .Show = -1 Then
            For Each item In .SelectedItems
                result.Add CStr(item)
            Next item
        End If
    End With
    Set TPPickDocuments = result
End Function
Public Function TPMergePaths(ByVal paths As Collection) As Document
    Dim doc As Document, inputDoc As Document, destination As Range
    Dim path As Variant, extension As String, inserted As Long
    Dim fileSystem As Object
    Dim priorScreen As Boolean, priorSecurity As MsoAutomationSecurity
    Dim errorNumber As Long, errorText As String
    priorScreen = Application.ScreenUpdating
    priorSecurity = Application.AutomationSecurity
    On Error GoTo Failed
    If paths.Count = 0 Then Err.Raise vbObjectError + 2110, TP_PRODUCT, "No files selected."
    Set fileSystem = CreateObject("Scripting.FileSystemObject")
    For Each path In paths
        extension = LCase$(Mid$(CStr(path), InStrRev(CStr(path), ".")))
        If extension <> ".doc" And extension <> ".docx" And extension <> ".docm" Then
            Err.Raise vbObjectError + 2111, TP_PRODUCT, "Not a Word document: " & CStr(path)
        End If
        If Not fileSystem.FileExists(CStr(path)) Then
            Err.Raise vbObjectError + 2112, TP_PRODUCT, "File unavailable: " & CStr(path)
        End If
        For Each inputDoc In Documents
            If StrComp(inputDoc.FullName, CStr(path), vbTextCompare) = 0 Then
                If Not inputDoc.Saved Then Err.Raise vbObjectError + 2113, TP_PRODUCT, _
                    "Save or close the edited source before merging: " & CStr(path)
            End If
        Next inputDoc
    Next path
    Application.ScreenUpdating = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set doc = Documents.Add
    For Each path In paths
        Set destination = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        If inserted > 0 Then
            destination.InsertBreak wdPageBreak
            Set destination = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        End If
        destination.InsertFile FileName:=CStr(path), ConfirmConversions:=False, Link:=False, Attachment:=False
        inserted = inserted + 1
    Next path
    Application.AutomationSecurity = priorSecurity
    doc.Activate
    Application.ScreenUpdating = priorScreen
    Set TPMergePaths = doc
    Exit Function
Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not doc Is Nothing Then doc.Close wdDoNotSaveChanges
    Application.AutomationSecurity = priorSecurity
    Application.ScreenUpdating = priorScreen
    On Error GoTo 0
    Err.Raise errorNumber, TP_PRODUCT, errorText
End Function

'Array adapter for integration automation and future publisher macros.
Public Function TPMergeFiles(ByVal filePaths As Variant) As Document
    Dim paths As New Collection, path As Variant
    For Each path In filePaths
        paths.Add CStr(path)
    Next path
    Set TPMergeFiles = TPMergePaths(paths)
End Function


