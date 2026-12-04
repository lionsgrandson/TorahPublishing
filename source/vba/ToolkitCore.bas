Attribute VB_Name = "ToolkitCore"
Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function TPGetActiveWindow Lib "user32" Alias "GetActiveWindow" () As LongPtr
Private Declare PtrSafe Function TPMessageBoxW Lib "user32" Alias "MessageBoxW" ( _
    ByVal owner As LongPtr, ByVal text As LongPtr, ByVal caption As LongPtr, ByVal flags As Long) As Long
#Else
Private Declare Function TPGetActiveWindow Lib "user32" Alias "GetActiveWindow" () As Long
Private Declare Function TPMessageBoxW Lib "user32" Alias "MessageBoxW" ( _
    ByVal owner As Long, ByVal text As Long, ByVal caption As Long, ByVal flags As Long) As Long
#End If

'BSTR pointers avoid the ANSI conversion used by the VBA MsgBox UI.
'Keep API pointer arguments pointer-sized; Win32 UINT and result remain Long.
Public Function TPMessageBox(ByVal prompt As String, Optional ByVal buttons As VbMsgBoxStyle = vbOKOnly, _
    Optional ByVal title As String = "TorahPublishing") As VbMsgBoxResult
    Dim result As Long
    result = TPMessageBoxW(TPGetActiveWindow(), StrPtr(prompt), StrPtr(title), CLng(buttons))
    If result = 0 Then Err.Raise vbObjectError + 2099, TP_PRODUCT, "Windows could not display the message."
    TPMessageBox = result
End Function

Public Function TPCitationStyleName() As String
    'Original authoritative wording: U+05DE U+05E8 U+05D0 U+05D4 space U+05DE U+05E7 U+05D5 U+05DD.
    TPCitationStyleName = ChrW(1502) & ChrW(1512) & ChrW(1488) & ChrW(1492) & " " & _
        ChrW(1502) & ChrW(1511) & ChrW(1493) & ChrW(1501)
End Function

Public Function TPCitationCompletionMessage() As String
    TPCitationCompletionMessage = "Style changes to the " & TPCitationStyleName() & _
        " can be made in the Style section located in the Home Tab."
End Function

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



'Preserve mixed Latin/complex-script runs and avoid invalid Word font sizes.
Public Sub TPAdjustBracketSizes(ByVal pattern As String, ByVal delta As Single)
    Dim doc As Document, search As Range, character As Range
    Set doc = TPActiveDocument()
    If doc.ReadOnly Or doc.ProtectionType <> wdNoProtection Then
        Err.Raise vbObjectError + 2102, TP_PRODUCT, "Use an editable, unprotected document copy."
    End If
    Set search = doc.Content
    With search.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .Text = pattern
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        Do While .Execute
            If search.Font.Size <> wdUndefined And search.Font.SizeBi <> wdUndefined Then
                TPAdjustFont search.Font, delta
            Else
                For Each character In search.Characters
                    TPAdjustFont character.Font, delta
                Next character
            End If
            search.Collapse wdCollapseEnd
        Loop
    End With
End Sub
Private Sub TPAdjustFont(ByVal font As font, ByVal delta As Single)
    If font.Size <> wdUndefined Then
        If font.Size + delta >= 1 And font.Size + delta <= 1638 Then font.Size = font.Size + delta
    End If
    If font.SizeBi <> wdUndefined Then
        If font.SizeBi + delta >= 1 And font.SizeBi + delta <= 1638 Then font.SizeBi = font.SizeBi + delta
    End If
End Sub
