Attribute VB_Name = "Module6"
Option Explicit
Public Sub ConvertFootnotesToInlineParentheses()
    Dim original As Document, result As Document
    On Error GoTo Failed
    Set original = TPActiveDocument()
    If original.Footnotes.Count = 0 Then
        TPMessageBox "This document has no footnotes.", vbInformation, TP_PRODUCT
        Exit Sub
    End If
    If TPMessageBox("Convert " & original.Footnotes.Count & " footnotes into smaller inline parentheses?" & vbCrLf & _
        "This removes footnotes in a NEW UNSAVED COPY. Your open original stays unchanged." & vbCrLf & _
        "Multiline notes become inline text. Review all formatting and save the copy under a new name.", _
        vbOKCancel + vbExclamation + vbDefaultButton2, TP_PRODUCT) <> vbOK Then Exit Sub
    Set result = TPConvertCopy(original)
    TPMessageBox "Converted in a new unsaved copy. Ctrl+Z restores its footnotes. Save with a new name after review.", vbInformation, TP_PRODUCT
    Exit Sub
Failed:
    TPMessageBox "Conversion failed: " & Err.Description & vbCrLf & "The original document was not modified.", vbExclamation, TP_PRODUCT
End Sub
Public Function TPConvertCopy(ByVal original As Document) As Document
    Dim result As Document, fn As Footnote, note As Range, insertion As Range, block As Range
    Dim nearby As Range, nearbyFont As Font, undo As UndoRecord
    Dim i As Long, j As Long, start As Long, targetSize As Single
    Dim priorScreen As Boolean, recording As Boolean, errorNumber As Long, errorText As String
    priorScreen = Application.ScreenUpdating
    On Error GoTo Failed
    If original.Type = wdTypeTemplate Then Err.Raise vbObjectError + 2120, TP_PRODUCT, "Cannot convert a template."
    If original.Footnotes.Count = 0 Then Err.Raise vbObjectError + 2121, TP_PRODUCT, "No footnotes."
    If original.TrackRevisions Then Err.Raise vbObjectError + 2122, TP_PRODUCT, "Resolve or disable Track Changes in a saved copy first."
    If original.ProtectionType <> wdNoProtection Then Err.Raise vbObjectError + 2123, TP_PRODUCT, "Use an unprotected document copy."
    Application.ScreenUpdating = False
    Set result = Documents.Add
    result.Content.InsertXML original.WordOpenXML
    If result.Footnotes.Count <> original.Footnotes.Count Then Err.Raise vbObjectError + 2124, TP_PRODUCT, "Copy verification failed."
    Set undo = Application.UndoRecord
    undo.StartCustomRecord "Convert footnotes to inline parentheses"
    recording = True
    For i = result.Footnotes.Count To 1 Step -1
        Set fn = result.Footnotes(i)
        Set nearby = fn.Reference.Duplicate
        If nearby.start > 0 Then nearby.SetRange nearby.start - 1, nearby.start
        Set nearbyFont = nearby.Font.Duplicate
        targetSize = nearbyFont.Size
        If targetSize = wdUndefined Or targetSize < 4 Or targetSize > 1638 Then targetSize = 11
        targetSize = targetSize - 4
        If targetSize < 4 Then targetSize = 7
        Set note = fn.Range.Duplicate
        If note.End > note.start Then
            If Right$(note.Text, 1) = vbCr Then note.End = note.End - 1
        End If
        start = fn.Reference.End
        Set insertion = result.Range(start, start)
        insertion.Text = " ("
        insertion.Font = nearbyFont
        Set insertion = result.Range(start + 2, start + 2)
        insertion.FormattedText = note.FormattedText
        Set block = result.Range(start + 2, start + 2 + Len(note.Text))
        For j = block.Characters.Count To 1 Step -1
            If block.Characters(j).Text = vbCr Or block.Characters(j).Text = vbLf Or block.Characters(j).Text = Chr$(11) Then
                block.Characters(j).Text = " "
            End If
        Next j
        Set insertion = result.Range(block.End, block.End)
        insertion.Text = ") "
        insertion.Font = nearbyFont
        Set block = result.Range(start, insertion.End)
        block.Font.Size = targetSize
        block.Font.SizeBi = targetSize
        block.Font.Superscript = False
        block.Font.Subscript = False
        fn.Delete
    Next i
    undo.EndCustomRecord
    recording = False
    result.Activate
    Application.ScreenUpdating = priorScreen
    Set TPConvertCopy = result
    Exit Function
Failed:
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If recording Then undo.EndCustomRecord
    If Not result Is Nothing Then result.Close wdDoNotSaveChanges
    original.Activate
    Application.ScreenUpdating = priorScreen
    On Error GoTo 0
    Err.Raise errorNumber, TP_PRODUCT, errorText
End Function


