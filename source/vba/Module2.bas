Attribute VB_Name = "Module2"
Option Explicit
Public Sub ShowExtendedDocumentSummaryBox()
    On Error GoTo Failed
    Dim doc As Document
    Set doc = TPActiveDocument()
    TPMessageBox TPDocumentSummary(doc), vbInformation, TP_PRODUCT
    Exit Sub
Failed:
    TPMessageBox Err.Description, vbExclamation, TP_PRODUCT
End Sub
Public Function TPDocumentSummary(ByVal doc As Document) As String
    Dim body As String, i As Long, code As Long, english As String, insideMarkers As Long
    body = doc.Content.Text
    english = "No"
    For i = 1 To Len(body)
        code = AscW(Mid$(body, i, 1))
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
            english = "Yes"
            Exit For
        End If
    Next i
    If doc.Footnotes.Count > 0 Then insideMarkers = doc.StoryRanges(wdFootnotesStory).Footnotes.Count
    TPDocumentSummary = "DOCUMENT STATISTICS SUMMARY" & vbCrLf & _
        "Main body statistics; English means A-Z/a-z." & vbCrLf & vbCrLf & _
        "Total Words: " & doc.ComputeStatistics(wdStatisticWords, False) & vbCrLf & _
        "Characters (with spaces): " & doc.ComputeStatistics(wdStatisticCharactersWithSpaces, False) & vbCrLf & _
        "Total Lines: " & doc.ComputeStatistics(wdStatisticLines, False) & vbCrLf & _
        "Total Paragraphs: " & doc.ComputeStatistics(wdStatisticParagraphs, False) & vbCrLf & _
        "Total Footnotes: " & doc.Footnotes.Count & vbCrLf & _
        "Footnote Markers (Main Text): " & doc.StoryRanges(wdMainTextStory).Footnotes.Count & vbCrLf & _
        "Footnotes collection (Footnote Story): " & insideMarkers & vbCrLf & _
        "Total Endnotes: " & doc.Endnotes.Count & vbCrLf & _
        "Tables (document collection): " & doc.Tables.Count & vbCrLf & _
        "Floating shapes (document collection): " & doc.Shapes.Count & vbCrLf & _
        "Inline objects (document collection): " & doc.InlineShapes.Count & vbCrLf & _
        "Open Parentheses '(': " & (Len(body) - Len(Replace(body, "(", ""))) & vbCrLf & _
        "Closed Parentheses ')': " & (Len(body) - Len(Replace(body, ")", ""))) & vbCrLf & _
        "Contains English Letters: " & english
End Function


