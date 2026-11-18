Attribute VB_Name = "NormalToolkit"
Sub newsiman()
'
' newsiman Macro
'
'
    Application.Keyboard (1037)
    Selection.TypeText Text:=(ChrW(1505) & ChrW(1497) & ChrW(1502) & ChrW(1503))
    Selection.Style = ActiveDocument.Styles("Heading 1")
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.TypeParagraph
    Selection.TypeText Text:=(ChrW(1499) & ChrW(1493) & ChrW(1514) & ChrW(1512) & ChrW(1514) & " " & ChrW(1505) & ChrW(1497) & ChrW(1502) & ChrW(1503))
    Selection.Style = ActiveDocument.Styles("Heading 2")
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
End Sub

Sub ShrinkParenthesesBilingualSilent()

    Dim searchRange As Range
    Dim foundRange As Range

    ' Initialize search within the entire document content
    Set searchRange = ActiveDocument.Content
    searchRange.Find.ClearFormatting

    With searchRange.Find
        .Text = "\(*\)"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop

        ' Run search loop
        Do While .Execute
            
            ' Isolate the exact found text block to its own Range object
            Set foundRange = searchRange.Duplicate
            
            ' Safely shift sizes DOWN by 1 point on the isolated text block
            With foundRange.Font
                If .Size <> wdUndefined Then
                    .Size = .Size - 1
                End If
                
                If .SizeBi <> wdUndefined Then
                    .SizeBi = .SizeBi - 1
                End If
            End With

            ' Reset search pointer exactly past the end of this match to prevent errors
            searchRange.start = foundRange.End
            searchRange.End = ActiveDocument.Content.End
        Loop
    End With

End Sub
Sub GrowParenthesesBilingualSilent()

    Dim docRange As Range
    Dim searchRange As Range
    Dim charIndex As Long

    ' Set the primary range to the entire document
    Set docRange = ActiveDocument.Content
    
    ' Create a duplicate range for the find operation
    Set searchRange = docRange.Duplicate

    ' Clear existing formatting from previous searches
    searchRange.Find.ClearFormatting

    With searchRange.Find
        .Text = "\(*\)"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop

        ' Loop through all matches found in the document
        Do While .Execute
            
            ' Loop through each character in the match to prevent Error 5843
            For charIndex = 1 To searchRange.Characters.Count
                With searchRange.Characters(charIndex).Font
                    ' Safe check: Only increase if the individual font size is readable
                    If .Size <> wdUndefined Then
                        .Size = .Size + 1
                    End If
                    
                    If .SizeBi <> wdUndefined Then
                        .SizeBi = .SizeBi + 1
                    End If
                End With
            Next charIndex

            ' Collapse the duplicate range to its end to continue searching forward
            searchRange.Collapse wdCollapseEnd
        Loop
    End With

End Sub
Sub MatchParenthesesToPreviousWord()
    Dim rng As Range
    Dim prevWordRng As Range
    Dim targetSize As Single
    Dim targetSizeBi As Single
    
    Set rng = ActiveDocument.Content
    
    ' Clear existing formatting from previous searches
    rng.Find.ClearFormatting
    
    With rng.Find
        .Text = "\(*\)"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        
        ' Loop through all matches found in the document
        Do While .Execute
            ' Create a temporary range starting right before the found parenthesis
            Set prevWordRng = rng.Duplicate
            prevWordRng.Collapse wdCollapseStart
            
            ' Move the start backward to capture the character/word before the parenthesis
            prevWordRng.MoveStart wdWord, -1
            
            ' Fetch the font sizes of the preceding text
            targetSize = prevWordRng.Font.Size
            targetSizeBi = prevWordRng.Font.SizeBi
            
            ' Apply the retrieved font sizes to the current parenthesis and its content
            ' Check for wdUndefined in case the preceding word has mixed sizes
            If targetSize <> 9999999 Then
                rng.Font.Size = targetSize
            End If
            
            If targetSizeBi <> 9999999 Then
                rng.Font.SizeBi = targetSizeBi
            End If
            
            ' Collapse the range to the end of the current match to continue searching
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub
Sub ConvertEnglishToHebrewPerfect()
    Dim i As Long
    Dim currentChar As String
    Dim resultText As String
    Dim selectedText As String
    
    ' ????? ?? ???? ????
    If Selection.Type = wdSelectionNormal Then
        selectedText = Selection.Text
        resultText = ""
        
        ' ???? ?? ??? ?? ?????? ??????
        For i = 1 To Len(selectedText)
            currentChar = Mid(selectedText, i, 1)
            
            Select Case currentChar
                ' ???? ?????? ??????
                Case "q", "Q": resultText = resultText & ChrW(1511) ' ?
                Case "w", "W": resultText = resultText & ChrW(1512) ' ?
                Case "e", "E": resultText = resultText & ChrW(1488) ' ?
                Case "r", "R": resultText = resultText & ChrW(1496) ' ?
                Case "t", "T": resultText = resultText & ChrW(1493) ' ?
                Case "y", "Y": resultText = resultText & ChrW(1503) ' ?
                Case "u", "U": resultText = resultText & ChrW(1501) ' ?
                Case "i", "I": resultText = resultText & ChrW(1505) ' ?
                Case "o", "O": resultText = resultText & ChrW(91)   ' [
                Case "p", "P": resultText = resultText & ChrW(93)   ' ]
                Case "[": resultText = resultText & ChrW(93)        ' ????? ????
                Case "]": resultText = resultText & ChrW(91)        ' ????? ????
                
                ' ???? ????? ??????
                Case "a", "A": resultText = resultText & ChrW(1513) ' ?
                Case "s", "S": resultText = resultText & ChrW(1491) ' ?
                Case "d", "D": resultText = resultText & ChrW(1490) ' ?
                Case "f", "F": resultText = resultText & ChrW(1499) ' ?
                Case "g", "G": resultText = resultText & ChrW(1506) ' ?
                Case "h", "H": resultText = resultText & ChrW(1497) ' ?
                Case "j", "J": resultText = resultText & ChrW(1495) ' ?
                Case "k", "K": resultText = resultText & ChrW(1500) ' ?
                Case "l", "L": resultText = resultText & ChrW(1509) ' ?
                Case ";", ":": resultText = resultText & ChrW(1507) ' ?
                Case "'", """": resultText = resultText & ChrW(44)   ' ,
                
                ' ???? ?????? ??????
                Case "z", "Z": resultText = resultText & ChrW(1494) ' ?
                Case "x", "X": resultText = resultText & ChrW(1505) ' ?
                Case "c", "C": resultText = resultText & ChrW(1489) ' ?
                Case "v", "V": resultText = resultText & ChrW(1492) ' ?
                Case "b", "B": resultText = resultText & ChrW(1504) ' ?
                Case "n", "N": resultText = resultText & ChrW(1502) ' ?
                Case "m", "M": resultText = resultText & ChrW(1510) ' ?
                Case ",": resultText = resultText & ChrW(1514)        ' ?
                Case ".": resultText = resultText & ChrW(1509)        ' ?
                Case "/": resultText = resultText & ChrW(46)          ' .
                
                ' ????? ????? ?????? ??? ????? (??????, ?????? ???')
                Case Else: resultText = resultText & currentChar
            End Select
        Next i
        
        ' ????? ????? ?????
        Selection.Text = resultText
    End If
End Sub
Sub IncreaseLeadingByOnePoint()
    Dim selectedParagraph As Paragraph
    
    ' Check if there is an active selection
    If Selection.Type = wdSelectionIP Then
        MsgBox "Please select some text first.", vbExclamation, "No Selection"
        Exit Sub
    End If
    
    ' Optimize performance and prevent screen flickering
    Application.ScreenUpdating = False
    
    On Error Resume Next ' Soft-skip errors if a text box or unsupported object is encountered
    
    ' Loop through each paragraph in the current selection
    For Each selectedParagraph In Selection.Paragraphs
        With selectedParagraph
            ' If line spacing is already set to Exactly or At Least (Points)
            If .LineSpacingRule = wdLineSpaceExactly Or .LineSpacingRule = wdLineSpaceAtLeast Then
                .LineSpacing = .LineSpacing + 1
            Else
                ' If it's standard/relative spacing (e.g., Single, 1.5),
                ' convert the current font size to points to set an exact baseline
                Dim currentFontSize As Single
                currentFontSize = selectedParagraph.Range.Font.Size
                
                ' Set to exact spacing and add 1 point extra
                .LineSpacingRule = wdLineSpaceExactly
                .LineSpacing = currentFontSize + 1
            End If
        End With
    Next selectedParagraph
    
    On Error GoTo 0 ' Reset error handling
    Application.ScreenUpdating = True
End Sub
Sub DecreaseLeadingByOnePoint()
    Dim selectedParagraph As Paragraph
    
    ' Check if there is an active selection
    If Selection.Type = wdSelectionIP Then
        MsgBox "Please select some text first.", vbExclamation, "No Selection"
        Exit Sub
    End If
    
    ' Optimize performance and prevent screen flickering
    Application.ScreenUpdating = False
    
    On Error Resume Next ' Soft-skip errors if a text box or unsupported object is encountered
    
    ' Loop through each paragraph in the current selection
    For Each selectedParagraph In Selection.Paragraphs
        With selectedParagraph
            ' If line spacing is already set to Exactly or At Least (Points)
            If .LineSpacingRule = wdLineSpaceExactly Or .LineSpacingRule = wdLineSpaceAtLeast Then
                ' Ensure we don't drop below 1 point of spacing
                If .LineSpacing > 1 Then
                    .LineSpacing = .LineSpacing - 1
                End If
            Else
                ' If it's standard/relative spacing (e.g., Single, 1.5),
                ' convert the current font size to points to set an exact baseline
                Dim currentFontSize As Single
                currentFontSize = selectedParagraph.Range.Font.Size
                
                ' Set to exact spacing and subtract 1 point
                .LineSpacingRule = wdLineSpaceExactly
                If currentFontSize > 1 Then
                    .LineSpacing = currentFontSize - 1
                Else
                    .LineSpacing = 1
                End If
            End If
        End With
    Next selectedParagraph
    
    On Error GoTo 0 ' Reset error handling
    Application.ScreenUpdating = True
End Sub
Sub HighlightFootnoteMarkers()
    Dim fnote As Footnote
    Dim docStory As Range
    
    ' Quick safety check
    If ActiveDocument.Footnotes.Count = 0 Then
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' 1. Highlight footnote markers inside the main body text
    On Error Resume Next
    For Each fnote In ActiveDocument.Footnotes
        fnote.Reference.HighlightColorIndex = wdYellow
    Next fnote
    On Error GoTo 0
    
    ' 2. Highlight matching markers inside the footnote area safely
    On Error Resume Next
    For Each docStory In ActiveDocument.StoryRanges
        If docStory.StoryType = wdFootnotesStory Then
            
            Options.DefaultHighlightColorIndex = wdYellow
            
            With docStory.Find
                .Text = "^f"
                .Replacement.Text = "^&"
                .Replacement.Highlight = True
                .Forward = True
                .Wrap = wdFindStop
                .Format = True
                .Execute Replace:=wdReplaceAll
            End With
            
        End If
    Next docStory
    On Error GoTo 0
    
    Application.ScreenUpdating = True
End Sub
Sub UnhighlightFootnoteMarkers()
    Dim fnote As Footnote
    Dim docStory As Range
    
    ' Quick safety check
    If ActiveDocument.Footnotes.Count = 0 Then
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' 1. Clear highlighting from footnote markers inside the main body text
    On Error Resume Next
    For Each fnote In ActiveDocument.Footnotes
        If fnote.Reference.HighlightColorIndex <> wdNoHighlight Then
            fnote.Reference.HighlightColorIndex = wdNoHighlight
        End If
    Next fnote
    On Error GoTo 0
    
    ' 2. Clear highlighting from the matching markers inside the footnote area safely
    On Error Resume Next
    For Each docStory In ActiveDocument.StoryRanges
        If docStory.StoryType = wdFootnotesStory Then
            
            With docStory.Find
                .Text = "^f"
                .Highlight = True
                .Replacement.Text = "^&"
                .Replacement.Highlight = False
                .Forward = True
                .Wrap = wdFindStop
                .Format = True
                .Execute Replace:=wdReplaceAll
            End With
            
        End If
    Next docStory
    On Error GoTo 0
    
    Application.ScreenUpdating = True
End Sub
Sub OpenMyWebsite()
    Dim targetURL As String
    targetURL = "https://www.torahpublishing.com" ' <-- Change to your website
    
    ' Opens the URL in your computer's default web browser
    ActiveDocument.FollowHyperlink Address:=targetURL, NewWindow:=True
End Sub

Sub CalculateSelectedGematria()
    Dim selectedText As String
    Dim charIndex As Long
    Dim charCode As Long
    Dim totalValue As Long
    Dim letterValue As Integer
    
    ' Check if there is an active text selection
    If Selection.Type = wdSelectionIP Then
        MsgBox "Please select some Hebrew text first.", vbExclamation, "No Selection"
        Exit Sub
    End If
    
    selectedText = Selection.Text
    totalValue = 0
    
    ' Loop through each character using its direct Unicode value
    For charIndex = 1 To Len(selectedText)
        charCode = AscW(Mid(selectedText, charIndex, 1))
        letterValue = GetHebrewUnicodeValue(charCode)
        totalValue = totalValue + letterValue
    Next charIndex
    
    ' Display the final calculation
    If totalValue > 0 Then
        MsgBox "The numerical value of the selected text is: " & totalValue, vbInformation, "Calculation Result"
    Else
        MsgBox "No valid Hebrew letters were recognized in the selection.", vbExclamation, "Error"
    End If
End Sub

' Helper function using standard Unicode decimal values for the Hebrew alphabet
Private Function GetHebrewUnicodeValue(code As Long) As Integer
    Select Case code
        Case 1488: GetHebrewUnicodeValue = 1   ' Alef (?)
        Case 1489: GetHebrewUnicodeValue = 2   ' Bet (?)
        Case 1490: GetHebrewUnicodeValue = 3   ' Gimel (?)
        Case 1491: GetHebrewUnicodeValue = 4   ' Dalet (?)
        Case 1492: GetHebrewUnicodeValue = 5   ' He (?)
        Case 1493: GetHebrewUnicodeValue = 6   ' Vav (?)
        Case 1494: GetHebrewUnicodeValue = 7   ' Zayin (?)
        Case 1495: GetHebrewUnicodeValue = 8   ' Chet (?)
        Case 1496: GetHebrewUnicodeValue = 9   ' Tet (?)
        Case 1497: GetHebrewUnicodeValue = 10  ' Yod (?)
        Case 1499, 1498: GetHebrewUnicodeValue = 20 ' Kaf / Final Kaf (?, ?)
        Case 1500: GetHebrewUnicodeValue = 30  ' Lamed (?)
        Case 1502, 1501: GetHebrewUnicodeValue = 40 ' Mem / Final Mem (?, ?)
        Case 1504, 1503: GetHebrewUnicodeValue = 50 ' Nun / Final Nun (?, ?)
        Case 1505: GetHebrewUnicodeValue = 60  ' Samekh (?)
        Case 1506: GetHebrewUnicodeValue = 70  ' Ayin (?)
        Case 1508, 1507: GetHebrewUnicodeValue = 80 ' Pe / Final Pe (?, ?)
        Case 1510, 1509: GetHebrewUnicodeValue = 90 ' Tsadi / Final Tsadi (?, ?)
        Case 1511: GetHebrewUnicodeValue = 100 ' Qof (?)
        Case 1512: GetHebrewUnicodeValue = 200 ' Resh (?)
        Case 1513: GetHebrewUnicodeValue = 300 ' Shin / Sin (?)
        Case 1514: GetHebrewUnicodeValue = 400 ' Tav (?)
        Case Else: GetHebrewUnicodeValue = 0   ' Ignore vowels, spaces, and punctuation
    End Select
End Function
Sub InsertNikud(unicodeChar As String)
    ' ???????? ??? ?????? ?? ????? ?????? ????
    Selection.TypeText Text:=ChrW(Val("&H" & unicodeChar))
End Sub

' ???????? ??? ?????? ????? ?????? ????? ????? ??????
Function EncodeURL(str As String) As String
    Dim i As Integer
    Dim charCode As Long
    Dim result As String
    result = ""
    
    For i = 1 To Len(str)
        charCode = AscW(Mid(str, i, 1))
        If (charCode >= 48 And charCode <= 57) Or (charCode >= 65 And charCode <= 90) Or (charCode >= 97 And charCode <= 122) Then
            result = result & Mid(str, i, 1)
        ElseIf charCode = 32 Then
            result = result & "%20"
        Else
            result = result & "%u" & Right("0000" & Hex(charCode), 4)
        End If
    Next i
    EncodeURL = result
End Function
Sub ShrinkSquareBracketsBilingualSilent()
    Dim rng As Range
    Set rng = ActiveDocument.Content
    
    ' Clear existing formatting from previous searches
    rng.Find.ClearFormatting
    
    With rng.Find
        ' Wildcard pattern updated to look for literal [ and ]
        .Text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        
        ' Loop through all matches found in the document
        Do While .Execute
            ' Shrink regular text (English/Latin scripts)
            rng.Font.Size = rng.Font.Size - 1
            
            ' Shrink complex scripts text (Hebrew/Right-to-Left scripts)
            rng.Font.SizeBi = rng.Font.SizeBi - 1
            
            ' Collapse the range to the end of the current match to continue searching
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub
Sub IncreaseSquareBracketsBilingualSilent()
    Dim rng As Range
    Set rng = ActiveDocument.Content
    
    ' Clear existing formatting from previous searches
    rng.Find.ClearFormatting
    
    With rng.Find
        ' Wildcard pattern to look for literal [ and ]
        .Text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        
        ' Loop through all matches found in the document
        Do While .Execute
            ' Increase regular text (English/Latin scripts) by 1 point
            rng.Font.Size = rng.Font.Size + 1
            
            ' Increase complex scripts text (Hebrew/Right-to-Left scripts) by 1 point
            rng.Font.SizeBi = rng.Font.SizeBi + 1
            
            ' Collapse the range to the end of the current match to continue searching
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub

Sub MatchSquareBracketsToPreviousWord()
    Dim rng As Range
    Dim prevWordRng As Range
    Dim targetSize As Single
    Dim targetSizeBi As Single
    
    Set rng = ActiveDocument.Content
    
    ' Clear existing formatting from previous searches
    rng.Find.ClearFormatting
    
    With rng.Find
        ' Wildcard pattern updated to look for literal [ and ]
        .Text = "\[*\]"
        .MatchWildcards = True
        .Forward = True
        .Wrap = wdFindStop
        
        ' Loop through all matches found in the document
        Do While .Execute
            ' Create a temporary range starting right before the found square bracket
            Set prevWordRng = rng.Duplicate
            prevWordRng.Collapse wdCollapseStart
            
            ' Move the start backward to capture the character/word before the square bracket
            prevWordRng.MoveStart wdWord, -1
            
            ' Fetch the font sizes of the preceding text
            targetSize = prevWordRng.Font.Size
            targetSizeBi = prevWordRng.Font.SizeBi
            
            ' Apply the retrieved font sizes to the current square bracket and its content
            ' Check for wdUndefined (9999999) in case the preceding word has mixed sizes
            If targetSize <> 9999999 Then
                rng.Font.Size = targetSize
            End If
            
            If targetSizeBi <> 9999999 Then
                rng.Font.SizeBi = targetSizeBi
            End If
            
            ' Collapse the range to the end of the current match to continue searching
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub
Sub InsertHebrewFootnote()
    ' Check if there is an active document open
    If Documents.Count > 0 Then
        ' Insert a footnote at the current cursor position
        Dim myFootnote As Footnote
        Set myFootnote = Selection.Footnotes.Add(Range:=Selection.Range)
        
        ' Set the text direction of the footnote paragraph to Right-to-Left
        myFootnote.Range.ParagraphFormat.ReadingOrder = wdReadingOrderRightToLeft
        
        ' Set the alignment to the right side
        myFootnote.Range.ParagraphFormat.Alignment = wdAlignParagraphRight
        
        ' Move the cursor inside the footnote so you can start typing immediately
        myFootnote.Range.Select
        Selection.Collapse Direction:=wdCollapseEnd
    End If
End Sub
Sub InsertEnglishFootnote()
    If Documents.Count > 0 Then
        Dim myFootnote As Footnote
        
        ' 1. Insert the footnote at the current position
        Set myFootnote = Selection.Footnotes.Add(Range:=Selection.Range)
        
        ' 2. Force Left-to-Right reading order and Left alignment
        With myFootnote.Range.ParagraphFormat
            .ReadingOrder = wdReadingOrderLeftToRight
            .Alignment = wdAlignParagraphLeft
        End With
        
        ' 3. Select the footnote text area
        myFootnote.Range.Select
        Selection.Collapse Direction:=wdCollapseStart
        
        ' 4. Send a physical keyboard stroke to move the cursor to the right of the marker
        SendKeys "{RIGHT}"
    End If
End Sub
Sub ApplyCitationStyleToParentheses()
    Dim doc As Document
    Set doc = ActiveDocument
    
    ' ????? ??????? "???? ????" ??????? ???? ??????? ??? ????? ????? ????
    Dim styleName As String
    styleName = ChrW(1502) & ChrW(1512) & ChrW(1488) & ChrW(1492) & " " & ChrW(1502) & ChrW(1511) & ChrW(1493) & ChrW(1501)
    
    Dim charStyle As Style
    On Error Resume Next
    ' ????? ??? ?????? ??? ????
    Set charStyle = doc.Styles(styleName)
    On Error GoTo 0
    
    ' ?? ?????? ?? ????, ????? ????
    If charStyle Is Nothing Then
        Set charStyle = doc.Styles.Add(Name:=styleName, Type:=wdStyleTypeCharacter)
        With charStyle.Font
            .Size = 9
            .SizeBi = 9 ' ????? ???? 9 ???? ?????
        End With
    End If
    
    ' ????? ????? ?????? ???????
    Dim rng As Range
    Set rng = doc.Content
    
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        
        ' ????? ??????? ??????
        .Text = "\(*\)"
        .MatchWildcards = True
        
        ' ???? ??????
        .Replacement.Style = doc.Styles(styleName)
        
        ' ????? ??????
        .Execute Replace:=wdReplaceAll
    End With
    
    ' ????? ???? ?????? ????? ???????
    Dim msg As String
    msg = "Style changes to the " & ChrW(1502) & ChrW(1512) & ChrW(1488) & ChrW(1492) & " " & ChrW(1502) & ChrW(1511) & ChrW(1493) & ChrW(1501) & " can be made in the Style section located in the Home Tab."
    
    MsgBox msg, vbInformation, "Process Completed"
End Sub
Sub ApplyCitationStyleToSquareBrackets()
    Dim doc As Document
    Set doc = ActiveDocument
    
    ' ????? ?? ?????? "???? ?????? []" ??????? ???? ?? ?????? ????? ????? ?-VBA
    Dim styleName As String
    styleName = ChrW(1502) & ChrW(1512) & ChrW(1488) & ChrW(1492) & " " & _
                ChrW(1502) & ChrW(1511) & ChrW(1493) & ChrW(1501) & " []"
    
    Dim charStyle As Style
    On Error Resume Next
    ' ????? ??? ?????? ??? ???? ?????
    Set charStyle = doc.Styles(styleName)
    On Error GoTo 0
    
    ' ?? ?????? ?? ????, ????? ???? ?????? ?? (Character Style)
    If charStyle Is Nothing Then
        Set charStyle = doc.Styles.Add(Name:=styleName, Type:=wdStyleTypeCharacter)
        With charStyle.Font
            .Size = 9
            .SizeBi = 9 ' ????? ???? 9 ?? ???? ???? ????? ?????
        End With
    End If
    
    ' ????? ????? ?????? ??? ?????
    Dim rng As Range
    Set rng = doc.Content
    
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        
        ' ????? ??????? ??????? ?? ???? ?????? ??????? ????? ??????
        .Text = "\[*\]"
        .MatchWildcards = True
        
        ' ???? ?????? ???? ?? ??????? ??????
        .Replacement.Style = doc.Styles(styleName)
        
        ' ????? ?????? ??? ?????
        .Execute Replace:=wdReplaceAll
    End With
    
    ' ????? ???? ?????? ?? ?? ?????? ???????
    Dim msg As String
    msg = "The macro has finished applying the style to all square brackets [ ]." & vbCrLf & _
          "You can modify the '" & styleName & "' style directly from the Home tab."
          
    MsgBox msg, vbInformation, "Process Completed"
End Sub

Sub RemoveNikudFromSelection()
    Dim i As Long
    Dim charCode As Long
    Dim selRange As Range
    Dim undoObj As UndoRecord
    
    ' ????? ???? ????? ?????
    Set selRange = Selection.Range
    
    ' ?? ?? ???? ????, ?????? ?? ???? ??? ????? ??????
    If selRange.start = selRange.End Then
        MsgBox (ChrW(1488) & ChrW(1504) & ChrW(1488) & " " & ChrW(1489) & ChrW(1495) & ChrW(1512) & ChrW(1493) & " " & ChrW(1511) & ChrW(1493) & ChrW(1491) & ChrW(1501) & " " & ChrW(1488) & ChrW(1514) & " " & ChrW(1492) & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496) & " " & ChrW(1513) & ChrW(1502) & ChrW(1502) & ChrW(1504) & ChrW(1493) & " " & ChrW(1489) & ChrW(1512) & ChrW(1510) & ChrW(1493) & ChrW(1504) & ChrW(1499) & ChrW(1501) & " " & ChrW(1500) & ChrW(1492) & ChrW(1505) & ChrW(1497) & ChrW(1512) & " " & ChrW(1504) & ChrW(1497) & ChrW(1511) & ChrW(1493) & ChrW(1491) & "."), vbExclamation, (ChrW(1500) & ChrW(1488) & " " & ChrW(1504) & ChrW(1489) & ChrW(1495) & ChrW(1512) & " " & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496))
        Exit Sub
    End If
    
    ' ????? ????? ??? ?????? ???????
    Application.ScreenUpdating = False
    
    ' ????? ????? ????? (Undo) ??? ???? ?? ??????
    Set undoObj = Application.UndoRecord
    undoObj.StartCustomRecord (ChrW(1492) & ChrW(1505) & ChrW(1512) & ChrW(1514) & " " & ChrW(1504) & ChrW(1497) & ChrW(1511) & ChrW(1493) & ChrW(1491))
    
    ' ???? ?? ?????? ????? ????? ????? ??????
    For i = selRange.Characters.Count To 1 Step -1
        charCode = AscW(selRange.Characters(i).Text)
        ' ????? ??? ??? ??? ????? ?????? ??????? ??????
        If charCode >= 1456 And charCode <= 1479 Then
            selRange.Characters(i).Delete
        End If
    Next i
    
    ' ????? ????? ??????
    undoObj.EndCustomRecord
    
    Application.ScreenUpdating = True
    MsgBox (ChrW(1492) & ChrW(1504) & ChrW(1497) & ChrW(1511) & ChrW(1493) & ChrW(1491) & " " & ChrW(1492) & ChrW(1493) & ChrW(1505) & ChrW(1512) & " " & ChrW(1489) & ChrW(1492) & ChrW(1510) & ChrW(1500) & ChrW(1495) & ChrW(1492) & " " & ChrW(1502) & ChrW(1492) & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496) & " " & ChrW(1492) & ChrW(1504) & ChrW(1489) & ChrW(1495) & ChrW(1512) & "! " & ChrW(1504) & ChrW(1497) & ChrW(1514) & ChrW(1503) & " " & ChrW(1500) & ChrW(1489) & ChrW(1496) & ChrW(1500) & " " & ChrW(1489) & ChrW(1488) & ChrW(1502) & ChrW(1510) & ChrW(1506) & ChrW(1493) & ChrW(1514) & " Ctrl+Z."), vbInformation, (ChrW(1505) & ChrW(1497) & ChrW(1493) & ChrW(1501))
End Sub
Sub RemoveCantellationMarksFromSelection()
    Dim i As Long
    Dim charCode As Long
    Dim selRange As Range
    Dim undoObj As UndoRecord
    
    ' ????? ???? ????? ?????
    Set selRange = Selection.Range
    
    ' ?? ?? ???? ????, ?????? ?? ????
    If selRange.start = selRange.End Then
        MsgBox (ChrW(1488) & ChrW(1504) & ChrW(1488) & " " & ChrW(1489) & ChrW(1495) & ChrW(1512) & ChrW(1493) & " " & ChrW(1511) & ChrW(1493) & ChrW(1491) & ChrW(1501) & " " & ChrW(1488) & ChrW(1514) & " " & ChrW(1492) & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496) & " " & ChrW(1513) & ChrW(1502) & ChrW(1502) & ChrW(1504) & ChrW(1493) & " " & ChrW(1489) & ChrW(1512) & ChrW(1510) & ChrW(1493) & ChrW(1504) & ChrW(1499) & ChrW(1501) & " " & ChrW(1500) & ChrW(1492) & ChrW(1505) & ChrW(1497) & ChrW(1512) & " " & ChrW(1496) & ChrW(1506) & ChrW(1502) & ChrW(1497) & " " & ChrW(1502) & ChrW(1511) & ChrW(1512) & ChrW(1488) & "."), vbExclamation, (ChrW(1500) & ChrW(1488) & " " & ChrW(1504) & ChrW(1489) & ChrW(1495) & ChrW(1512) & " " & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496))
        Exit Sub
    End If
    
    ' ????? ????? ??? ?????? ???????
    Application.ScreenUpdating = False
    
    ' ????? ????? ????? (Undo) ??? ???? ?? ??????
    Set undoObj = Application.UndoRecord
    undoObj.StartCustomRecord (ChrW(1492) & ChrW(1505) & ChrW(1512) & ChrW(1514) & " " & ChrW(1496) & ChrW(1506) & ChrW(1502) & ChrW(1497) & " " & ChrW(1502) & ChrW(1511) & ChrW(1512) & ChrW(1488))
    
    ' ???? ?? ?????? ????? ????? ????? ??????
    For i = selRange.Characters.Count To 1 Step -1
        charCode = AscW(selRange.Characters(i).Text)
        
        ' ????? ??? ??? ??? ????? ?? ???? ????? ????
        If charCode >= 1425 And charCode <= 1455 Then
            selRange.Characters(i).Delete
        End If
    Next i
    
    ' ????? ????? ??????
    undoObj.EndCustomRecord
    
    Application.ScreenUpdating = True
    MsgBox (ChrW(1496) & ChrW(1506) & ChrW(1502) & ChrW(1497) & " " & ChrW(1492) & ChrW(1502) & ChrW(1511) & ChrW(1512) & ChrW(1488) & " " & ChrW(1492) & ChrW(1493) & ChrW(1505) & ChrW(1512) & ChrW(1493) & " " & ChrW(1489) & ChrW(1492) & ChrW(1510) & ChrW(1500) & ChrW(1495) & ChrW(1492) & " " & ChrW(1502) & ChrW(1492) & ChrW(1496) & ChrW(1511) & ChrW(1505) & ChrW(1496) & " " & ChrW(1492) & ChrW(1504) & ChrW(1489) & ChrW(1495) & ChrW(1512) & "! " & ChrW(1504) & ChrW(1497) & ChrW(1514) & ChrW(1503) & " " & ChrW(1500) & ChrW(1489) & ChrW(1496) & ChrW(1500) & " " & ChrW(1489) & ChrW(1488) & ChrW(1502) & ChrW(1510) & ChrW(1506) & ChrW(1493) & ChrW(1514) & " Ctrl+Z."), vbInformation, (ChrW(1505) & ChrW(1497) & ChrW(1493) & ChrW(1501))
End Sub
Sub CreateAndApplyTorahHeadingToCurrentParagraph()
    Dim doc As Document
    Dim myStyle As Style
    Dim styleExists As Boolean
    Dim styleName As String
    Dim undoObj As UndoRecord
    Dim targetParagraph As Paragraph
    
    Set doc = ActiveDocument
    styleName = "TorahHeading1"
    styleExists = False
    
    ' ????? ????? ????? (Undo) ??? ???? ?? ??????
    Set undoObj = Application.UndoRecord
    undoObj.StartCustomRecord "???? ????? ????? ????"
    
    ' 1. ????? ??? ?????? ??? ???? ?????
    On Error Resume Next
    Set myStyle = doc.Styles(styleName)
    If Not myStyle Is Nothing Then
        styleExists = True
    End If
    On Error GoTo 0
    
    ' ?? ?????? ?? ????, ????? ?????? ????
    If Not styleExists Then
        Set myStyle = doc.Styles.Add(Name:=styleName, Type:=wdStyleTypeParagraph)
        
        ' ?????? ????
        With myStyle.Font
            .Name = "FrankRuehl"
            .Size = 14
            .Bold = True
        End With
        
        ' ?????? ????
        With myStyle.ParagraphFormat
            .Alignment = wdAlignParagraphCenter
            .SpaceBefore = 24
            .SpaceAfter = 6
        End With
    End If
    
    ' 2. ???? ?????? ?? ????? ??????? ??? ???? ???? ?????? ????? ????
    Set targetParagraph = Selection.Paragraphs(1)
    
    ' ????? ????? ???? ???? ???? ?????? ????? ?????? ???
    targetParagraph.Range.Font.Reset
    targetParagraph.Range.ParagraphFormat.Reset
    
    ' ???? ?????? ????
    targetParagraph.Style = doc.Styles(styleName)
    
    ' ????? ????? ??????
    undoObj.EndCustomRecord
End Sub
Sub FinalForceTorahHeading2()
    Dim doc As Document
    Dim myStyle As Style
    Dim styleName As String
    Dim undoObj As UndoRecord
    Dim targetParagraph As Paragraph
    
    Set doc = ActiveDocument
    styleName = "TorahHeading2"
    
    Set undoObj = Application.UndoRecord
    undoObj.StartCustomRecord "Ultimate Force Torah Heading 2"
    
    ' 1. Handle Style Sheet
    On Error Resume Next
    Set myStyle = doc.Styles(styleName)
    If myStyle Is Nothing Then
        Set myStyle = doc.Styles.Add(Name:=styleName, Type:=wdStyleTypeParagraph)
    End If
    On Error GoTo 0
    
    ' Set style for BOTH English and Hebrew engines
    With myStyle.Font
        .Name = "FrankRuehl"
        .NameBi = "FrankRuehl" ' Forces Hebrew Font
        .Size = 16
        .SizeBi = 16          ' Forces Hebrew Font Size
        .Bold = True
        .Color = wdColorBlack
    End With
    
    With myStyle.ParagraphFormat
        .Alignment = wdAlignParagraphCenter
        .SpaceBefore = 8
        .SpaceAfter = 16
    End With
    
    ' 2. Target current paragraph and clear overrides
    Set targetParagraph = Selection.Paragraphs(1)
    targetParagraph.Range.Font.Reset
    targetParagraph.Range.ParagraphFormat.Reset
    
    ' Apply Style
    targetParagraph.Style = doc.Styles(styleName)
    
    ' 3. Brute force BOTH text engines directly on the text
    With targetParagraph.Range.Font
        .Name = "FrankRuehl"
        .NameBi = "FrankRuehl" ' Hard override for Hebrew Font
        .Size = 16
        .SizeBi = 16          ' Hard override for Hebrew Size
        .Bold = True
        .Color = wdColorBlack
    End With
    
    undoObj.EndCustomRecord
End Sub
Sub FinalForceTorahHeading3()
    Dim doc As Document
    Dim myStyle As Style
    Dim styleName As String
    Dim undoObj As UndoRecord
    Dim targetParagraph As Paragraph
    
    Set doc = ActiveDocument
    styleName = "TorahHeading3"
    
    ' ????? ????? ????? (Undo) ??? ???? ?? ??????
    Set undoObj = Application.UndoRecord
    undoObj.StartCustomRecord "Ultimate Force Torah Heading 3"
    
    ' 1. ????? ??? ?????? ????, ??? ?? - ??????
    On Error Resume Next
    Set myStyle = doc.Styles(styleName)
    If myStyle Is Nothing Then
        Set myStyle = doc.Styles.Add(Name:=styleName, Type:=wdStyleTypeParagraph)
    End If
    On Error GoTo 0
    
    ' ????? ??????? ?????? (???? ????? ?????? ?????? - Bi)
    With myStyle.Font
        .Name = "FrankRuehl"
        .NameBi = "FrankRuehl"
        .Size = 13.5
        .SizeBi = 13.5
        .Bold = True
        .Color = wdColorBlack
    End With
    
    ' ?????? ????: ????? ?????, 18 ?????? ????, 0 ?????? ????
    With myStyle.ParagraphFormat
        .Alignment = wdAlignParagraphRight
        .SpaceBefore = 18
        .SpaceAfter = 0
    End With
    
    ' 2. ????? ????? ??????? ?????? ??????? ??????
    Set targetParagraph = Selection.Paragraphs(1)
    targetParagraph.Range.Font.Reset
    targetParagraph.Range.ParagraphFormat.Reset
    
    ' ???? ??????
    targetParagraph.Style = doc.Styles(styleName)
    
    ' 3. ????? ?????? ?? ?????? ????? ?????? ?? ?????
    With targetParagraph.Range.Font
        .Name = "FrankRuehl"
        .NameBi = "FrankRuehl"
        .Size = 13.5
        .SizeBi = 13.5
        .Bold = True
        .Color = wdColorBlack
    End With
    
    ' ????? ????? ??????
    undoObj.EndCustomRecord
End Sub


