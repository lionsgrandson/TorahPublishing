Attribute VB_Name = "DeliveryRibbon"
Option Explicit
Public Sub TPOriginalAction(ByVal control As Office.IRibbonControl)
    Dim doc As Document, priorScreen As Boolean, priorUndoLevel As Long, undoLevel As Long
    priorScreen = Application.ScreenUpdating
    priorUndoLevel = Application.UndoRecord.CustomRecordLevel
    On Error GoTo Failed
    If control.Id <> "TPOriginal9_0" And control.Id <> "TPOriginal8_1" Then
        Set doc = TPActiveDocument()
        If control.Id <> "TPOriginal8_0" And control.Id <> "TPOriginal7_0" Then
            If doc.ReadOnly Or doc.ProtectionType <> wdNoProtection Then
                Err.Raise vbObjectError + 2102, TP_PRODUCT, "Use an editable, unprotected document copy."
            End If
        End If
    End If
    Select Case control.Id
        Case "TPOriginal0_1": NormalToolkit.InsertHebrewFootnote
        Case "TPOriginal1_0": NormalToolkit.ApplyCitationStyleToParentheses
        Case "TPOriginal1_1": NormalToolkit.GrowParenthesesBilingualSilent
        Case "TPOriginal1_2": NormalToolkit.MatchParenthesesToPreviousWord
        Case "TPOriginal1_3": NormalToolkit.ShrinkParenthesesBilingualSilent
        Case "TPOriginal1_4": NormalToolkit.ApplyCitationStyleToSquareBrackets
        Case "TPOriginal1_5": NormalToolkit.IncreaseSquareBracketsBilingualSilent
        Case "TPOriginal1_6": NormalToolkit.MatchSquareBracketsToPreviousWord
        Case "TPOriginal1_7": NormalToolkit.ShrinkSquareBracketsBilingualSilent
        Case "TPOriginal3_0": NormalToolkit.CreateAndApplyTorahHeadingToCurrentParagraph
        Case "TPOriginal3_1": NormalToolkit.FinalForceTorahHeading2
        Case "TPOriginal3_2": NormalToolkit.FinalForceTorahHeading3
        Case "TPOriginal4_0": NormalToolkit.DecreaseLeadingByOnePoint
        Case "TPOriginal4_1": NormalToolkit.IncreaseLeadingByOnePoint
        Case "TPOriginal5_0": NormalToolkit.HighlightFootnoteMarkers
        Case "TPOriginal5_1": NormalToolkit.UnhighlightFootnoteMarkers
        Case "TPOriginal6_0": NormalToolkit.RemoveNikudFromSelection
        Case "TPOriginal6_1": NormalToolkit.RemoveCantellationMarksFromSelection
        Case "TPOriginal7_0": NormalToolkit.CalculateSelectedGematria
        Case "TPOriginal8_0": ShowExtendedDocumentSummaryBox
        Case "TPOriginal8_1": RunVisualMergeTool
        Case "TPOriginal9_0": NormalToolkit.OpenMyWebsite
    End Select
    Application.ScreenUpdating = priorScreen
    Exit Sub
Failed:
    Dim detail As String
    detail = Err.Description
    On Error Resume Next
    For undoLevel = Application.UndoRecord.CustomRecordLevel To priorUndoLevel + 1 Step -1
        Application.UndoRecord.EndCustomRecord
    Next undoLevel
    Application.ScreenUpdating = priorScreen
    On Error GoTo 0
    TPMessageBox detail, vbExclamation, TP_PRODUCT
End Sub
Public Sub TPDeliveryAbout(ByVal control As Office.IRibbonControl)
    TPMessageBox "TorahPublishing 1.1.0" & vbCrLf & "M.M. Publishing" & vbCrLf & "https://www.torahpublishing.com" & vbCrLf & "printyoursefer@gmail.com", vbInformation, "M.M. Publishing"
End Sub
