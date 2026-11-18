Attribute VB_Name = "DeliveryRibbon"
Option Explicit
Public Sub TPOriginalAction(ByVal control As Office.IRibbonControl)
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
End Sub
Public Sub TPDeliveryAbout(ByVal control As Office.IRibbonControl)
    MsgBox "TorahPublishing 1.1.0" & vbCrLf & "M.M. Publishing" & vbCrLf & "https://www.torahpublishing.com" & vbCrLf & "printyoursefer@gmail.com", vbInformation, "M.M. Publishing"
End Sub
