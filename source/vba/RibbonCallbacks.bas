Attribute VB_Name = "RibbonCallbacks"
Option Explicit
Public Sub TPStatistics(ByVal control As Office.IRibbonControl)
    ShowExtendedDocumentSummaryBox
End Sub
Public Sub TPCombine(ByVal control As Office.IRibbonControl)
    VisualExplorerCombineDocuments
End Sub
Public Sub TPArrange(ByVal control As Office.IRibbonControl)
    RunVisualMergeTool
End Sub
Public Sub TPFootnotes(ByVal control As Office.IRibbonControl)
    ConvertFootnotesToInlineParentheses
End Sub
Public Sub TPAbout(ByVal control As Office.IRibbonControl)
    TPMessageBox TP_PRODUCT & " " & TP_VERSION & vbCrLf & TP_PUBLISHER & vbCrLf & TP_EMAIL, vbInformation, "About " & TP_PRODUCT
End Sub
Public Sub TPHelp(ByVal control As Office.IRibbonControl)
    TPMessageBox "Open an ordinary Word document, then use the TorahPublishing.com tab." & vbCrLf & _
        "Arrange files retains full paths and merges in the displayed order." & vbCrLf & _
        "Footnote conversion creates an unsaved copy; review it before saving." & vbCrLf & _
        "Merge styles, headers and sections may need review." & vbCrLf & _
        "Install/update/remove with Word closed. Restart Word after installation." & vbCrLf & _
        "Office macro policy may require approval from your administrator." & vbCrLf & TP_EMAIL, vbInformation, TP_PRODUCT & " help"
End Sub
Public Sub TPWebsiteVisible(ByVal control As Office.IRibbonControl, ByRef returnedVal As Variant)
    returnedVal = (Len(TP_WEBSITE) > 0)
End Sub
Public Sub TPWebsite(ByVal control As Office.IRibbonControl)
    On Error GoTo Failed
    If Len(TP_WEBSITE) > 0 Then ThisDocument.FollowHyperlink Address:=TP_WEBSITE
    Exit Sub
Failed:
    TPMessageBox Err.Description, vbExclamation, TP_PRODUCT
End Sub


