VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "UserForm1"
   ClientHeight    =   3040
   ClientLeft      =   105
   ClientTop       =   450
   ClientWidth     =   4590
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Sub ShrinkParenthesesContentSilent()
    Dim rng As Range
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
            ' Shrink the font size of the found text by 1 point
            rng.Font.Size = rng.Font.Size - 1
            
            ' Collapse the range to the end of the current match to continue searching
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub

