Attribute VB_Name = "RemoveUnderline"
Option Explicit

Sub RemoveUnderline(control As IRibbonControl)
    Dim doc As Document
    Dim searchRange As Range
    Dim foundCount As Long

    On Error GoTo Fail

    Set doc = ActiveDocument
    Set searchRange = doc.Content
    foundCount = 0

    With searchRange.Find
        .ClearFormatting
        .Style = doc.Styles("DOI")
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            foundCount = foundCount + 1
            searchRange.Font.Underline = wdUnderlineNone
            searchRange.Collapse wdCollapseEnd
            searchRange.End = doc.Content.End
        Loop
    End With

    MsgBox "Found " & foundCount & " DOI-styled span(s), underline removed.", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub