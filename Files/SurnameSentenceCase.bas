Attribute VB_Name = "SurnameSentenceCase"
Option Explicit

Sub SurnameSentenceCase(control As IRibbonControl)
    Dim doc As Document
    Dim searchRange As Range
    Dim foundCount As Long
    Dim changedCount As Long

    On Error GoTo Fail

    Set doc = ActiveDocument
    Set searchRange = doc.Content
    foundCount = 0
    changedCount = 0

    With searchRange.Find
        .ClearFormatting
        .Style = doc.Styles("Surname")
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            foundCount = foundCount + 1
            If ProcessSurnameRange(searchRange) Then changedCount = changedCount + 1
            searchRange.Collapse wdCollapseEnd
            searchRange.End = doc.Content.End
        Loop
    End With

    MsgBox "Scanned " & foundCount & " surname(s), updated " & changedCount & ".", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

' First letter of each word capitalized, rest lowercased. Hyphens
' and apostrophes are treated as word breaks too, so "o'brien" ->
' "O'Brien" and "smith-jones" -> "Smith-Jones".
Private Function ProcessSurnameRange(styledRange As Range) As Boolean
    Dim rawText As String
    Dim words() As String
    Dim i As Long
    Dim w As String
    Dim newWord As String
    Dim newText As String
    Dim j As Long
    Dim prevChar As String

    rawText = styledRange.Text
    words = Split(rawText, " ")

    For i = LBound(words) To UBound(words)
        w = words(i)
        If Len(w) > 0 Then
            newWord = LCase$(w)

            For j = 1 To Len(newWord)
                If j = 1 Then
                    Mid$(newWord, j, 1) = UCase$(Mid$(newWord, j, 1))
                Else
                    prevChar = Mid$(newWord, j - 1, 1)
                    If prevChar = "-" Or prevChar = "'" Then
                        Mid$(newWord, j, 1) = UCase$(Mid$(newWord, j, 1))
                    End If
                End If
            Next j

            words(i) = newWord
        End If
    Next i

    newText = Join(words, " ")

    If newText <> rawText Then
        styledRange.Text = newText
        ProcessSurnameRange = True
    Else
        ProcessSurnameRange = False
    End If
End Function
