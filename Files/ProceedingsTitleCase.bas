Attribute VB_Name = "ProceedingsTitleCase"
Option Explicit

' Title case: first letter of each word capitalized, rest lowercase,
' except small joining words (in, on, of, the, etc.) stay lowercase -
' unless they're the first or last word of the title, which are
' always capitalized regardless (standard title-case convention).
Sub ProceedingsTitleCase(control As IRibbonControl)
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
        .Style = doc.Styles("Proceeding")
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            foundCount = foundCount + 1
            If ProcessTitleCaseRange(searchRange) Then changedCount = changedCount + 1
            searchRange.Collapse wdCollapseEnd
            searchRange.End = doc.Content.End
        Loop
    End With

    MsgBox "Scanned " & foundCount & " Proceeding title(s), updated " & changedCount & ".", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Function IsJoiningWord(ByVal w As String) As Boolean
    Dim joiners As String
    joiners = ",a,an,the,and,but,or,nor,for,so,yet,as,at,by,in,into," & _
              "of,off,on,onto,out,over,per,to,up,via,with,from,than,till,until,upon,"
    IsJoiningWord = (InStr(1, joiners, "," & LCase$(w) & ",", vbBinaryCompare) > 0)
End Function

Private Function ProcessTitleCaseRange(styledRange As Range) As Boolean
    Dim rawText As String
    Dim words() As String
    Dim i As Long
    Dim w As String
    Dim newWord As String
    Dim newText As String
    Dim lastRealIndex As Long

    rawText = styledRange.Text
    words = Split(rawText, " ")

    ' Find the index of the last non-empty word, so it can always
    ' be capitalized regardless of the joining-word list
    lastRealIndex = -1
    For i = LBound(words) To UBound(words)
        If Len(words(i)) > 0 Then lastRealIndex = i
    Next i

    Dim seenFirstWord As Boolean
    seenFirstWord = False

    For i = LBound(words) To UBound(words)
        w = words(i)
        If Len(w) > 0 Then
            newWord = LCase$(w)

            If (Not seenFirstWord) Or (i = lastRealIndex) Or (Not IsJoiningWord(w)) Then
                Mid$(newWord, 1, 1) = UCase$(Left$(newWord, 1))
            End If

            words(i) = newWord
            seenFirstWord = True
        End If
    Next i

    newText = Join(words, " ")

    If newText <> rawText Then
        styledRange.Text = newText
        ProcessTitleCaseRange = True
    Else
        ProcessTitleCaseRange = False
    End If
End Function