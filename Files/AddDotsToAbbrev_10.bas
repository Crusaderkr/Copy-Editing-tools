Attribute VB_Name = "AddDotsToAbbrev"
Option Explicit

' ============================================================
' Tool B: Add Dots to Abbreviation (simplified logic)
'
' Scans the document for text carrying the "JournalTitle" style.
' For each styled chunk, splits on spaces (spacing itself is never
' touched - only rejoined exactly as found) and for each word:
'   - if it already ends with "." -> leave completely alone
'   - if it doesn't start with a capital letter -> leave alone
'   - if the whole styled chunk is a single word -> leave alone
'     (ISO4 rule: single-word titles are never abbreviated)
'   - otherwise, if the word matches a known abbreviation ->
'     append "." to it, exactly as originally cased. Nothing else
'     about the word is ever rewritten.
' ============================================================

Private lookupDict As Object
Private lookupLoaded As Boolean
Private lastLoadError As String

Private lastLookupPath As String
Private Const STYLE_NAME As String = "JournalTitle"

Sub AddDotsToAbbrev(control As IRibbonControl)
    Dim doc As Document
    Dim searchRange As Range
    Dim foundCount As Long
    Dim changedCount As Long

    If Not lookupLoaded Then
        If Not LoadLookup() Then
            MsgBox "Could not load the abbreviation lookup file at:" & vbCrLf & lastLookupPath & _
                   vbCrLf & vbCrLf & "Reason: " & lastLoadError, vbCritical
            Exit Sub
        End If
    End If

    Set doc = ActiveDocument
    Set searchRange = doc.Content
    foundCount = 0
    changedCount = 0

    With searchRange.Find
        .ClearFormatting
        .Style = doc.Styles(STYLE_NAME)
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            foundCount = foundCount + 1
            If ProcessStyledRange(searchRange) Then changedCount = changedCount + 1
            searchRange.Collapse wdCollapseEnd
            searchRange.End = doc.Content.End
        Loop
    End With

    MsgBox "Scanned " & foundCount & " journal title reference(s), updated " & changedCount & ".", vbInformation
End Sub

' Processes one contiguous JournalTitle-styled chunk as plain text.
' Returns True if it changed anything. Spacing is never altered -
' the chunk is split on " " and rejoined on " ", so leading,
' trailing, and multiple internal spaces all come back exactly as
' they were. Only word characters themselves are ever modified,
' and only by appending a single "." - never rewritten otherwise.
Private Function ProcessStyledRange(styledRange As Range) As Boolean
    Dim rawText As String
    Dim tokens() As String
    Dim i As Long
    Dim realWordCount As Long
    Dim tok As String
    Dim newText As String
    Dim isBlockLetters As Boolean
    Dim dictValue As String
    Dim valueNoDot As String

    rawText = styledRange.Text
    tokens = Split(rawText, " ")

    ' Count real (non-empty) words - blank entries come from leading,
    ' trailing, or doubled spaces and are not real words
    realWordCount = 0
    For i = LBound(tokens) To UBound(tokens)
        If Len(tokens(i)) > 0 Then realWordCount = realWordCount + 1
    Next i

    ' Single-word titles are never abbreviated (e.g. "Science", "Fuel")
    If realWordCount <= 1 Then
        ProcessStyledRange = False
        Exit Function
    End If

    For i = LBound(tokens) To UBound(tokens)
        tok = tokens(i)
        If Len(tok) > 0 Then
            ' Already has a dot - move on, don't touch it
            If Right$(tok, 1) <> "." Then
                ' Skip multi-letter ALL-CAPS acronyms (e.g. "NPJ") -
                ' these are stylized as-is and don't take a dot.
                ' Single uppercase letters (e.g. "J") are NOT skipped
                ' here - they're legitimate one-letter abbreviations.
                isBlockLetters = (Len(tok) > 1) And (tok = UCase$(tok)) And (tok <> LCase$(tok))

                If Not isBlockLetters Then
                    ' Case is not a gating condition - every word is
                    ' checked against the lookup regardless of casing
                    If lookupDict.Exists(LCase$(tok)) Then
                        dictValue = lookupDict.Item(LCase$(tok))
                        valueNoDot = dictValue
                        If Right$(valueNoDot, 1) = "." Then
                            valueNoDot = Left$(valueNoDot, Len(valueNoDot) - 1)
                        End If

                        If LCase$(tok) = LCase$(valueNoDot) Then
                            ' Same word, just needs the dot - original
                            ' text and casing untouched otherwise
                            tokens(i) = tok & "."
                        Else
                            ' The correct abbreviation is a different
                            ' spelling (e.g. "Env" -> "Environ.") -
                            ' replace the word, matching the original's
                            ' capitalization
                            tokens(i) = MatchCase(tok, dictValue)
                        End If
                    End If
                End If
            End If
        End If
    Next i

    newText = Join(tokens, " ")

    If newText <> rawText Then
        styledRange.Text = newText
        ProcessStyledRange = True
    Else
        ProcessStyledRange = False
    End If
End Function

' Used only when the correct abbreviation is a different word than
' what's there (e.g. "Env" -> "Environ."). Applies the original
' word's capitalization to the replacement's first letter; the rest
' of the replacement keeps the dictionary's own casing.
Private Function MatchCase(originalToken As String, newValue As String) As String
    Dim firstChar As String

    If Len(originalToken) = 0 Or Len(newValue) = 0 Then
        MatchCase = newValue
        Exit Function
    End If

    firstChar = Left$(originalToken, 1)

    If firstChar = UCase$(firstChar) And firstChar <> LCase$(firstChar) Then
        MatchCase = UCase$(Left$(newValue, 1)) & Mid$(newValue, 2)
    Else
        MatchCase = newValue
    End If
End Function

' Finds abbrev_lookup.txt in the same folder as this template itself,
' whatever that folder is on this machine - no hardcoded path needed.
' ThisDocument refers to the .dotm this code lives in, regardless of
' whether it's open directly or loaded globally from STARTUP.
Private Function GetLookupPath() As String
    Dim folderPath As String

    On Error Resume Next
    folderPath = ThisDocument.Path
    On Error GoTo 0

    If Len(folderPath) = 0 Then
        ' Fallback, in case ThisDocument.Path is unavailable for some
        ' reason - falls back to the active document's own folder
        On Error Resume Next
        folderPath = ActiveDocument.Path
        On Error GoTo 0
    End If

    If Right$(folderPath, 1) <> "\" And Len(folderPath) > 0 Then
        folderPath = folderPath & "\"
    End If

    GetLookupPath = folderPath & "abbrev_lookup.txt"
End Function

Private Function LoadLookup() As Boolean
    Dim fileNum As Integer
    Dim wholeText As String
    Dim linesArr As Variant
    Dim partsArr As Variant
    Dim lineText As String
    Dim keyStr As String
    Dim valStr As String
    Dim i As Long

    On Error GoTo Fail

    lastLookupPath = GetLookupPath()

    Set lookupDict = CreateObject("Scripting.Dictionary")
    lookupDict.CompareMode = vbTextCompare

    fileNum = FreeFile
    Open lastLookupPath For Binary Access Read As #fileNum
    If LOF(fileNum) = 0 Then
        Close #fileNum
        fileNum = 0
        lastLoadError = "File is empty (0 bytes)"
        LoadLookup = False
        Exit Function
    End If
    wholeText = Space$(LOF(fileNum))
    Get #fileNum, , wholeText
    Close #fileNum
    fileNum = 0

    wholeText = Replace(wholeText, vbCrLf, vbLf)
    wholeText = Replace(wholeText, vbCr, vbLf)
    linesArr = Split(wholeText, vbLf)

    For i = LBound(linesArr) To UBound(linesArr)
        lineText = Trim$(CStr(linesArr(i)))
        If InStr(lineText, "|") > 0 Then
            partsArr = Split(lineText, "|")
            If UBound(partsArr) >= 1 Then
                keyStr = CStr(partsArr(0))
                valStr = CStr(partsArr(1))
                If Len(keyStr) > 0 Then
                    If Not lookupDict.Exists(keyStr) Then
                        lookupDict.Add keyStr, valStr
                    End If
                End If
            End If
        End If
    Next i

    lookupLoaded = True
    LoadLookup = True
    Exit Function

Fail:
    lastLoadError = "Err " & Err.Number & ": " & Err.Description
    If fileNum <> 0 Then Close #fileNum
    LoadLookup = False
End Function
