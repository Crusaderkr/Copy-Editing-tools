Attribute VB_Name = "ArticleTitleSentenceCase"
Option Explicit

' ============================================================
' Article Title -> Sentence case (NER-assisted)
'
' Scans the document for text carrying the "ArticleTitle" style.
' Uses Hugging Face's free NER (Named Entity Recognition) API to
' detect proper nouns (people, organizations, locations) and
' leaves those completely untouched. Everything else follows the
' same positional rules as before:
'   - lowercase by default
'   - first letter of the whole title capitalized
'   - first letter after "." or "?" capitalized
'   - NOT capitalized after ":" or "-"
' ALL-CAPS words (e.g. acronyms like "DNA") are also always left
' untouched, independent of what the API returns.
'
' Known limitation: general NER models are trained mostly on news
' text, so scientific/biological terms (species names, gene
' symbols, chemical names) often won't be recognized as entities.
' This can be layered in later using italic formatting as a signal
' instead, since species names are conventionally italicized.
' ============================================================

Private Const STYLE_NAME As String = "ArticleTitle"
Private Const HF_TOKEN As String = "Your_HuggingFace_Token"
Private Const HF_MODEL_URL As String = "https://api-inference.huggingface.co/models/dslim/bert-base-NER"

Sub ArticleTitleSentenceCase(control As IRibbonControl)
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
        .Style = doc.Styles(STYLE_NAME)
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        Do While .Execute
            foundCount = foundCount + 1
            If ProcessArticleTitleRange(searchRange) Then changedCount = changedCount + 1
            searchRange.Collapse wdCollapseEnd
            searchRange.End = doc.Content.End
        Loop
    End With

    MsgBox "Scanned " & foundCount & " article title reference(s), updated " & changedCount & ".", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Function ProcessArticleTitleRange(styledRange As Range) As Boolean
    Dim rawText As String
    Dim spans() As Long
    Dim spanCount As Long
    Dim newText As String

    rawText = styledRange.Text

    spanCount = GetSkipSpans(rawText, spans)
    newText = ApplySentenceCase(rawText, spans, spanCount)

    If newText <> rawText Then
        styledRange.Text = newText
        ProcessArticleTitleRange = True
    Else
        ProcessArticleTitleRange = False
    End If
End Function

' Combines NER-detected entity spans with ALL-CAPS word spans into
' one list of (start, end) character ranges to leave untouched.
' Offsets are 0-based to match the API's own character offsets.
Private Function GetSkipSpans(ByVal txt As String, ByRef spans() As Long) As Long
    Dim nerSpans() As Long
    Dim nerCount As Long
    Dim capsSpans() As Long
    Dim capsCount As Long
    Dim totalCount As Long
    Dim i As Long

    nerCount = GetNerSpans(txt, nerSpans)

    If IsWholeTextAllCaps(txt) Then
        ' The whole title is in block letters - every individual word
        ' would otherwise look like an "acronym" and nothing would
        ' convert. Skip that protection here so sentence-case applies
        ' throughout; any genuine acronyms lost this way get fixed
        ' manually during review.
        capsCount = 0
    Else
        capsCount = GetAllCapsSpans(txt, capsSpans)
    End If

    totalCount = nerCount + capsCount
    If totalCount = 0 Then
        GetSkipSpans = 0
        Exit Function
    End If

    ReDim spans(totalCount * 2 - 1)
    For i = 0 To nerCount - 1
        spans(i * 2) = nerSpans(i * 2)
        spans(i * 2 + 1) = nerSpans(i * 2 + 1)
    Next i
    For i = 0 To capsCount - 1
        spans((nerCount + i) * 2) = capsSpans(i * 2)
        spans((nerCount + i) * 2 + 1) = capsSpans(i * 2 + 1)
    Next i

    GetSkipSpans = totalCount
End Function

' True if every letter in the text is uppercase (and there's at
' least one letter) - i.e. the whole title is in block letters.
Private Function IsWholeTextAllCaps(ByVal txt As String) As Boolean
    Dim i As Long
    Dim ch As String
    Dim hasLetter As Boolean

    hasLetter = False
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch Like "[A-Za-z]" Then
            hasLetter = True
            If ch <> UCase$(ch) Then
                IsWholeTextAllCaps = False
                Exit Function
            End If
        End If
    Next i
    IsWholeTextAllCaps = hasLetter
End Function

' Finds space-delimited ALL-CAPS words (e.g. "NASA", "DNA") and
' returns their character spans, same (start,end) pair format.
Private Function GetAllCapsSpans(ByVal txt As String, ByRef spans() As Long) As Long
    Dim words() As String
    Dim i As Long
    Dim count As Long
    Dim pos As Long
    Dim w As String

    words = Split(txt, " ")
    ReDim spans(UBound(words) * 2 + 1)
    count = 0
    pos = 0

    For i = LBound(words) To UBound(words)
        w = words(i)
        If Len(w) > 1 Then
            If w = UCase$(w) And w <> LCase$(w) Then
                spans(count * 2) = pos
                spans(count * 2 + 1) = pos + Len(w)
                count = count + 1
            End If
        End If
        pos = pos + Len(w) + 1  ' +1 for the space delimiter
    Next i

    If count = 0 Then
        GetAllCapsSpans = 0
    Else
        ReDim Preserve spans(count * 2 - 1)
        GetAllCapsSpans = count
    End If
End Function

' Calls the Hugging Face NER API. Returns character spans (start,
' end) of detected entities to leave untouched. On any failure
' (network, timeout, rate limit), returns 0 spans so the tool still
' runs using positional rules + ALL-CAPS protection alone.
Private Function GetNerSpans(ByVal txt As String, ByRef spans() As Long) As Long
    Dim http As Object
    Dim jsonBody As String
    Dim responseText As String

    On Error GoTo ApiFail

    jsonBody = "{""inputs"": """ & JsonEscape(txt) & """, ""parameters"": {""aggregation_strategy"": ""simple""}}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", HF_MODEL_URL, False
    http.SetRequestHeader "Authorization", "Bearer " & HF_TOKEN
    http.SetRequestHeader "Content-Type", "application/json"
    ' Generous timeouts - a "cold" model can take 10-30s to spin up
    http.SetTimeouts 5000, 5000, 10000, 35000
    http.Send jsonBody

    responseText = http.ResponseText

    GetNerSpans = ParseNerResponse(responseText, spans)
    Exit Function

ApiFail:
    GetNerSpans = 0
End Function

' Minimal parser tailored to the NER endpoint's known response shape:
' [{"entity_group":"PER","score":0.99,"word":"...","start":12,"end":18}, ...]
' Extracts only the numeric "start" and "end" fields, in order.
Private Function ParseNerResponse(ByVal jsonText As String, ByRef spans() As Long) As Long
    Dim starts() As Long
    Dim ends() As Long
    Dim count As Long
    Dim pos As Long
    Dim startPos As Long
    Dim commaPos As Long
    Dim endLabelPos As Long
    Dim endValStart As Long
    Dim endValEnd As Long
    Dim valStr As String

    On Error GoTo ParseFail

    count = 0
    ReDim starts(200)
    ReDim ends(200)

    pos = 1
    Do
        startPos = InStr(pos, jsonText, Chr$(34) & "start" & Chr$(34) & ":")
        If startPos = 0 Then Exit Do
        startPos = startPos + Len(Chr$(34) & "start" & Chr$(34) & ":")
        commaPos = InStr(startPos, jsonText, ",")
        If commaPos = 0 Then Exit Do
        valStr = Trim$(Mid$(jsonText, startPos, commaPos - startPos))
        If count > UBound(starts) Then ReDim Preserve starts(UBound(starts) + 200)
        starts(count) = CLng(valStr)

        endLabelPos = InStr(commaPos, jsonText, Chr$(34) & "end" & Chr$(34) & ":")
        If endLabelPos = 0 Then Exit Do
        endValStart = endLabelPos + Len(Chr$(34) & "end" & Chr$(34) & ":")
        endValEnd = endValStart
        Do While endValEnd <= Len(jsonText) And Mid$(jsonText, endValEnd, 1) <> "," And Mid$(jsonText, endValEnd, 1) <> "}"
            endValEnd = endValEnd + 1
        Loop
        valStr = Trim$(Mid$(jsonText, endValStart, endValEnd - endValStart))
        If count > UBound(ends) Then ReDim Preserve ends(UBound(ends) + 200)
        ends(count) = CLng(valStr)

        count = count + 1
        pos = endValEnd
    Loop

    If count = 0 Then
        ParseNerResponse = 0
        Exit Function
    End If

    ReDim spans(count * 2 - 1)
    Dim i As Long
    For i = 0 To count - 1
        spans(i * 2) = starts(i)
        spans(i * 2 + 1) = ends(i)
    Next i

    ParseNerResponse = count
    Exit Function

ParseFail:
    ParseNerResponse = 0
End Function

Private Function JsonEscape(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, Chr$(34), "\" & Chr$(34))
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbTab, "\t")
    JsonEscape = s
End Function

' Applies sentence-case rules character by character: lowercase by
' default; capitalize the first letter of the whole title and after
' "." or "?"; never after ":" or "-"; and never touch any character
' that falls within a skip span (NER entity or ALL-CAPS word).
Private Function ApplySentenceCase(ByVal txt As String, spans() As Long, spanCount As Long) As String
    Dim result As String
    Dim i As Long
    Dim ch As String
    Dim capitalizeNext As Boolean
    Dim inSkipSpan As Boolean
    Dim e As Long
    Dim charPos As Long

    result = txt
    capitalizeNext = True

    For i = 1 To Len(result)
        charPos = i - 1  ' 0-based to match API offsets

        inSkipSpan = False
        For e = 0 To spanCount - 1
            If charPos >= spans(e * 2) And charPos < spans(e * 2 + 1) Then
                inSkipSpan = True
                Exit For
            End If
        Next e

        ch = Mid$(result, i, 1)

        If Not inSkipSpan Then
            If ch Like "[A-Za-z]" Then
                If capitalizeNext Then
                    Mid$(result, i, 1) = UCase$(ch)
                Else
                    Mid$(result, i, 1) = LCase$(ch)
                End If
                capitalizeNext = False
            ElseIf ch = "." Or ch = "?" Then
                capitalizeNext = True
            ElseIf ch = ":" Or ch = "-" Then
                capitalizeNext = False
            End If
        End If
    Next i

    ApplySentenceCase = result
End Function
