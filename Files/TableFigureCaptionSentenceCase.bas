Attribute VB_Name = "TableFigureCaptionSentenceCase"
Option Explicit

' ============================================================
' Table/Figure Caption -> Sentence case (NER-assisted)
'
' Same logic as Article Title sentence case, applied to BOTH the
' "TableCaption" and "FigureCaption" styles. Either style can be
' absent from a given document without causing an error - it's
' simply skipped.
' ============================================================

Private Const HF_TOKEN As String = "Your_HuggingFace_Token"
Private Const HF_MODEL_URL As String = "https://api-inference.huggingface.co/models/dslim/bert-base-NER"

Sub TableFigureCaptionSentenceCase(control As IRibbonControl)
    Dim doc As Document
    Dim styleNames(1) As String
    Dim totalFound As Long
    Dim totalChanged As Long
    Dim s As Long

    On Error GoTo Fail

    Set doc = ActiveDocument
    styleNames(0) = "TableCaption"
    styleNames(1) = "FigureCaption"

    totalFound = 0
    totalChanged = 0

    For s = 0 To UBound(styleNames)
        If StyleExistsInDoc(doc, styleNames(s)) Then
            Dim searchRange As Range
            Set searchRange = doc.Content
            With searchRange.Find
                .ClearFormatting
                .Style = doc.Styles(styleNames(s))
                .Text = ""
                .Forward = True
                .Wrap = wdFindStop
                Do While .Execute
                    totalFound = totalFound + 1
                    If ProcessCaptionRange(searchRange) Then totalChanged = totalChanged + 1
                    searchRange.Collapse wdCollapseEnd
                    searchRange.End = doc.Content.End
                Loop
            End With
        End If
    Next s

    MsgBox "Scanned " & totalFound & " table/figure caption(s), updated " & totalChanged & ".", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

Private Function StyleExistsInDoc(doc As Document, styleName As String) As Boolean
    Dim st As Style
    On Error Resume Next
    Set st = doc.Styles(styleName)
    StyleExistsInDoc = (Not st Is Nothing)
    On Error GoTo 0
End Function

Private Function ProcessCaptionRange(styledRange As Range) As Boolean
    Dim rawText As String
    Dim spans() As Long
    Dim spanCount As Long
    Dim newText As String

    rawText = styledRange.Text

    spanCount = GetSkipSpans(rawText, spans)
    newText = ApplySentenceCase(rawText, spans, spanCount)

    If newText <> rawText Then
        styledRange.Text = newText
        ProcessCaptionRange = True
    Else
        ProcessCaptionRange = False
    End If
End Function

Private Function GetSkipSpans(ByVal txt As String, ByRef spans() As Long) As Long
    Dim nerSpans() As Long
    Dim nerCount As Long
    Dim capsSpans() As Long
    Dim capsCount As Long
    Dim elemSpans() As Long
    Dim elemCount As Long
    Dim totalCount As Long
    Dim i As Long
    Dim offset As Long

    nerCount = GetNerSpans(txt, nerSpans)
    capsCount = GetAllCapsSpans(txt, capsSpans)
    elemCount = GetElementSymbolSpans(txt, elemSpans)

    ' If most real words look like "acronyms", the caption is just
    ' written in block letters - drop that protection so sentence
    ' case can actually apply
    Dim totalWords As Long
    Dim wordsArr() As String
    Dim wi As Long
    wordsArr = Split(txt, " ")
    totalWords = 0
    For wi = LBound(wordsArr) To UBound(wordsArr)
        If Len(wordsArr(wi)) > 0 Then totalWords = totalWords + 1
    Next wi
    If totalWords > 0 Then
        If capsCount >= totalWords * 0.8 Then
            capsCount = 0
        End If
    End If

    totalCount = nerCount + capsCount + elemCount
    If totalCount = 0 Then
        GetSkipSpans = 0
        Exit Function
    End If

    ReDim spans(totalCount * 2 - 1)
    offset = 0
    For i = 0 To nerCount - 1
        spans(offset * 2) = nerSpans(i * 2)
        spans(offset * 2 + 1) = nerSpans(i * 2 + 1)
        offset = offset + 1
    Next i
    For i = 0 To capsCount - 1
        spans(offset * 2) = capsSpans(i * 2)
        spans(offset * 2 + 1) = capsSpans(i * 2 + 1)
        offset = offset + 1
    Next i
    For i = 0 To elemCount - 1
        spans(offset * 2) = elemSpans(i * 2)
        spans(offset * 2 + 1) = elemSpans(i * 2 + 1)
        offset = offset + 1
    Next i

    GetSkipSpans = totalCount
End Function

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
        pos = pos + Len(w) + 1
    Next i

    If count = 0 Then
        GetAllCapsSpans = 0
    Else
        ReDim Preserve spans(count * 2 - 1)
        GetAllCapsSpans = count
    End If
End Function

Private Function GetElementSymbolSpans(ByVal txt As String, ByRef spans() As Long) As Long
    Dim elements As String
    elements = "H,Li,Na,K,Rb,Cs,Fr,Be,Mg,Ca,Sr,Ba,Ra,B,Al,Ga,In,Tl," & _
               "C,Si,Ge,Sn,Pb,N,P,Sb,Bi,O,S,Se,Te,Po,F,Cl,Br,I," & _
               "Ne,Ar,Kr,Xe,Rn,Sc,Ti,V,Cr,Mn,Fe,Co,Ni,Cu,Zn,Y,Zr," & _
               "Nb,Mo,Tc,Ru,Rh,Pd,Ag,Cd,Hf,Ta,W,Re,Os,Ir,Pt,Au,Hg," & _
               "La,Ce,Pr,Nd,Pm,Sm,Eu,Gd,Tb,Dy,Ho,Er,Tm,Yb,Lu," & _
               "Ac,Th,Pa,U,Np,Pu,Am,Cm,Bk,Cf,Es,Fm,Md,No,Lr"
    Dim exclude As String
    exclude = ",In,As,At,Be,He,No,Am,"

    Dim words() As String
    Dim i As Long, count As Long, pos As Long
    Dim w As String

    words = Split(txt, " ")
    ReDim spans(UBound(words) * 2 + 1)
    count = 0
    pos = 0

    For i = LBound(words) To UBound(words)
        w = words(i)
        If Len(w) >= 1 And Len(w) <= 2 Then
            If InStr(1, "," & elements & ",", "," & w & ",", vbBinaryCompare) > 0 Then
                If InStr(1, exclude, "," & w & ",", vbBinaryCompare) = 0 Then
                    spans(count * 2) = pos
                    spans(count * 2 + 1) = pos + Len(w)
                    count = count + 1
                End If
            End If
        End If
        pos = pos + Len(w) + 1
    Next i

    If count = 0 Then
        GetElementSymbolSpans = 0
    Else
        ReDim Preserve spans(count * 2 - 1)
        GetElementSymbolSpans = count
    End If
End Function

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
    http.SetTimeouts 5000, 5000, 10000, 35000
    http.Send jsonBody

    responseText = http.ResponseText

    GetNerSpans = ParseNerResponse(responseText, spans)
    Exit Function

ApiFail:
    GetNerSpans = 0
End Function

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
        charPos = i - 1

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
