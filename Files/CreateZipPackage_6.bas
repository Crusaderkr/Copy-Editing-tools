Attribute VB_Name = "CreateZipPackage"
Option Explicit

' ============================================================
' Create ZIP: packages the four related files for the active
' document - filename.docx, filename.xml, filename-qa.html,
' filename-compare.docx - into one filename.zip, all in the
' same folder as the active document. Any of the four that
' don't exist on disk are simply skipped (and reported).
'
' The active .docx itself is usually locked against being read
' by another process while Word has it open, so Word makes a
' temporary copy of itself (via SaveAs2, which Word can always
' do to its own open document) and zips that instead - no visible
' closing/reopening from the user's side.
'
' Compression + verification happen in ONE PowerShell call (using
' WScript.Shell.Exec to read its output directly), instead of a
' separate slow Shell.Application COM check - faster and avoids
' the COM timing-race issues that caused unreliable results.
' ============================================================

Sub CreateZipPackage(control As IRibbonControl)
    Dim doc As Document
    Dim folderPath As String
    Dim baseName As String
    Dim zipPath As String
    Dim candidates(3) As String
    Dim filesToZip() As String
    Dim fileCount As Long
    Dim missingList As String
    Dim i As Long

    On Error GoTo Fail

    If Documents.Count = 0 Then
        MsgBox "Please open the document you want to package first.", vbExclamation
        Exit Sub
    End If

    Set doc = ActiveDocument

    If doc.Path = "" Then
        MsgBox "Please save this document first - the tool needs to know which folder to work in.", vbExclamation
        Exit Sub
    End If

    folderPath = doc.Path
    If Right$(folderPath, 1) <> "\" Then folderPath = folderPath & "\"

    If doc.Saved = False Then doc.Save

    baseName = doc.Name
    If LCase$(Right$(baseName, 5)) = ".docx" Then
        baseName = Left$(baseName, Len(baseName) - 5)
    End If

    candidates(0) = folderPath & baseName & ".docx"
    candidates(1) = folderPath & baseName & ".xml"
    candidates(2) = folderPath & baseName & "-qa.html"
    candidates(3) = folderPath & baseName & "-compare.docx"

    ReDim filesToZip(3)
    fileCount = 0
    missingList = ""

    For i = 0 To 3
        If Len(Dir$(candidates(i))) > 0 Then
            filesToZip(fileCount) = candidates(i)
            fileCount = fileCount + 1
        Else
            missingList = missingList & vbCrLf & " - " & Mid$(candidates(i), Len(folderPath) + 1)
        End If
    Next i

    If fileCount = 0 Then
        MsgBox "None of the expected files were found in:" & vbCrLf & folderPath & _
               vbCrLf & "Expected base name: " & baseName, vbCritical
        Exit Sub
    End If

    zipPath = folderPath & baseName & ".zip"
    If Len(Dir$(zipPath)) > 0 Then Kill zipPath

    ' Swap in a temp copy for the docx (Word can read its own open
    ' file even when other processes can't)
    Dim docxIndex As Long
    Dim originalFullName As String
    Dim tempDocxPath As String
    Dim usedTempCopy As Boolean

    docxIndex = -1
    usedTempCopy = False

    For i = 0 To fileCount - 1
        If LCase$(filesToZip(i)) = LCase$(candidates(0)) Then
            docxIndex = i
            Exit For
        End If
    Next i

    If docxIndex >= 0 Then
        originalFullName = doc.FullName
        tempDocxPath = Environ$("TEMP") & "\" & baseName & ".docx"
        If Len(Dir$(tempDocxPath)) > 0 Then Kill tempDocxPath

        doc.SaveAs2 FileName:=tempDocxPath, FileFormat:=wdFormatXMLDocument
        doc.SaveAs2 FileName:=originalFullName, FileFormat:=wdFormatXMLDocument

        filesToZip(docxIndex) = tempDocxPath
        usedTempCopy = True
    End If

    ' Build the PowerShell array of quoted file paths
    Dim fileListForPS As String
    fileListForPS = ""
    For i = 0 To fileCount - 1
        If i > 0 Then fileListForPS = fileListForPS & ","
        fileListForPS = fileListForPS & "'" & Replace(filesToZip(i), "'", "''") & "'"
    Next i

    ' One combined script: compress, then write the resulting zip's
    ' entry names (or an error message) to a temp output file - read
    ' back afterward. Using .Run with a hidden window style instead
    ' of .Exec avoids any visible console flash.
    Dim tempOutputPath As String
    tempOutputPath = Environ$("TEMP") & "\zipverify_" & Format(Now, "hhnnss") & ".txt"
    If Len(Dir$(tempOutputPath)) > 0 Then Kill tempOutputPath

    Dim zipEsc As String
    Dim outEsc As String
    zipEsc = Replace(zipPath, "'", "''")
    outEsc = Replace(tempOutputPath, "'", "''")

    Dim psScript As String
    psScript = "try { " & _
               "Compress-Archive -Path " & fileListForPS & " -DestinationPath '" & zipEsc & "' -Force -ErrorAction Stop; " & _
               "Add-Type -AssemblyName System.IO.Compression.FileSystem; " & _
               "$z = [System.IO.Compression.ZipFile]::OpenRead('" & zipEsc & "'); " & _
               "$z.Entries | ForEach-Object { $_.Name } | Out-File -FilePath '" & outEsc & "' -Encoding UTF8; " & _
               "$z.Dispose() " & _
               "} catch { " & _
               "('ERROR: ' + $_.Exception.Message) | Out-File -FilePath '" & outEsc & "' -Encoding UTF8 " & _
               "}"

    Dim psCommand As String
    psCommand = "powershell -NoProfile -NoLogo -WindowStyle Hidden -ExecutionPolicy Bypass -Command " & Chr$(34) & psScript & Chr$(34)

    Dim wsh As Object
    Set wsh = CreateObject("WScript.Shell")
    Dim retCode As Long
    ' 0 = fully hidden window, True = wait for completion
    retCode = wsh.Run(psCommand, 0, True)

    ' Read back whatever PowerShell wrote to the output file
    Dim psOutput As String
    psOutput = ""
    If Len(Dir$(tempOutputPath)) > 0 Then
        Dim fnum As Integer
        Dim ln As String
        fnum = FreeFile
        Open tempOutputPath For Input As #fnum
        Do While Not EOF(fnum)
            Line Input #fnum, ln
            psOutput = psOutput & ln & vbCrLf
        Loop
        Close #fnum
        fnum = 0
        Kill tempOutputPath
    End If

    ' Clean up the temp docx copy now that PowerShell is done with it
    If usedTempCopy Then
        If Len(Dir$(tempDocxPath)) > 0 Then Kill tempDocxPath
    End If

    If Len(Trim$(psOutput)) > 0 And InStr(1, psOutput, "ERROR:", vbTextCompare) = 1 Then
        MsgBox "Error creating the zip:" & vbCrLf & vbCrLf & psOutput, vbCritical
        Exit Sub
    End If

    If Len(Dir$(zipPath)) = 0 Then
        MsgBox "The zip file was not created." & vbCrLf & vbCrLf & psOutput, vbCritical
        Exit Sub
    End If

    ' Check each attempted file's name actually appears in the
    ' verified entry list from PowerShell's own output
    Dim missingFromZip As String
    Dim expectedName As String
    Dim actualCount As Long

    missingFromZip = ""
    actualCount = 0

    Dim outputLines() As String
    outputLines = Split(Replace(psOutput, vbCrLf, vbLf), vbLf)
    For i = LBound(outputLines) To UBound(outputLines)
        If Len(Trim$(outputLines(i))) > 0 Then actualCount = actualCount + 1
    Next i

    For i = 0 To fileCount - 1
        expectedName = Mid$(filesToZip(i), InStrRev(filesToZip(i), "\") + 1)
        If InStr(1, psOutput, expectedName, vbTextCompare) = 0 Then
            ' Use the ORIGINAL candidate name for the message, not the temp path
            Dim origName As String
            origName = Mid$(candidates(i), InStrRev(candidates(i), "\") + 1)
            missingFromZip = missingFromZip & vbCrLf & " - " & origName
        End If
    Next i

    Dim resultMsg As String
    resultMsg = "Created: " & baseName & ".zip" & vbCrLf & _
                "Verified " & actualCount & " file(s) inside the zip."
    If Len(missingList) > 0 Then
        resultMsg = resultMsg & vbCrLf & vbCrLf & "Not found on disk (skipped):" & missingList
    End If
    If Len(missingFromZip) > 0 Then
        resultMsg = resultMsg & vbCrLf & vbCrLf & "Found on disk but NOT confirmed in the zip:" & missingFromZip
    End If
    MsgBox resultMsg, vbInformation
    Exit Sub

Fail:
    If usedTempCopy Then
        On Error Resume Next
        If Len(Dir$(tempDocxPath)) > 0 Then Kill tempDocxPath
        On Error GoTo 0
    End If
    MsgBox "Error creating ZIP: " & Err.Number & " - " & Err.Description, vbCritical
End Sub
