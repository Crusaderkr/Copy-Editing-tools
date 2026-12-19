Attribute VB_Name = "RemoveLock"
Option Explicit

' Removes document editing restrictions (Restrict Editing / Fill-in-
' forms protection). This also removes the visual region brackets/
' boxes around locked areas, since those only render while
' protection is active - no separate step needed for them.
Sub RemoveLock(control As IRibbonControl)
    Dim doc As Document

    On Error GoTo Fail

    Set doc = ActiveDocument

    If doc.ProtectionType = wdNoProtection Then
        MsgBox "This document isn't protected - nothing to remove.", vbInformation
        Exit Sub
    End If

    On Error Resume Next
    doc.Unprotect Password:=""
    On Error GoTo Fail

    If doc.ProtectionType <> wdNoProtection Then
        MsgBox "This document is protected with a password this tool doesn't know, so the lock can't be removed automatically." & vbCrLf & vbCrLf & _
               "Please unprotect it manually first (Review tab -> Restrict Editing -> Stop Protection), or provide the password if there's a known one for these documents so it can be added to the tool.", vbExclamation
        Exit Sub
    End If

    MsgBox "Editing restrictions removed - the document is now fully unlocked, and the locked-region boxes should be gone.", vbInformation
    Exit Sub

Fail:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
End Sub
