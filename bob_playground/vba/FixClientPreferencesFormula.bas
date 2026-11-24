Attribute VB_Name = "FixClientPreferencesFormula"
' FixClientPreferencesFormula
' ----------------------------
' Loops through every Excel workbook (*.xls, *.xlsx, *.xlsm, *.xlsb) found
' in the folder z:\db\}externals and performs a cell-formula search-and-replace:
'
'   Old: VIEW(tm1db&":sys_Client Preferences",#REF!,"!")
'   New: VIEW(tm1db&":sys_Client Preferences","!","!")
'
' Each file is opened, all sheets are processed, and the file is saved and
' closed before the next file is processed.
'
' Usage:
'   Run FixClientPreferencesFormula from the Macro dialog (Alt+F8).
'
' Notes:
'   - The macro operates on formula text, so cells are read/written via
'     .Formula to capture the raw formula string including the #REF! token.
'   - Files are opened with UpdateLinks:=False to avoid spurious prompts.
'   - A summary message is shown on completion.

Option Explicit

Private Const TARGET_FOLDER As String = "z:\db\}externals"

' ─────────────────────────────────────────────────────────────────────────────
' Public entry point
' ─────────────────────────────────────────────────────────────────────────────
Sub FixClientPreferencesFormula()

    Dim fso         As Object          ' Scripting.FileSystemObject
    Dim oFolder     As Object          ' Scripting.Folder
    Dim oFile       As Object          ' Scripting.File
    Dim wb          As Workbook
    Dim ws          As Worksheet
    Dim oCell       As Range
    Dim filesProcessed As Long
    Dim replacements   As Long
    Dim errors         As String
    Dim ext            As String

    ' Exact search / replace strings (formula text as stored by Excel)
    Dim sOld As String
    Dim sNew As String
    sOld = "VIEW(tm1db&"":sys_Client Preferences"",#REF!,""!"")"
    sNew = "VIEW(tm1db&"":sys_Client Preferences"",""!"",""!"")"

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' ── Validate folder ───────────────────────────────────────────────────────
    If Not fso.FolderExists(TARGET_FOLDER) Then
        MsgBox "Folder not found:" & vbCrLf & TARGET_FOLDER, _
               vbCritical, "FixClientPreferencesFormula"
        Exit Sub
    End If

    Set oFolder = fso.GetFolder(TARGET_FOLDER)

    ' ── Loop through files ────────────────────────────────────────────────────
    For Each oFile In oFolder.Files

        ext = LCase(fso.GetExtensionName(oFile.Name))
        If ext = "xls" Or ext = "xlsx" Or ext = "xlsm" Or ext = "xlsb" Then

            On Error Resume Next
            Set wb = Workbooks.Open(Filename:=oFile.Path, _
                                    UpdateLinks:=False, _
                                    ReadOnly:=False)
            If Err.Number <> 0 Then
                errors = errors & "Could not open: " & oFile.Name & " – " & Err.Description & vbCrLf
                Err.Clear
                On Error GoTo 0
                GoTo NextFile
            End If
            On Error GoTo 0

            ' ── Process every sheet ───────────────────────────────────────────
            Dim fileReplaced As Long
            fileReplaced = 0

            For Each ws In wb.Worksheets
                For Each oCell In ws.UsedRange.Cells
                    If oCell.HasFormula Then
                        If InStr(1, oCell.Formula, sOld, vbTextCompare) > 0 Then
                            oCell.Formula = Join(Split(oCell.Formula, sOld), sNew)
                            fileReplaced = fileReplaced + 1
                        End If
                    End If
                Next oCell
            Next ws

            replacements = replacements + fileReplaced

            ' ── Save and close ────────────────────────────────────────────────
            On Error Resume Next
            wb.Save
            If Err.Number <> 0 Then
                errors = errors & "Save failed: " & oFile.Name & " – " & Err.Description & vbCrLf
                Err.Clear
            End If
            On Error GoTo 0

            wb.Close SaveChanges:=False   ' already saved above; False avoids double-prompt
            Set wb = Nothing
            filesProcessed = filesProcessed + 1

        End If

NextFile:
    Next oFile

    ' ── Summary ───────────────────────────────────────────────────────────────
    Dim summary As String
    summary = "Finished." & vbCrLf & _
              "  Files processed : " & filesProcessed & vbCrLf & _
              "  Replacements made: " & replacements

    If errors <> "" Then
        summary = summary & vbCrLf & vbCrLf & "Errors:" & vbCrLf & errors
        MsgBox summary, vbExclamation, "FixClientPreferencesFormula"
    Else
        MsgBox summary, vbInformation, "FixClientPreferencesFormula"
    End If

End Sub
