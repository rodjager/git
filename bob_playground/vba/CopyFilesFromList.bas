Attribute VB_Name = "CopyFilesFromList"
' =============================================================================
' Module  : CopyFilesFromList
' Purpose : Loops through rows on the active sheet.  For each row, copies the
'           file whose full path is in column A to the destination path in
'           column B.  Writes "OK" or an error message to column C as a log.
' Usage   : Run CopyFilesFromList from the macro dialog, or assign to a button.
' Requires: No additional references — uses the FileSystemObject via late binding.
' =============================================================================

Option Explicit

' ----------------------------------------------------------------------------
' Sub: CopyFilesFromList
' Reads source paths from column A and destination paths from column B,
' starting at row 2 (row 1 is assumed to be a header).  Copies each file and
' writes a status message to column C on the same row.
'
' Column A : Full source file path  (e.g. C:\Data\report.xlsx)
' Column B : Full destination path  (folder OR full file path)
' Column C : Status written by this routine ("OK" or error description)
' ----------------------------------------------------------------------------
Public Sub CopyFilesFromList()

    Dim ws          As Worksheet
    Dim fso         As Object           ' Scripting.FileSystemObject (late bound)
    Dim lastRow     As Long
    Dim i           As Long
    Dim sSource     As String
    Dim sDest       As String
    Dim sStatus     As String

    Set ws = ActiveSheet
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Find the last used row in column A (skip row 1 header)
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data found below the header row.", vbInformation
        GoTo Cleanup
    End If

    For i = 2 To lastRow

        sSource = Trim(ws.Cells(i, "A").Value)
        sDest   = Trim(ws.Cells(i, "B").Value)
        sStatus = ""

        ' Skip rows where either path is blank
        If Len(sSource) = 0 Or Len(sDest) = 0 Then
            sStatus = "Skipped — blank path"
            GoTo WriteStatus
        End If

        ' Validate the source file exists
        If Not fso.FileExists(sSource) Then
            sStatus = "Error — source file not found"
            GoTo WriteStatus
        End If

        ' If the destination looks like a folder (no extension or ends with \)
        ' make sure it exists; create it if not.
        If fso.GetExtensionName(sDest) = "" Or Right(sDest, 1) = "\" Then
            If Not fso.FolderExists(sDest) Then
                On Error Resume Next
                fso.CreateFolder sDest
                If Err.Number <> 0 Then
                    sStatus = "Error — could not create destination folder: " & Err.Description
                    Err.Clear
                    On Error GoTo 0
                    GoTo WriteStatus
                End If
                On Error GoTo 0
            End If
        End If

        ' Perform the copy (overwrite = True)
        On Error Resume Next
        fso.CopyFile sSource, sDest, True
        If Err.Number <> 0 Then
            sStatus = "Error — " & Err.Description
            Err.Clear
        Else
            sStatus = "OK"
        End If
        On Error GoTo 0

WriteStatus:
        ws.Cells(i, "C").Value = sStatus

    Next i

    MsgBox "Done. Check column C for results.", vbInformation

Cleanup:
    Set fso = Nothing

End Sub
