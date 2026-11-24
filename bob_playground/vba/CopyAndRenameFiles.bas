Attribute VB_Name = "CopyAndRenameFiles"
' CopyAndRenameFiles
' ------------------
' Reads a two-column spreadsheet where:
'   Column A = original folder name  (e.g. "ProjectAlpha")
'   Column B = new folder name       (e.g. "Project_Alpha_2024")
'
' For each row the routine recursively copies:
'   C:\original\<ColumnA>  -->  C:\new\<ColumnB>
' preserving the full subfolder/file tree under each folder.
'
' Usage:
'   1. Open the workbook that contains this macro.
'   2. Make the sheet with the folder list the active sheet
'      (or set SHEET_NAME below to the exact tab name).
'   3. Run CopyAndRenameFiles from the Macro dialog (Alt+F8).
'
' Requirements: Tools > References > "Microsoft Scripting Runtime" must be
' checked (enables the FileSystemObject used for recursive folder copy).

Option Explicit

Private Const SOURCE_DIR As String = "C:\original\"
Private Const DEST_DIR   As String = "C:\new\"
Private Const SHEET_NAME As String = ""   ' Leave empty to use the ActiveSheet

' Module-level counters updated by the recursive helper
Private m_filesCopied As Long
Private m_errors      As String

' ─────────────────────────────────────────────────────────────────────────────
' Public entry point
' ─────────────────────────────────────────────────────────────────────────────
Sub CopyAndRenameFiles()

    Dim fso         As Object          ' Scripting.FileSystemObject
    Dim ws          As Worksheet
    Dim lastRow     As Long
    Dim i           As Long
    Dim originalName As String
    Dim newName      As String
    Dim sourcePath   As String
    Dim destPath     As String
    Dim skipped      As Long

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' ── Resolve worksheet ────────────────────────────────────────────────────
    If SHEET_NAME = "" Then
        Set ws = ActiveSheet
    Else
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(SHEET_NAME)
        On Error GoTo 0
        If ws Is Nothing Then
            MsgBox "Sheet """ & SHEET_NAME & """ not found.", vbCritical, "CopyAndRenameFiles"
            Exit Sub
        End If
    End If

    ' ── Find last populated row in column A ──────────────────────────────────
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No data found. Ensure row 1 is a header and data starts in row 2.", _
               vbInformation, "CopyAndRenameFiles"
        Exit Sub
    End If

    ' ── Ensure root destination directory exists ─────────────────────────────
    If Not fso.FolderExists(DEST_DIR) Then
        On Error Resume Next
        fso.CreateFolder DEST_DIR
        On Error GoTo 0
        If Not fso.FolderExists(DEST_DIR) Then
            MsgBox "Could not create destination folder:" & vbCrLf & DEST_DIR, _
                   vbCritical, "CopyAndRenameFiles"
            Exit Sub
        End If
    End If

    ' Reset counters
    m_filesCopied = 0
    m_errors = ""

    ' ── Process each row (row 1 is assumed to be a header) ───────────────────
    For i = 2 To lastRow

        originalName = Trim(CStr(ws.Cells(i, "A").Value))
        newName      = Trim(CStr(ws.Cells(i, "B").Value))

        ' Skip blank rows silently
        If originalName = "" Or newName = "" Then
            skipped = skipped + 1
            GoTo NextRow
        End If

        ' Strip any accidental trailing backslashes
        If Right(originalName, 1) = "\" Then originalName = Left(originalName, Len(originalName) - 1)
        If Right(newName, 1) = "\"      Then newName      = Left(newName,      Len(newName) - 1)

        sourcePath = SOURCE_DIR & originalName
        destPath   = DEST_DIR   & newName

        ' Check source folder exists
        If Not fso.FolderExists(sourcePath) Then
            m_errors = m_errors & "Row " & i & ": source folder not found – " & sourcePath & vbCrLf
            skipped = skipped + 1
            GoTo NextRow
        End If

        ' Recursively copy the folder tree
        CopyFolderRecursive fso, sourcePath, destPath

NextRow:
    Next i

    ' ── Summary ──────────────────────────────────────────────────────────────
    Dim summary As String
    summary = "Finished." & vbCrLf & _
              "  Files copied: " & m_filesCopied & vbCrLf & _
              "  Rows skipped: " & skipped

    If m_errors <> "" Then
        summary = summary & vbCrLf & vbCrLf & "Errors:" & vbCrLf & m_errors
        MsgBox summary, vbExclamation, "CopyAndRenameFiles"
    Else
        MsgBox summary, vbInformation, "CopyAndRenameFiles"
    End If

End Sub

' ─────────────────────────────────────────────────────────────────────────────
' Recursive helper – copies all files and subfolders from srcFolder to dstFolder
' ─────────────────────────────────────────────────────────────────────────────
Private Sub CopyFolderRecursive(ByVal fso As Object, _
                                ByVal srcFolder As String, _
                                ByVal dstFolder As String)

    Dim oSrc      As Object   ' Scripting.Folder
    Dim oFile     As Object   ' Scripting.File
    Dim oSubFolder As Object  ' Scripting.Folder

    ' Create destination folder if it doesn't exist
    If Not fso.FolderExists(dstFolder) Then
        On Error Resume Next
        fso.CreateFolder dstFolder
        If Err.Number <> 0 Then
            m_errors = m_errors & "Could not create folder: " & dstFolder & " – " & Err.Description & vbCrLf
            Err.Clear
            On Error GoTo 0
            Exit Sub
        End If
        On Error GoTo 0
    End If

    Set oSrc = fso.GetFolder(srcFolder)

    ' Copy every file in the current folder
    For Each oFile In oSrc.Files
        On Error Resume Next
        fso.CopyFile oFile.Path, dstFolder & "\" & oFile.Name, True   ' True = overwrite
        If Err.Number <> 0 Then
            m_errors = m_errors & "Copy failed: " & oFile.Path & " – " & Err.Description & vbCrLf
            Err.Clear
        Else
            m_filesCopied = m_filesCopied + 1
        End If
        On Error GoTo 0
    Next oFile

    ' Recurse into every subfolder
    For Each oSubFolder In oSrc.SubFolders
        CopyFolderRecursive fso, oSubFolder.Path, dstFolder & "\" & oSubFolder.Name
    Next oSubFolder

End Sub
