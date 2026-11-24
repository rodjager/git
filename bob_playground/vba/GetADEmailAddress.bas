Attribute VB_Name = "GetADEmailAddress"
' =============================================================================
' Module  : GetADEmailAddress
' Purpose : Query Active Directory domain BUTTER for a user's SMTP email
'           address and display name.  Loops through usernames in column H
'           and writes the display name to column K and email address to
'           column L on the same row.
' Usage   : Run GetEmailFromAD, or call =GetADEmail(username) /
'           =GetADDisplayName(username) as UDFs.
' Requires: No additional references — uses late binding (ADSI via WScript).
' =============================================================================

Option Explicit

' ----------------------------------------------------------------------------
' Sub: GetEmailFromAD
' Loops through every non-empty cell in column H (starting at H1), queries
' AD domain BUTTER for the mail and displayName attributes, and writes the
' display name to column K and email address to column L on the same row.
' Columns K and L are only updated when a value is found.
' ----------------------------------------------------------------------------
Public Sub GetEmailFromAD()

    Dim ws              As Worksheet
    Dim lastRow         As Long
    Dim i               As Long
    Dim sUsername       As String
    Dim sEmail          As String
    Dim sDisplayName    As String

    Set ws = ActiveSheet

    ' Find the last used row in column A
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 1 Then
        Exit Sub
    End If

    For i = 1 To lastRow
        sUsername = Trim(ws.Cells(i, "A").Value)

        ' Skip blank cells
        If Len(sUsername) > 0 Then
            GetADAttributes sUsername, sEmail, sDisplayName

            ' Only write to columns K/L when a value was found
            If Len(sDisplayName) > 0 Then
                ws.Cells(i, "B").Value = sDisplayName
            End If
            If Len(sEmail) > 0 Then
                ws.Cells(i, "C").Value = sEmail
            End If
        End If
    Next i

End Sub

' ----------------------------------------------------------------------------
' Sub: GetADAttributes
' Core lookup routine — queries AD once and returns both the mail and
' displayName attributes for the given sAMAccountName via ByRef parameters.
' Both output parameters are set to empty string when not found.
' ----------------------------------------------------------------------------
Private Sub GetADAttributes(ByVal sUsername As String, _
                             ByRef sEmail As String, _
                             ByRef sDisplayName As String)

    Const DOMAIN    As String = "BUTTER"
    Const LDAP_BASE As String = "LDAP://" & DOMAIN   ' Resolves via DNS/NetBIOS

    Dim oConnection As Object   ' ADODB.Connection
    Dim oCommand    As Object   ' ADODB.Command
    Dim oRecordset  As Object   ' ADODB.Recordset
    Dim sFilter     As String
    Dim sQuery      As String

    sEmail = ""
    sDisplayName = ""

    ' Sanitise the username to prevent LDAP injection
    sUsername = EscapeLDAP(Trim(sUsername))
    If Len(sUsername) = 0 Then Exit Sub

    On Error GoTo ErrHandler

    ' Build the LDAP search filter for the exact sAMAccountName
    sFilter = "(&(objectCategory=person)(objectClass=user)(sAMAccountName=" & sUsername & "))"

    ' ADO / ADSI dialect query — fetch both mail and displayName in one round trip
    sQuery = "<" & LDAP_BASE & ">;" & sFilter & ";mail,displayName;subtree"

    Set oConnection = CreateObject("ADODB.Connection")
    oConnection.Provider = "ADsDSOObject"
    oConnection.Open "Active Directory Provider"

    Set oCommand = CreateObject("ADODB.Command")
    Set oCommand.ActiveConnection = oConnection
    oCommand.CommandText = sQuery
    oCommand.Properties("Page Size") = 1
    oCommand.Properties("Searchscope") = 2  ' ADS_SCOPE_SUBTREE

    Set oRecordset = oCommand.Execute

    If Not oRecordset.EOF Then
        If Not IsNull(oRecordset.Fields("mail").Value) Then
            sEmail = CStr(oRecordset.Fields("mail").Value)
        End If
        If Not IsNull(oRecordset.Fields("displayName").Value) Then
            sDisplayName = CStr(oRecordset.Fields("displayName").Value)
        End If
    End If

Cleanup:
    If Not oRecordset Is Nothing Then
        If oRecordset.State = 1 Then oRecordset.Close
    End If
    If Not oConnection Is Nothing Then
        If oConnection.State = 1 Then oConnection.Close
    End If
    Set oRecordset = Nothing
    Set oCommand = Nothing
    Set oConnection = Nothing
    Exit Sub

ErrHandler:
    ' Silently return empty strings; caller shows the appropriate message
    Resume Cleanup

End Sub

' ----------------------------------------------------------------------------
' Function: GetADEmail
' Accepts a sAMAccountName (username) and returns the mail attribute from
' Active Directory domain BUTTER.  Returns an empty string if not found.
' Can also be used directly as a worksheet UDF: =GetADEmail(A1)
' ----------------------------------------------------------------------------
Public Function GetADEmail(ByVal sUsername As String) As String
    Dim sEmail As String, sDisplayName As String
    GetADAttributes sUsername, sEmail, sDisplayName
    GetADEmail = sEmail
End Function

' ----------------------------------------------------------------------------
' Function: GetADDisplayName
' Accepts a sAMAccountName (username) and returns the displayName attribute
' from Active Directory domain BUTTER.  Returns an empty string if not found.
' Can also be used directly as a worksheet UDF: =GetADDisplayName(A1)
' ----------------------------------------------------------------------------
Public Function GetADDisplayName(ByVal sUsername As String) As String
    Dim sEmail As String, sDisplayName As String
    GetADAttributes sUsername, sEmail, sDisplayName
    GetADDisplayName = sDisplayName
End Function

' ----------------------------------------------------------------------------
' Function: EscapeLDAP
' Escapes characters that have special meaning in LDAP search filters
' per RFC 4515 to prevent injection via crafted usernames.
' ----------------------------------------------------------------------------
Private Function EscapeLDAP(ByVal s As String) As String

    Dim i       As Long
    Dim c       As String
    Dim result  As String

    result = ""
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        Select Case c
            Case "\"  : result = result & "\5c"
            Case "*"  : result = result & "\2a"
            Case "("  : result = result & "\28"
            Case ")"  : result = result & "\29"
            Case Chr(0): result = result & "\00"
            Case Else : result = result & c
        End Select
    Next i

    EscapeLDAP = result

End Function
