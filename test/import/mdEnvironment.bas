Attribute VB_Name = "mdEnvironment"
Option Explicit

Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Sub MakeDatabase()
    Dim oCatalog As Object
    Dim oConn As New ADODB.Connection

    If GetFileAttributes("items.mdb") <> -1 Then
        Kill "items.mdb"
    End If
    Set oCatalog = CreateObject("ADOX.Catalog")
    oCatalog.Create "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=items.mdb"
    Set oCatalog = Nothing
    oConn.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=items.mdb"
    oConn.Execute "CREATE TABLE Items (Name TEXT(50), Price INTEGER)"
    oConn.Execute "INSERT INTO Items VALUES ('Bread', 2)"
    oConn.Execute "INSERT INTO Items VALUES ('Milk', 3)"
    oConn.Execute "INSERT INTO Items VALUES ('Cheese', 9)"
    oConn.Close
End Sub

Private Sub ShowRows(oRs As ADODB.Recordset)
    Do While Not oRs.EOF
        Log "  " & oRs!Name & " " & oRs!Price
        oRs.MoveNext
    Loop
End Sub

Private Sub ConnectUser()
    Dim oUser As UserConnection1

    On Error GoTo EH
    Set oUser = New UserConnection1
    Log TypeName(oUser)
    oUser.EstablishConnection rdDriverNoPrompt
    Exit Sub
EH:
    Log "error " & Err.Number
End Sub

Sub Main()
    Dim lIdx As Long
    Dim sLine As String

    On Error GoTo EH
    MakeDatabase
    Log DataEnvironment1.Commands.Count & " commands, " & DataEnvironment1.Connections.Count & " connections, " & DataEnvironment1.Recordsets.Count & " recordsets"
    Log DataEnvironment1.Commands("Items").CommandText
    Log "state " & DataEnvironment1.rsItems.State
    DataEnvironment1.Items
    ShowRows DataEnvironment1.rsItems
    DataEnvironment1.rsItems.Close
    DataEnvironment1.Dear 3
    ShowRows DataEnvironment1.rsDear
    DataEnvironment1.rsDear.Close
    Log "connection " & DataEnvironment1.Connection1.State
    rptBound.Show
    For lIdx = 1 To 40
        DoEvents
        Sleep 25
    Next
    rptBound.ExportReport rptKeyText, App.Path & "\out.txt", True, False
    For lIdx = 1 To 40
        DoEvents
        Sleep 25
    Next
    Open App.Path & "\out.txt" For Input As #1
    Do While Not EOF(1)
        Line Input #1, sLine
        If LenB(Trim$(sLine)) <> 0 Then
            Log "| " & Trim$(sLine)
        End If
    Loop
    Close #1
    Unload rptBound
    ConnectUser
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub