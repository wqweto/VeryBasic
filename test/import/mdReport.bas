Attribute VB_Name = "mdReport"
Option Explicit

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Function MakeItems() As ADODB.Recordset
    Dim vElem As Variant

    Set MakeItems = New ADODB.Recordset
    MakeItems.CursorLocation = adUseClient
    MakeItems.Fields.Append "Name", adVarChar, 50
    MakeItems.Fields.Append "Price", adInteger
    MakeItems.Open
    For Each vElem In Array("Bread", "Milk", "Cheese")
        MakeItems.AddNew
        MakeItems.Fields("Name").Value = vElem
        MakeItems.Fields("Price").Value = Len(vElem)
        MakeItems.Update
    Next
    MakeItems.MoveFirst
End Function

Private Sub ShowFile(sFile As String)
    Dim sLine As String

    Open sFile For Input As #1
    Do While Not EOF(1)
        Line Input #1, sLine
        If LenB(Trim$(sLine)) <> 0 Then
            Log "| " & Trim$(sLine)
        End If
    Loop
    Close #1
    Kill sFile
End Sub

Private Function ShowMissing(oLate As Object) As Long
    On Error Resume Next
    oLate.NoSuchMember
    ShowMissing = Err.Number
End Function

Sub Main()
    Dim lIdx As Long
    Dim oReport As rptItems
    Dim oControl As Object
    Dim oLate As Object

    On Error GoTo EH
    Log rptItems.LabelText
    Log rptItems.Sections.Count & " " & rptItems.Sections("Detail").Controls.Count & " " & rptItems.ReportWidth & " " & rptItems.Font.Name
    For lIdx = 1 To rptItems.Sections.Count
        For Each oControl In rptItems.Sections(lIdx).Controls
            Log "  " & rptItems.Sections(lIdx).Name & " " & oControl.Name & " " & TypeName(oControl)
        Next
    Next
    rptItems.Sections("Header").Controls("labTitle").Caption = "Changed"
    rptItems.Title = "A title"
    Set rptItems.DataSource = MakeItems()
    rptItems.Show
    Log "shown " & rptItems.Visible & " " & rptItems.Caption & " forms " & Forms.Count
    Set oLate = rptItems
    Log "late " & oLate.Title & " " & oLate.Sections.Count & " " & oLate.LabelText & " " & ShowMissing(oLate)
    For lIdx = 1 To 40
        DoEvents
        Sleep 25
    Next
    rptItems.ExportReport rptKeyText, App.Path & "\out.txt", True, False
    For lIdx = 1 To 40
        DoEvents
        Sleep 25
    Next
    ShowFile App.Path & "\out.txt"
    Unload rptItems
    Log "unloaded, forms " & Forms.Count
    Set oReport = New rptItems
    Log "new " & oReport.LabelText & " " & TypeName(oReport)
    Set oReport = Nothing
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub