Attribute VB_Name = "mdNames"
'--- without Option Explicit, so a name of a class, a file or a type can be a variable

Public Type FRAME
    Number As Long
    Text As String
End Type

Public Sub Main()
    Dim uFrame As FRAME

    On Error Resume Next
    uFrame.Number = 5
    Log "type " & uFrame.Number
    Log cNames.Value
    Log "class " & Err.Number
    Err.Clear
    fNames.Show
    Log "file " & Err.Number
    Err.Clear
    Set cNames = New Collection
    Log "count " & cNames.Count
    dtpValue = 7
    Log "prefix " & dtpValue
    Load frmNames
    frmNames.Run
    Unload frmNames
End Sub

'--- the form is found first
Public Function HasName() As Boolean
End Function
