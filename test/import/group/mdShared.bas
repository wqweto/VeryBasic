Attribute VB_Name = "mdShared"
'--- no Option Explicit, and names that the program also uses
Public Total

Public Sub Main()
    Total = 1000
    Log "controls start"
End Sub

Public Function Replace(sText As String, sFind As String, sNew As String) As String
    Replace = "own " & sText & sFind & sNew
End Function
