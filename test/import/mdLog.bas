Attribute VB_Name = "mdLog"
'--- the results go to the standard output, so they can be compared with those of VB6
Option Explicit

Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long

Public Sub Log(ByVal sText As String)
    Dim baText()        As Byte
    Dim lWritten        As Long

    baText = StrConv(sText & vbCrLf, vbFromUnicode)
    WriteFile GetStdHandle(-11), baText(0), UBound(baText) + 1, lWritten, 0
End Sub
