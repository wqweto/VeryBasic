Attribute VB_Name = "mdImplicit"
'--- variables without a declaration, as VB6 allows them in files without Option Explicit
DefInt N
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As String, ByVal nBytes As Long, lpWritten As Long, ByVal lpOverlapped As Long) As Long

Sub Main()
    total = 0
    For i = 1 To 3
        total = total + i
        nCount = nCount + 1.4
    Next i
    Show total & " " & nCount & " " & TypeName(nCount) & " " & TypeName(total)
    text$ = "abc"
    text = text & "d"
    Show text$ & " " & Twice(4)
    ReDim list(2)
    list(1) = "one"
    If missing = "" Then found = True
    Show list(1) & " " & found & " " & UBound(list)
End Sub

Function Twice(value)
    half = value
    Twice = half * 2
End Function

Private Sub Show(line)
    line = line & vbCrLf
    WriteFile GetStdHandle(-11), line, Len(line), written&, 0
End Sub
