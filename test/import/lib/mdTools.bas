Attribute VB_Name = "mdTools"
Option Explicit

Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenA" (ByVal lpString As String) As Long

#If LEVEL > 2 Then
Public Const LEVEL_TEXT = "high"
#Else
Public Const LEVEL_TEXT = "low"
#End If

Private Type tPair
    Key As String
    Value As Variant
End Type

Public Function Twice(Value, Optional ByVal Factor = 2)
    Dim aPairs(1 To 2) As tPair, vLast

    aPairs(1).Value = Value * Factor
    vLast = aPairs(1).Value
    Twice = vLast
End Function

Public Function Import(ByVal Class As Long) As Long
    Import = Class + 1
End Function

Public Function WindowsLength(Text As String) As Long
    WindowsLength = lstrlen(Text)
End Function
