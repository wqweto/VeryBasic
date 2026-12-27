VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Console"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' The Console of VeryBasic for test programs compiled with VB6
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Methods
'=========================================================================

Public Sub WriteText(Optional ByVal Text As String)
    WriteOutput Text
End Sub

Public Sub WriteLine(Optional ByVal Text As String)
    WriteOutput Text & vbCrLf
End Sub

Public Sub WriteError(Optional ByVal Text As String)
    WriteErrorOutput Text & vbCrLf
End Sub

Public Function ReadLine() As String
    If Not ReadInputLine(ReadLine) Then
        On Error GoTo 0
        Err.Raise 62
    End If
End Function
