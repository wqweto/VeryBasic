VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCompiled"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' The interface of the object that every program made with --native has
' (vb_object in native.h). VB6 calls it faster than the address of a function
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Methods
'=========================================================================

Public Function CallProcedure(ByVal lpFunction As LongPtr, ByVal lFirst As Long) As Long

End Function
