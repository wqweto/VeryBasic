VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRules"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Function GetLimit(ByVal lValue As Long) As Long
    GetLimit = IIf(lValue > 100, 100, lValue)
End Function

Public Function MakeItem() As cItem
    Set MakeItem = New cItem
End Function
