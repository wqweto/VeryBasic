VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
END
Attribute VB_Name = "cItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

Public Name As String
Private m_lCount As Long

Public Property Get Count() As Long
Attribute Count.VB_UserMemId = 0
    Count = m_lCount
End Property

Public Property Let Count(ByVal Value As Long)
    If Name = "NAILS" Then
        m_lCount = Value
    End If
End Property

Public Property Get Class()
    Class = "item"
End Property
