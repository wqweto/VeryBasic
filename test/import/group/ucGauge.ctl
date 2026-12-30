VERSION 5.00
Begin VB.UserControl ucGauge 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   ScaleHeight     =   300
   ScaleWidth      =   900
   Begin VB.Label labText 
      Height          =   200
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   600
   End
End
Attribute VB_Name = "ucGauge"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Public Event Changed(ByVal Value As Long)

Public Enum GaugeStyle
    gsPlain
    gsRound = 7
End Enum

Private m_lValue As Long
Private m_eStyle As GaugeStyle

Public Property Get Value() As Long
    Value = m_lValue
End Property

Public Property Let Value(ByVal lValue As Long)
    Dim oRules          As New ShopRules.cRules

    m_lValue = oRules.GetLimit(lValue)
    labText.Caption = Replace("a", "b", "c") & m_lValue
    Total = Total + 1
    PropertyChanged "Value"
    RaiseEvent Changed(m_lValue)
End Property

Public Property Get Style() As GaugeStyle
    Style = m_eStyle
End Property

Public Property Let Style(ByVal eValue As GaugeStyle)
    m_eStyle = eValue
End Property

Public Function Describe() As String
    Describe = labText.Caption & " " & Total & " " & Extender.Name
End Function

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_lValue = PropBag.ReadProperty("Value", 0)
    m_eStyle = PropBag.ReadProperty("Style", gsPlain)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Value", m_lValue, 0
    PropBag.WriteProperty "Style", m_eStyle, gsPlain
End Sub
