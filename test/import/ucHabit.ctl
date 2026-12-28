VERSION 5.00
Begin VB.UserControl ucHabit 
   ClientHeight    =   300
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   ScaleHeight     =   300
   ScaleWidth      =   900
   Begin VB.Label labText 
      Caption         =   "inside"
      Height          =   200
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   600
   End
End
Attribute VB_Name = "ucHabit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
DefObj A-Z

Private m_sngRatio As Single

Public Property Get Ratio() As Single
    Ratio = m_sngRatio
End Property

Public Property Let Ratio(ByVal sngValue As Single)
    m_sngRatio = sngValue
End Property

Public Property Get Text() As String
    Dim oElem           As Object

    For Each oElem In UserControl
        Text = Text & oElem.Name & " "
    Next
    Text = Text & UserControl!labText.Caption & " " & UserControl.Count
End Property

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_sngRatio = PropBag.ReadProperty(Name:="Ratio", DefaultValue:=1)
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Ratio", m_sngRatio, 1
End Sub
