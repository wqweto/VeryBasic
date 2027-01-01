VERSION 5.00
Begin VB.UserControl ucNames 
   ClientHeight    =   600
   ClientWidth     =   1200
   ScaleHeight     =   600
   ScaleWidth      =   1200
   Begin VB.Label Left 
      Height          =   255
      Index           =   0
      Left            =   30
      Top             =   0
      Width           =   300
   End
   Begin VB.Label labOne 
      Height          =   255
      Left            =   0
      Top             =   300
      Width           =   450
   End
End
Attribute VB_Name = "ucNames"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Enum UcsPlaceEnum
    UserControls = 1
    Form = 6
End Enum

Public Sub SetNumber(nValue As Integer)
    Log "number " & nValue
End Sub

Public Sub ShowControls()
    Log "controls " & Left.Count & ", " & UserControl.labOne.Width & ", " & Form
End Sub
