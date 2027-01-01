VERSION 5.00
Begin VB.UserControl ucFocus 
   ClientHeight    =   400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   400
   ScaleWidth      =   1500
   Begin VB.TextBox txtRight 
      Height          =   400
      Left            =   750
      TabIndex        =   1
      Top             =   0
      Width           =   700
   End
   Begin VB.TextBox txtLeft 
      Height          =   400
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   700
   End
End
Attribute VB_Name = "ucFocus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get InnerWindow() As Long
    InnerWindow = txtRight.hWnd
End Property

Public Sub MoveInside()
    txtRight.SetFocus
End Sub

Private Sub UserControl_EnterFocus()
    Log "  EnterFocus"
End Sub

Private Sub UserControl_ExitFocus()
    Log "  ExitFocus"
End Sub

Private Sub UserControl_GotFocus()
    Log "  GotFocus"
End Sub

Private Sub UserControl_LostFocus()
    Log "  LostFocus"
End Sub

Private Sub txtLeft_Validate(Cancel As Boolean)
    Log "  txtLeft validate"
End Sub

Private Sub txtRight_Validate(Cancel As Boolean)
    Log "  txtRight validate"
End Sub

Private Sub txtLeft_GotFocus()
    Log "  txtLeft got"
End Sub

Private Sub txtRight_GotFocus()
    Log "  txtRight got"
End Sub

Private Sub txtLeft_LostFocus()
    Log "  txtLeft lost"
End Sub

Private Sub txtRight_LostFocus()
    Log "  txtRight lost"
End Sub
