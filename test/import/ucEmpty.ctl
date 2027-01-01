VERSION 5.00
Begin VB.UserControl ucEmpty 
   ClientHeight    =   400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   400
   ScaleWidth      =   1500
End
Attribute VB_Name = "ucEmpty"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get InnerWindow() As Long
    InnerWindow = UserControl.hWnd
End Property

Private Sub UserControl_EnterFocus()
    Log "  Enter"
End Sub

Private Sub UserControl_ExitFocus()
    Log "  Exit"
End Sub

Private Sub UserControl_GotFocus()
    Log "  Got"
End Sub

Private Sub UserControl_LostFocus()
    Log "  Lost"
End Sub
