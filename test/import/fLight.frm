VERSION 5.00
Begin VB.Form fLight 
   BackColor       =   &H00C0C0C0&
   Caption         =   "Light"
   ClientHeight    =   1500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   ScaleHeight     =   1500
   ScaleWidth      =   6000
   Begin VB.TextBox txtWindow 
      Height          =   300
      Left            =   4800
      Top             =   150
      Width           =   900
      TabIndex        =   0
   End
   Begin VB.Label labFront 
      Height          =   300
      Left            =   450
      Top             =   600
      Width           =   600
      BackColor       =   &H00FF00FF&
      TabIndex        =   5
   End
   Begin LightTest.ucLightSolid ctlSolid 
      Height          =   600
      Left            =   300
      Top             =   300
      Width           =   900
      TabIndex        =   1
      _ExtentX        =   1588
      _ExtentY        =   1058
   End
   Begin LightTest.ucLightClip ctlClip 
      Height          =   600
      Left            =   1350
      Top             =   300
      Width           =   900
      TabIndex        =   2
      _ExtentX        =   1588
      _ExtentY        =   1058
   End
   Begin LightTest.ucLightFree ctlFree 
      Height          =   600
      Left            =   2400
      Top             =   300
      Width           =   900
      TabIndex        =   3
      _ExtentX        =   1588
      _ExtentY        =   1058
   End
   Begin VB.Label labBack 
      Height          =   300
      Left            =   1200
      Top             =   450
      Width           =   2400
      BackColor       =   &H00FFFF00&
      TabIndex        =   6
   End
   Begin LightTest.ucLightSolid ctlLast 
      Height          =   600
      Left            =   3600
      Top             =   300
      Width           =   900
      TabIndex        =   4
      _ExtentX        =   1588
      _ExtentY        =   1058
   End
End
Attribute VB_Name = "fLight"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "form down " & X & "," & Y
End Sub

Private Sub labBack_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Log "label down " & X & "," & Y
End Sub

Private Sub ctlSolid_GotFocus()
    Log "form ctlSolid got"
End Sub

Private Sub ctlSolid_LostFocus()
    Log "form ctlSolid lost"
End Sub

Private Sub txtWindow_GotFocus()
    Log "form txtWindow got"
End Sub

Private Sub txtWindow_LostFocus()
    Log "form txtWindow lost"
End Sub
