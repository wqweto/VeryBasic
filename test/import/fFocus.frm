VERSION 5.00
Begin VB.Form fFocus 
   Caption         =   "Focus"
   ClientHeight    =   4800
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   ScaleHeight     =   4800
   ScaleWidth      =   4000
   Begin VB.TextBox txtOne 
      Height          =   400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
   End
   Begin VB.TextBox txtTwo 
      Height          =   400
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1500
   End
   Begin VB.TextBox txtFree 
      CausesValidation =   0   'False
      Height          =   400
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1500
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "&Go"
      Height          =   400
      Left            =   120
      TabIndex        =   3
      Top             =   1560
      Width           =   1500
   End
   Begin VB.CheckBox chkOne 
      Caption         =   "Chec&k"
      Height          =   400
      Left            =   120
      TabIndex        =   4
      Top             =   2040
      Width           =   1500
   End
   Begin FocusTest.ucFocus ucOne 
      Height          =   400
      Left            =   120
      TabIndex        =   5
      Top             =   2520
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   706
   End
   Begin FocusTest.ucEmpty ucTwo 
      Height          =   400
      Left            =   2000
      TabIndex        =   8
      Top             =   120
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   706
   End
   Begin VB.OptionButton optOne 
      Caption         =   "One"
      Height          =   400
      Left            =   120
      TabIndex        =   6
      Top             =   3000
      Width           =   1500
   End
   Begin VB.OptionButton optTwo 
      Caption         =   "Two"
      Height          =   400
      Left            =   120
      TabIndex        =   7
      Top             =   3480
      Width           =   1500
   End
End
Attribute VB_Name = "fFocus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub txtOne_GotFocus()
    Log "  txtOne got"
End Sub

Private Sub txtOne_LostFocus()
    Log "  txtOne lost"
End Sub

Private Sub txtOne_Validate(Cancel As Boolean)
    Log "  txtOne validate"
    Cancel = g_bCancel
End Sub

Private Sub txtTwo_GotFocus()
    Log "  txtTwo got"
End Sub

Private Sub txtTwo_LostFocus()
    Log "  txtTwo lost"
End Sub

Private Sub txtTwo_Validate(Cancel As Boolean)
    Log "  txtTwo validate"
    Cancel = g_bCancel
End Sub

Private Sub txtFree_GotFocus()
    Log "  txtFree got"
End Sub

Private Sub txtFree_LostFocus()
    Log "  txtFree lost"
End Sub

Private Sub txtFree_Validate(Cancel As Boolean)
    Log "  txtFree validate"
    Cancel = g_bCancel
End Sub

Private Sub cmdGo_GotFocus()
    Log "  cmdGo got"
End Sub

Private Sub cmdGo_LostFocus()
    Log "  cmdGo lost"
End Sub

Private Sub cmdGo_Validate(Cancel As Boolean)
    Log "  cmdGo validate"
    Cancel = g_bCancel
End Sub

Private Sub chkOne_GotFocus()
    Log "  chkOne got"
End Sub

Private Sub chkOne_LostFocus()
    Log "  chkOne lost"
End Sub

Private Sub chkOne_Validate(Cancel As Boolean)
    Log "  chkOne validate"
    Cancel = g_bCancel
End Sub

Private Sub ucOne_GotFocus()
    Log "  ucOne got"
End Sub

Private Sub ucOne_LostFocus()
    Log "  ucOne lost"
End Sub

Private Sub ucOne_Validate(Cancel As Boolean)
    Log "  ucOne validate"
    Cancel = g_bCancel
End Sub

Private Sub optOne_GotFocus()
    Log "  optOne got"
End Sub

Private Sub optOne_LostFocus()
    Log "  optOne lost"
End Sub

Private Sub optOne_Validate(Cancel As Boolean)
    Log "  optOne validate"
    Cancel = g_bCancel
End Sub

Private Sub optTwo_GotFocus()
    Log "  optTwo got"
End Sub

Private Sub optTwo_LostFocus()
    Log "  optTwo lost"
End Sub

Private Sub optTwo_Validate(Cancel As Boolean)
    Log "  optTwo validate"
    Cancel = g_bCancel
End Sub

Private Sub txtOne_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF3 Then
        txtTwo.SetFocus
    End If
End Sub

Private Sub cmdGo_Click()
    Log "  cmdGo click"
    txtOne.SetFocus
End Sub

Private Sub chkOne_Click()
    Log "  chkOne click"
End Sub

Private Sub optOne_Click()
    Log "  optOne click"
End Sub

Private Sub optTwo_Click()
    Log "  optTwo click"
End Sub

Private Sub ucTwo_GotFocus()
    Log "  ucTwo got"
End Sub

Private Sub ucTwo_LostFocus()
    Log "  ucTwo lost"
End Sub

Private Sub ucTwo_Validate(Cancel As Boolean)
    Log "  ucTwo validate"
    Cancel = g_bCancel
End Sub
