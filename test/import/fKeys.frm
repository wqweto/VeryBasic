VERSION 5.00
Begin VB.Form fKeys 
   Caption         =   "Keys"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   KeyPreview      =   -1  'True
   ScaleHeight     =   3000
   ScaleWidth      =   4000
   Begin KeysTest.ucKeys ucOne 
      Height          =   400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   706
   End
   Begin KeysTest.ucKeys ucTwo 
      Height          =   400
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   706
   End
   Begin VB.TextBox txtLast 
      Height          =   400
      Left            =   120
      TabIndex        =   2
      Top             =   1080
      Width           =   1500
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   400
      Left            =   120
      TabIndex        =   3
      Top             =   1560
      Width           =   1500
   End
End
Attribute VB_Name = "fKeys"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    ucOne.ShowState "Load"
    ucOne.ShowParent
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "  form down " & KeyCode & " " & Shift
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Log "  form press " & KeyAscii
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    Log "  form up " & KeyCode & " " & Shift
End Sub

Private Sub cmdCancel_Click()
    Log "  cancel"
End Sub

Private Sub ucOne_GotFocus()
    Log "  one has the focus"
End Sub

Private Sub ucOne_LostFocus()
    Log "  one has lost it"
End Sub

Private Sub ucTwo_GotFocus()
    Log "  two has the focus"
End Sub

Private Sub ucTwo_LostFocus()
    Log "  two has lost it"
End Sub

Private Sub txtLast_GotFocus()
    Log "  last has the focus"
End Sub
