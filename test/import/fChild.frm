VERSION 5.00
Begin VB.Form fChild 
   Caption         =   "Document"
   ClientHeight    =   2500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4000
   LinkTopic       =   "Form2"
   MDIChild        =   -1  'True
   ScaleHeight     =   2500
   ScaleWidth      =   4000
   Begin VB.TextBox Text1 
      Height          =   400
      Left            =   100
      TabIndex        =   0
      Text            =   "hello"
      Top             =   100
      Width           =   2000
   End
   Begin VB.Menu mnuDocFile 
      Caption         =   "&Document"
      Begin VB.Menu mnuClose 
         Caption         =   "&Close"
      End
   End
   Begin VB.Menu mnuDocWindow 
      Caption         =   "&Windows"
      WindowList      =   -1  'True
      Begin VB.Menu mnuDocCascade 
         Caption         =   "&Cascade"
      End
   End
End
Attribute VB_Name = "fChild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Activate()
    Log Caption & " activate"
End Sub

Private Sub Form_Deactivate()
    Log Caption & " deactivate"
End Sub

Private Sub Form_Load()
    Log Caption & " load " & Visible
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Log Caption & " query " & UnloadMode
End Sub

Private Sub Form_Resize()
    Log Caption & " resize " & WindowState
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log Caption & " unload"
End Sub

Private Sub Text1_GotFocus()
    Log Caption & " text got focus"
End Sub

Private Sub Text1_LostFocus()
    Log Caption & " text lost focus"
End Sub