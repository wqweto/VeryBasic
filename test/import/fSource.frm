VERSION 5.00
Begin VB.Form fSource 
   Caption         =   "S"
   ClientHeight    =   1000
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3000
   LinkMode        =   1  'Source
   LinkTopic       =   "Talk"
   ScaleHeight     =   1000
   ScaleWidth      =   3000
   Begin VB.Timer Timer1 
      Interval        =   15000
      Left            =   2000
      Top             =   500
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Text            =   "first"
      Top             =   100
      Width           =   900
   End
End
Attribute VB_Name = "fSource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_LinkOpen(Cancel As Integer)
    Log "S open " & Cancel
End Sub
Private Sub Form_LinkClose()
    Log "S close"
End Sub
Private Sub Form_LinkExecute(CmdStr As String, Cancel As Integer)
    Log "S execute " & CmdStr & " " & Cancel
    Cancel = (CmdStr <> "good")
    Text1.Text = "after " & CmdStr
End Sub
Private Sub Text1_Change()
    Log "S change " & Text1.Text
End Sub
Private Sub Timer1_Timer()
    Log "S timer"
    Unload Me
End Sub