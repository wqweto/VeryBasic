VERSION 5.00
Begin VB.Form fLinks 
   Caption         =   "D"
   ClientHeight    =   1000
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3000
   ScaleHeight     =   1000
   ScaleWidth      =   3000
   Begin VB.Timer Timer1 
      Interval        =   300
      Left            =   2000
      Top             =   500
   End
   Begin VB.TextBox Text1 
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Text            =   "mine"
      Top             =   100
      Width           =   900
   End
   Begin VB.Label Label1 
      Height          =   300
      Left            =   1100
      Top             =   100
      Width           =   900
   End
End
Attribute VB_Name = "fLinks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_lStep As Long
Private Sub Text1_LinkOpen(Cancel As Integer)
    Log "D open"
End Sub
Private Sub Text1_LinkClose()
    Log "D close"
End Sub
Private Sub Label1_LinkNotify()
    Log "D notify"
    Label1.LinkRequest
    Log "D label " & Label1.Caption
End Sub
Private Sub Text1_Change()
    Log "D change " & Text1.Text
End Sub
Private Sub Timer1_Timer()
    On Error Resume Next
    m_lStep = m_lStep + 1
    Select Case m_lStep
    Case 1
        Load fSource
        Text1.LinkTopic = "Links" & "|Talk"
        Text1.LinkItem = "Text1"
        Text1.LinkMode = vbLinkManual
        Log "D mode " & Err.Number & " " & Text1.LinkMode: Err.Clear
        Text1.LinkRequest
        Log "D request " & Err.Number & " " & Text1.Text: Err.Clear
        Text1.Text = "poked"
        Text1.LinkPoke
        Log "D poke " & Err.Number: Err.Clear
        Label1.LinkTopic = "Links" & "|Talk"
        Label1.LinkItem = "Text1"
        Label1.LinkMode = vbLinkNotify
        Log "D notify mode " & Err.Number: Err.Clear
    Case 2
        Text1.LinkExecute "good"
        Log "D execute " & Err.Number: Err.Clear
        Text1.LinkExecute "bad"
        Log "D execute " & Err.Number & " " & Err.Description: Err.Clear
    Case 4
        Label1.LinkMode = vbLinkNone
        Text1.LinkMode = vbLinkNone
        Text1.LinkMode = vbLinkAutomatic
        Log "D automatic " & Err.Number & " " & Text1.Text: Err.Clear
        Text1.LinkItem = "Nothing1"
        Text1.LinkRequest
        Log "D wrong item " & Err.Number: Err.Clear
    Case 6
        Text1.LinkMode = vbLinkNone
        Unload fSource
        Unload Me
    End Select
End Sub