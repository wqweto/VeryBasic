VERSION 5.00
Begin VB.Form fVisible 
   Caption         =   "Visible"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin VB.Frame fraHidden 
      Caption         =   "Frame"
      Height          =   900
      Left            =   120
      TabIndex        =   3
      Top             =   960
      Visible         =   0   'False
      Width           =   1500
      Begin VB.TextBox txtInside 
         Height          =   300
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Width           =   900
      End
      Begin VB.Label labInside 
         Height          =   200
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Width           =   900
      End
   End
   Begin VB.TextBox txtShown 
      Height          =   300
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1200
   End
   Begin VB.TextBox txtHidden 
      Height          =   300
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.Label labShown 
      Height          =   200
      Left            =   1800
      TabIndex        =   2
      Top             =   120
      Width           =   900
   End
   Begin VB.Label labHidden 
      Height          =   200
      Left            =   1800
      TabIndex        =   6
      Top             =   480
      Visible         =   0   'False
      Width           =   900
   End
   Begin VB.Menu mnuShown 
      Caption         =   "Menu"
      Begin VB.Menu mnuItem 
         Caption         =   "Item"
      End
   End
   Begin VB.Menu mnuHidden 
      Caption         =   "Hidden"
      Visible         =   0   'False
   End
End
Attribute VB_Name = "fVisible"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long

Private Sub pvLog(sPlace As String)
    Log sPlace & " form " & Visible & " txt " & txtShown.Visible & " " & txtHidden.Visible & " " & txtInside.Visible & " frame " & fraHidden.Visible & " lab " & labShown.Visible & " " & labHidden.Visible & " " & labInside.Visible & " menu " & mnuShown.Visible & " " & mnuHidden.Visible & " " & mnuItem.Visible & " style " & pvStyle(txtShown.hWnd) & " " & pvStyle(txtHidden.hWnd) & " " & pvStyle(txtInside.hWnd) & " " & pvStyle(fraHidden.hWnd) & " " & pvStyle(hWnd)
End Sub

Private Function pvStyle(ByVal hControl As Long) As Boolean
    pvStyle = (GetWindowLong(hControl, -16) And &H10000000) <> 0
End Function

Private Sub Form_Load()
    pvLog "load"
    txtHidden.Visible = True
    txtShown.Visible = False
    labShown.Visible = False
    pvLog "load, changed"
    txtHidden.Visible = False
    txtShown.Visible = True
    labShown.Visible = True
End Sub

Private Sub Form_Resize()
    pvLog "resize"
End Sub

Private Sub Form_Activate()
    pvLog "activate"
    fraHidden.Visible = True
    pvLog "frame shown"
    fraHidden.Visible = False
    Hide
    pvLog "form hidden"
    Unload Me
End Sub
