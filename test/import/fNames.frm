VERSION 5.00
Begin VB.Form frmNames 
   Caption         =   "Names"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2000
   ScaleWidth      =   4000
   Begin VB.Frame fraOne 
      Caption         =   "One"
      Height          =   500
      Left            =   2400
      TabIndex        =   2
      Top             =   0
      Width           =   1000
   End
   Begin NamesTest.ucNames ucOne 
      Height          =   600
      Left            =   0
      TabIndex        =   0
      Top             =   900
      Width           =   1200
   End
   Begin VB.TextBox txtOne 
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   900
   End
End
Attribute VB_Name = "frmNames"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Enum UcsPlaceEnum
    Other = 1
    Form = 6
End Enum

Private m_oPicture As StdPicture

Public Sub Run()
    Dim lValue As Long

    On Error Resume Next
    txtOne.Clear
    Log "clear " & Err.Number
    Err.Clear
    fraOne.AddItem "x"
    Log "add " & Err.Number
    Err.Clear
    ucOne.Left = 45
    Log "left " & ucOne.Left & ", " & Err.Number
    lValue = 9
    ucOne.SetNumber lValue
    Log "by reference " & Err.Number
    Err.Clear
    ucOne.SetNumber CInt(lValue)
    ucOne.ShowControls
    Log "picture " & (m_oPicture Is Nothing) & ", " & Form
End Sub
