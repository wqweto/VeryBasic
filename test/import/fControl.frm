VERSION 5.00
Object = "{EAB22AC0-30C1-11CF-A7EB-0000C05BAE0B}#1.1#0"; "ieframe.dll"
Begin VB.Form fControl 
   Caption         =   "Control"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin SHDocVwCtl.WebBrowser webPage 
      Height          =   1212
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   2400
   End
End
Attribute VB_Name = "fControl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    Dim oPage           As SHDocVwCtl.WebBrowser

    Log "nothing " & (oPage Is Nothing) & " " & SHDocVwCtl.READYSTATE_COMPLETE & " " & OLECMDID_ZOOM
    Unload Me
End Sub