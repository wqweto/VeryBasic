VERSION 5.00
Begin VB.Form fAlign
   Caption         =   "G"
   ClientHeight    =   6007
   ClientLeft      =   36
   ClientTop       =   345
   ClientWidth     =   9006
   LinkTopic       =   "Form1"
   ScaleHeight     =   6007
   ScaleWidth      =   9005
   Begin VB.PictureBox pic0
      Align           =   1
      Height          =   732
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9005
   End
   Begin VB.PictureBox pic1
      Align           =   1
      Height          =   725
      Left            =   0
      TabIndex        =   1
      Top             =   100
      Width           =   9005
   End
   Begin VB.PictureBox pic2
      Align           =   1
      Height          =   742
      Left            =   0
      TabIndex        =   2
      Top             =   200
      Width           =   9005
   End
   Begin VB.PictureBox pic3
      Align           =   2
      Height          =   732
      Left            =   0
      TabIndex        =   3
      Top             =   300
      Width           =   9005
   End
   Begin VB.PictureBox pic4
      Align           =   2
      Height          =   737
      Left            =   0
      TabIndex        =   4
      Top             =   400
      Width           =   9005
   End
   Begin VB.PictureBox pic5
      Align           =   3
      Height          =   3000
      Left            =   0
      TabIndex        =   5
      Top             =   500
      Width           =   732
   End
   Begin VB.PictureBox pic6
      Align           =   3
      Height          =   3000
      Left            =   0
      TabIndex        =   6
      Top             =   600
      Width           =   742
   End
   Begin VB.PictureBox pic7
      Align           =   4
      Height          =   3000
      Left            =   8000
      TabIndex        =   7
      Top             =   700
      Width           =   728
   End
   Begin VB.PictureBox pic8
      Align           =   4
      Height          =   3000
      Left            =   8000
      TabIndex        =   8
      Top             =   800
      Width           =   738
   End
   Begin VB.Label labLeft 
      AutoSize        =   -1  'True
      Caption         =   "Left"
      Height          =   203
      Left            =   3032
      Top             =   2447
      Width           =   500
   End
   Begin VB.Label labCenter 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "Center"
      Height          =   203
      Left            =   3032
      Top             =   2847
      Width           =   500
   End
   Begin VB.Label labRight 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      Caption         =   "Right"
      Height          =   203
      Left            =   3032
      Top             =   3247
      Width           =   500
   End
End
Attribute VB_Name = "fAlign"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
