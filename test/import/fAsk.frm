VERSION 5.00
Begin VB.Form fAsk 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Ask"
   ClientHeight    =   1200
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   3000
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1200
   ScaleWidth      =   3000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtAnswer 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Text            =   "yes"
      Top             =   120
      Width           =   2775
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   1800
      TabIndex        =   1
      Top             =   720
      Width           =   1095
   End
   Begin VB.Timer tmrClose 
      Interval        =   50
      Left            =   120
      Top             =   720
   End
End
Attribute VB_Name = "fAsk"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private m_sAnswer                   As String

Public Property Get Answer() As String
    Answer = m_sAnswer
End Property

Private Sub Form_Initialize()
    Log "ask initialize"
End Sub

Private Sub Form_Load()
    Log "ask load " & Caption & " " & Width - ScaleWidth
End Sub

Private Sub Form_Activate()
    Log "ask activate"
End Sub

Private Sub tmrClose_Timer()
    tmrClose.Enabled = False
    txtAnswer.Text = "maybe"
    Log "ask " & Screen.ActiveForm.Name & " " & Screen.ActiveControl.Name
    cmdOK.Value = True
End Sub

Private Sub cmdOK_Click()
    m_sAnswer = txtAnswer.Text
    Hide
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "ask unload"
End Sub

Private Sub Form_Terminate()
    Log "ask terminate"
End Sub
