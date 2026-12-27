VERSION 5.00
Begin VB.Form frmBreakpoint 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Breakpoint"
   ClientHeight    =   2520
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6120
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2520
   ScaleWidth      =   6120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   372
      Left            =   4680
      TabIndex        =   7
      Top             =   2040
      Width           =   1332
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   372
      Left            =   3240
      TabIndex        =   6
      Top             =   2040
      Width           =   1332
   End
   Begin VB.TextBox txtLog 
      Height          =   312
      Left            =   1920
      TabIndex        =   5
      Top             =   1080
      Width           =   4092
   End
   Begin VB.TextBox txtHits 
      Height          =   312
      Left            =   1920
      TabIndex        =   3
      Top             =   600
      Width           =   972
   End
   Begin VB.TextBox txtCondition 
      Height          =   312
      Left            =   1920
      TabIndex        =   1
      Top             =   120
      Width           =   4092
   End
   Begin VB.Label labError 
      ForeColor       =   &H000000C0&
      Height          =   432
      Left            =   120
      TabIndex        =   8
      Top             =   1560
      Width           =   5892
   End
   Begin VB.Label labLog 
      Caption         =   "&Only write this text, with {expressions}:"
      Height          =   432
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   1692
   End
   Begin VB.Label labHits 
      Caption         =   "&From this hit on:"
      Height          =   252
      Left            =   120
      TabIndex        =   2
      Top             =   648
      Width           =   1692
   End
   Begin VB.Label labCondition 
      Caption         =   "Stop &when true:"
      Height          =   252
      Left            =   120
      TabIndex        =   0
      Top             =   168
      Width           =   1692
   End
End
Attribute VB_Name = "frmBreakpoint"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Condition, hit count and text of a breakpoint
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_oSession                  As cDebugSession
Private m_lLine                     As Long
Private m_lFile                     As Long

'=========================================================================
' Methods
'=========================================================================

Friend Sub frEdit(oSession As cDebugSession, ByVal lLine As Long, ByVal lFile As Long, oOwner As Form)
    Dim lIdx            As Long
    Dim lBreakLine      As Long
    Dim lBreakFile      As Long
    Dim sCondition      As String
    Dim lHits           As Long
    Dim sLog            As String

    Set m_oSession = oSession
    m_lLine = lLine
    m_lFile = lFile
    For lIdx = 1 To oSession.frGetBreakCount()
        oSession.frGetBreak lIdx, lBreakLine, lBreakFile, sCondition, lHits, sLog
        If lBreakLine = lLine And lBreakFile = lFile Then
            txtCondition.Text = sCondition
            If lHits > 0 Then
                txtHits.Text = lHits
            End If
            txtLog.Text = sLog
        End If
    Next
    Show vbModal, oOwner
    Set m_oSession = Nothing
End Sub

'=========================================================================
' Control events
'=========================================================================

Private Sub cmdOk_Click()
    Dim sError          As String
    Dim lHits           As Long

    If txtHits.Text Like "*[!0-9]*" Or Len(txtHits.Text) > 9 Then
        sError = "The hit has to be a number"
    Else
        If LenB(txtHits.Text) <> 0 Then
            lHits = CLng(txtHits.Text)
        End If
        sError = m_oSession.SetBreakpoint(m_lLine, File:=m_lFile, Condition:=Trim$(txtCondition.Text), Hits:=lHits, Log:=txtLog.Text)
    End If
    labError.Caption = Replace(sError, "&", "&&")
    If LenB(sError) = 0 Then
        Unload Me
    End If
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
