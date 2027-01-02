VERSION 5.00
Begin VB.UserControl ucLightClip 
   BackStyle       =   0  'Transparent
   CanGetFocus     =   0   'False
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   ScaleHeight     =   600
   ScaleWidth      =   900
   Windowless      =   -1  'True
   Begin VB.Label labIn 
      BackColor       =   &H00FFC0C0&
      Height          =   255
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   450
   End
End
Attribute VB_Name = "ucLightClip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'--- a transparent one shows only the controls inside, because it has no mask
Option Explicit
Private Sub Say(ByVal sText As String)
    Log Extender.Name & " " & sText
End Sub

Public Sub DrawOutside()
    Line (0, 600)-(900, 0), vbYellow
End Sub

Public Sub EraseAll()
    Cls
End Sub

Public Property Get WindowHandle() As Long
    WindowHandle = UserControl.hWnd
End Property

Private Sub UserControl_Paint()
    FillStyle = vbFSSolid
    FillColor = vbGreen
    Line (30, 30)-(700, 500), vbRed, B
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Say "down " & Button & " " & X & "," & Y
End Sub

Private Sub UserControl_GotFocus()
    Say "got"
End Sub

Private Sub UserControl_LostFocus()
    Say "lost"
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    Say "key " & KeyCode
End Sub

Private Sub UserControl_Hide()
    Say "hide"
End Sub

Private Sub UserControl_HitTest(X As Single, Y As Single, HitResult As Integer)
    Say "hit test " & X & "," & Y & " " & HitResult
    If X > 750 Then
        HitResult = vbHitResultHit
    End If
End Sub
