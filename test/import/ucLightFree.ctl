VERSION 5.00
Begin VB.UserControl ucLightFree 
   BackStyle       =   0  'Transparent
   CanGetFocus     =   0   'False
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   900
   ClipBehavior    =   0  'None
   HitBehavior     =   2  'Use Paint
   ScaleHeight     =   600
   ScaleWidth      =   900
   Windowless      =   -1  'True
End
Attribute VB_Name = "ucLightFree"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'--- a transparent one that draws everywhere and gets the mouse where it has drawn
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
