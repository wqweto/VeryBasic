VERSION 5.00
Begin VB.UserControl ucBar 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1800
   ScaleHeight     =   40
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   120
End
Attribute VB_Name = "ucBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event Changed(ByVal Value As Long)

Private m_lMax                      As Long
Private m_lValue                    As Long

Public Property Get hWnd() As Long
Attribute hWnd.VB_UserMemId = -515
    hWnd = UserControl.hWnd
End Property

Public Property Get Max() As Long
    Max = m_lMax
End Property

Public Property Let Max(ByVal lValue As Long)
    m_lMax = lValue
    PropertyChanged "Max"
End Property

Public Property Get Value() As Long
Attribute Value.VB_UserMemId = 0
    Value = m_lValue
End Property

Public Property Let Value(ByVal lValue As Long)
    m_lValue = lValue
    Refresh
    RaiseEvent Changed(lValue)
End Property

Public Sub Refresh()
    Cls
    If m_lMax > 0 Then
        Line (0, 0)-(ScaleWidth * m_lValue \ m_lMax, ScaleHeight), vbBlue, BF
    End If
End Sub

'--- its own size is in twips, the form has it in its scale
Public Sub Enlarge()
    Log "bar size " & Width & " " & UserControl.Height & " " & Extender.Width & " " & Extender.Height
    Width = Width + 10 * Screen.TwipsPerPixelX
    UserControl.Height = UserControl.Height + 5 * Screen.TwipsPerPixelY
    Log "bar size " & Width & " " & UserControl.Height & " " & Extender.Width & " " & Extender.Height
End Sub

Private Sub UserControl_Initialize()
    Log "bar initialize"
    m_lMax = 1
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    m_lMax = PropBag.ReadProperty("Max", 5)
    Log "bar read " & m_lMax & " " & PropBag.ReadProperty("Other", "none")
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Max", m_lMax, 5
End Sub

Private Sub UserControl_Resize()
    Log "bar resize " & ScaleWidth & " " & ScaleHeight
End Sub

Private Sub UserControl_Show()
    Log "bar show " & Ambient.UserMode & " " & Extender.Name
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Value = X * m_lMax \ ScaleWidth
End Sub

Private Sub UserControl_GotFocus()
    Log "bar got focus"
End Sub

Private Sub UserControl_EnterFocus()
    Log "bar enter focus"
End Sub

Private Sub UserControl_Terminate()
    Log "bar terminate"
End Sub
