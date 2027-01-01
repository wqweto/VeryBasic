VERSION 5.00
Begin VB.UserControl ucThunks 
   ClientHeight    =   400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ScaleHeight     =   400
   ScaleWidth      =   1500
End
Attribute VB_Name = "ucThunks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_pSubclass         As IUnknown
Private m_pTimer            As IUnknown

Private Property Get AddressOfSubclassProc() As ucThunks
    Set AddressOfSubclassProc = InitAddressOfMethod(Me, 5)
End Property

Private Property Get AddressOfTimerProc() As ucThunks
    Set AddressOfTimerProc = InitAddressOfMethod(Me, 0)
End Property

Public Property Get hWnd() As Long
    hWnd = UserControl.hWnd
End Property

Private Sub UserControl_InitProperties()
    pvAttach
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    pvAttach
End Sub

Private Sub pvAttach()
    Set m_pSubclass = InitSubclassingThunk(UserControl.hWnd, Me, AddressOfSubclassProc.SubclassProc(0, 0, 0, 0, 0))
    Set m_pTimer = InitFireOnceTimerThunk(Me, AddressOfTimerProc.TimerProc())
End Sub

Public Function SubclassProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
    If wMsg = WM_TEST Then
        Log "control " & wParam & " " & lParam
        SubclassProc = 9
        Handled = True
    End If
End Function

Public Function TimerProc() As Long
    Log "control fired"
End Function

Private Sub UserControl_Terminate()
    TerminateSubclassingThunk m_pSubclass, Me
    TerminateFireOnceTimerThunk m_pTimer, Me
End Sub
