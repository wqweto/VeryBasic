VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCallback"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Prefix               As String
Private m_pHook             As IUnknown
Private m_pSubclass         As IUnknown
Private m_pTimer            As IUnknown

Private Property Get AddressOfSubclassProc() As cCallback
    Set AddressOfSubclassProc = InitAddressOfMethod(Me, 5)
End Property

Private Property Get AddressOfTimerProc() As cCallback
    Set AddressOfTimerProc = InitAddressOfMethod(Me, 0)
End Property

Private Property Get AddressOfHookProc() As cCallback
    Set AddressOfHookProc = InitAddressOfMethod(Me, 4)
End Property

Public Sub Attach(ByVal hWnd As Long)
    Set m_pSubclass = InitSubclassingThunk(hWnd, Me, AddressOfSubclassProc.SubclassProc(0, 0, 0, 0, 0))
End Sub

Public Sub Detach()
    TerminateSubclassingThunk m_pSubclass, Me
End Sub

Public Sub StartTimer(ByVal lDelay As Long)
    Set m_pTimer = InitFireOnceTimerThunk(Me, AddressOfTimerProc.TimerProc(), Delay:=lDelay)
End Sub

Public Property Get HasTimer() As Boolean
    HasTimer = (ThunkPrivateData(m_pTimer) <> 0)
End Property

Public Sub Hook()
    Set m_pHook = InitHookingThunk(WH_GETMESSAGE, Me, AddressOfHookProc.HookProc(0, 0, 0, 0))
End Sub

Public Sub Unhook()
    TerminateHookingThunk m_pHook, Me
End Sub

Public Function SubclassProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
    If wMsg = WM_TEST Then
        Log Prefix & "message " & wParam & " " & lParam
        Handled = (wParam = 1)
        SubclassProc = 5
    End If
End Function

Public Function TimerProc() As Long
    Log Prefix & "fired"
End Function

Public Function HookProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
    Dim aMessage(0 To 3) As Long

    CopyMemory aMessage(0), ByVal lParam, 16
    If aMessage(1) = WM_TEST Then
        Log Prefix & "hooked " & aMessage(2)
        Handled = True
    End If
End Function

Private Sub Class_Terminate()
    Log Prefix & "end"
End Sub
