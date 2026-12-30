VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cThunks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_pSubclass     As IUnknown
Private m_pTimer        As IUnknown

Private Property Get pvAddressOfSubclassProc() As cThunks
    Set pvAddressOfSubclassProc = InitAddressOfMethod(Me, 5)
End Property

Public Property Get HasTimer() As Boolean
    HasTimer = (ThunkPrivateData(m_pTimer) <> 0)
End Property

Public Sub Attach(ByVal hWnd As Long)
    Set m_pSubclass = InitSubclassingThunk(hWnd, Me, pvAddressOfSubclassProc.SubclassProc(0, 0, _
        0, 0, 0))
End Sub

Public Sub Detach()
    TerminateSubclassingThunk m_pSubclass, Me
End Sub

Public Sub StartTimer()
    Dim oAddressOf      As cThunks

    Set oAddressOf = InitAddressOfMethod(Me, 0)
    If Not oAddressOf Is Nothing Then
        Set m_pTimer = InitFireOnceTimerThunk(Me, oAddressOf.TimerProc, Delay:=20)
    End If
End Sub

Public Function SubclassProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
Attribute SubclassProc.VB_MemberFlags = "40"
    If wMsg = &H401 Then
        Log "message " & wParam & " " & lParam
        Handled = True
        SubclassProc = CallNextSubclassProc(m_pSubclass, hWnd, wMsg, wParam, lParam) + 5
    End If
End Function

Public Function TimerProc() As Long
Attribute TimerProc.VB_MemberFlags = "40"
    Log "fired"
End Function