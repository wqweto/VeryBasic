VERSION 5.00
Begin VB.Form fThunks 
   Caption         =   "Thunks"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4000
   ScaleHeight     =   2000
   ScaleWidth      =   4000
   Begin ThunksTest.ucThunks ucOne 
      Height          =   400
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   706
   End
End
Attribute VB_Name = "fThunks"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Calls                As Long
Private m_pRedirect         As IUnknown
Private m_pSubclass         As IUnknown
Private m_pTimer            As IUnknown

Private Property Get AddressOfSubclassProc() As fThunks
    Set AddressOfSubclassProc = InitAddressOfMethod(Me, 5)
End Property

Private Property Get AddressOfTimerProc() As fThunks
    Set AddressOfTimerProc = InitAddressOfMethod(Me, 0)
End Property

Private Sub Form_Load()
    Set m_pRedirect = InitSubclassingThunk(hWnd, Me, AddressOf RedirectWndProc)
    Set m_pSubclass = InitSubclassingThunk(hWnd, Me, AddressOfSubclassProc.SubclassProc(0, 0, 0, 0, 0))
    Set m_pTimer = InitFireOnceTimerThunk(Me, AddressOfTimerProc.TimerProc(), Delay:=60)
End Sub

Public Function SubclassProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
Attribute SubclassProc.VB_MemberFlags = "40"
    If wMsg = WM_TEST Then
        Calls = Calls + 1
        Log "form " & wParam & " " & lParam & " " & Calls
    End If
End Function

Public Function WndProc(ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean) As Long
    If wMsg = WM_TEST Then
        Log "redirected " & wParam & " " & lParam
        Handled = True
        WndProc = 7
    End If
End Function

Public Function TimerProc() As Long
    Log "form fired"
End Function
