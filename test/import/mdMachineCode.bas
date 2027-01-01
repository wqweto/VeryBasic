Attribute VB_Name = "mdMachineCode"
'--- the Modern Subclassing Thunk with its own machine code, as it is in many projects
Option Explicit

Public Const WM_TEST                        As Long = &H401
Public Const WH_GETMESSAGE                  As Long = 3

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExA" (ByVal dwExStyle As Long, ByVal lpClassName As String, ByVal lpWindowName As String, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Public Function RedirectWndProc(ByVal This As fThunks, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long, Handled As Boolean, lResult As Long) As Long
    lResult = This.WndProc(hWnd, wMsg, wParam, lParam, Handled)
End Function

Private Sub Wait(ByVal lTime As Long)
    Dim lIdx            As Long

    For lIdx = 1 To lTime \ 10
        Sleep 10
        DoEvents
    Next
End Sub

Public Sub Main()
    Dim oCallback       As cCallback
    Dim pCleanup        As IUnknown
    Dim hWnd            As Long

    On Error GoTo EH
    hWnd = CreateWindowEx(0, "STATIC", "", 0, 0, 0, 10, 10, 0, 0, App.hInstance, 0)
    Set oCallback = New cCallback
    oCallback.Prefix = "class "
    oCallback.Attach hWnd
    Log "result " & SendMessage(hWnd, WM_TEST, 1, 2) & " " & SendMessage(hWnd, WM_TEST, 3, 4)
    oCallback.StartTimer 20
    Log "timer " & oCallback.HasTimer
    Wait 200
    Log "timer " & oCallback.HasTimer
    oCallback.Hook
    PostMessage hWnd, WM_TEST, 6, 0
    Wait 20
    oCallback.Unhook
    oCallback.Detach
    Log "result " & SendMessage(hWnd, WM_TEST, 1, 2)
    oCallback.Attach hWnd
    Set oCallback = Nothing
    Log "result " & SendMessage(hWnd, WM_TEST, 1, 2)
    Load fThunks
    Wait 100
    Log "result " & SendMessage(fThunks.hWnd, WM_TEST, 8, 9) & " " & fThunks.Calls
    Log "result " & SendMessage(fThunks.ucOne.hWnd, WM_TEST, 10, 11)
    Unload fThunks
    Set fThunks = Nothing
    Set pCleanup = InitCleanupThunk(hWnd, "user32", "DestroyWindow")
    Log "window " & IsWindow(hWnd)
    Set pCleanup = Nothing
    Log "window " & IsWindow(hWnd)
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
End Sub
