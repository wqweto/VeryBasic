Attribute VB_Name = "mdThunks"
Option Explicit

'--- the functions of the Modern Subclassing Thunk, only without most of the machine code. So this project does not run in VB6
Private Const MEM_COMMIT                    As Long = &H1000
Private Const PAGE_EXECUTE_READWRITE        As Long = &H40

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal dwExStyle As Long, ByVal lpClassName As Long, ByVal lpWindowName As Long, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As Long, ByVal hMenu As Long, ByVal hInstance As Long, ByVal lpParam As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As Long, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As Long
Private Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcW" (ByVal lpPrevWndFunc As Long, ByVal hWnd As Long, ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function DefSubclassProc Lib "comctl32" Alias "#413" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Public Function InitAddressOfMethod(pObj As Object, ByVal MethodParamCount As Long) As Object
    Const STR_THUNK     As String = "6AAAAABag+oF"
    Const THUNK_SIZE    As Long = 16728
    Dim hThunk          As Long

    hThunk = VirtualAlloc(0, THUNK_SIZE, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    Call CallWindowProc(hThunk, ObjPtr(pObj), MethodParamCount, StrPtr(STR_THUNK), VarPtr(InitAddressOfMethod))
End Function

Public Function InitSubclassingThunk(ByVal hWnd As Long, pObj As Object, ByVal pfnCallback As Long) As IUnknown
    Const THUNK_SIZE    As Long = 492
    Static hThunk       As Long

    #If False Then
        hThunk = 0
    #End If
    If hThunk = 0 Then
        hThunk = VirtualAlloc(0, THUNK_SIZE, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
        If hThunk = 0 Then
            Exit Function
        End If
    End If
    Call CallWindowProc(hThunk, hWnd, pfnCallback, ObjPtr(pObj), VarPtr(InitSubclassingThunk))
End Function

Public Function TerminateSubclassingThunk(pSubclass As IUnknown, pObj As Object) As IUnknown
    If Not pSubclass Is Nothing Then
        Debug.Assert ThunkPrivateData(pSubclass, 2) = ObjPtr(pObj)
        ThunkPrivateData(pSubclass, 2) = 0
        Set pSubclass = Nothing
    End If
End Function

Public Function CallNextSubclassProc(pSubclass As IUnknown, ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    CallNextSubclassProc = DefSubclassProc(hWnd, wMsg, wParam, lParam)
End Function

Public Function InitFireOnceTimerThunk(pObj As Object, _
            ByVal pfnCallback As Long, _
            Optional Delay As Long) As IUnknown
    Const THUNK_SIZE    As Long = 5660
    Dim hThunk          As Long

    hThunk = VirtualAlloc(0, THUNK_SIZE, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
    Call CallWindowProc(hThunk, Delay, pfnCallback, ObjPtr(pObj), VarPtr(InitFireOnceTimerThunk))
End Function

Property Get ThunkPrivateData(pThunk As IUnknown, Optional ByVal Index As Long) As Long
    Dim lPtr            As Long

    lPtr = ObjPtr(pThunk)
    If lPtr <> 0 Then
        Call CopyMemory(ThunkPrivateData, ByVal lPtr + 8 + Index * 4, 4)
    End If
End Property

Property Let ThunkPrivateData(pThunk As IUnknown, Optional ByVal Index As Long, ByVal lValue As Long)
    Dim lPtr            As Long

    lPtr = ObjPtr(pThunk)
    If lPtr <> 0 Then
        Call CopyMemory(ByVal lPtr + 8 + Index * 4, lValue, 4)
    End If
End Property

Public Sub Main()
    Dim oThunks         As cThunks
    Dim hWnd            As Long
    Dim lIdx            As Long

    On Error GoTo EH
    hWnd = CreateWindowEx(0, StrPtr("Static"), 0, 0, 0, 0, 10, 10, 0, 0, App.hInstance, 0)
    Set oThunks = New cThunks
    oThunks.Attach hWnd
    Log "result " & SendMessage(hWnd, &H401, 1, 2)
    oThunks.StartTimer
    Log "timer " & oThunks.HasTimer
    For lIdx = 1 To 20
        Sleep 10
        DoEvents
    Next
    Log "timer " & oThunks.HasTimer
    oThunks.Detach
    Log "result " & SendMessage(hWnd, &H401, 1, 2)
    Exit Sub
EH:
    Log "Error " & Err.Number & " " & Err.Description
End Sub