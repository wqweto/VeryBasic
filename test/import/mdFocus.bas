Attribute VB_Name = "mdFocus"
'--- which moves of the focus ask the control before with Validate, and a control by the name of this project
Option Explicit

Private Const WM_KEYDOWN                    As Long = &H100
Private Const WM_KEYUP                      As Long = &H101
Private Const WM_SYSKEYDOWN                 As Long = &H104
Private Const WM_SYSKEYUP                   As Long = &H105
Private Const WM_LBUTTONDOWN                As Long = &H201
Private Const WM_LBUTTONUP                  As Long = &H202

Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SetFocusTo Lib "user32" Alias "SetFocus" (ByVal hWnd As Long) As Long
Private Declare Function LoadKeyboardLayout Lib "user32" Alias "LoadKeyboardLayoutA" (ByVal pwszKLID As String, ByVal Flags As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long

Public g_bCancel            As Boolean

'--- the messages that are posted and those that they post themselves
Private Sub Wait()
    Dim lIdx            As Long

    For lIdx = 1 To 4
        DoEvents
    Next
    Log "on " & fFocus.ActiveControl.Name
End Sub

Private Sub SendKey(ByVal lKey As Long)
    PostMessage GetFocus(), WM_KEYDOWN, lKey, 1
    PostMessage GetFocus(), WM_KEYUP, lKey, &HC0000001
    Wait
End Sub

'--- Windows makes WM_SYSCHAR from it when the keyboard has latin letters
Private Sub SendLetter(ByVal lKey As Long)
    PostMessage GetFocus(), WM_SYSKEYDOWN, lKey, &H20000001
    PostMessage GetFocus(), WM_SYSKEYUP, lKey, &HE0000001
    Wait
End Sub

Private Sub SendClick(ByVal hWnd As Long)
    PostMessage hWnd, WM_LBUTTONDOWN, 1, &H50005
    DoEvents
    DoEvents
    PostMessage hWnd, WM_LBUTTONUP, 0, &H50005
    Wait
End Sub

Sub Main()
    Dim oControl        As Object

    On Error GoTo EH
    LoadKeyboardLayout "00000409", 1
    fFocus.Show
    Wait
    With fFocus
        Log "code"
        .txtTwo.SetFocus
        Wait
        Log "code, no validation"
        .txtFree.SetFocus
        Wait
        SendKey vbKeyTab
        .txtOne.SetFocus
        Wait
        Log "Tab"
        SendKey vbKeyTab
        SendKey vbKeyTab
        SendKey vbKeyTab
        SendKey vbKeyTab
        .cmdGo.SetFocus
        Wait
        Log "arrow"
        SendKey vbKeyRight
        SendKey vbKeyTab
        Log "SetFocus of Windows"
        SetFocusTo .txtOne.hWnd
        Wait
        SetFocusTo .txtTwo.hWnd
        Wait
        SendKey vbKeyTab
        SendKey vbKeyTab
        .txtOne.SetFocus
        Wait
        Log "code in an event"
        SendKey vbKeyF3
        Log "click"
        SendClick .txtOne.hWnd
        Log "click and code"
        SendClick .cmdGo.hWnd
        Log "letter"
        SendLetter vbKeyK
        SendLetter vbKeyG
        Log "user control"
        .ucOne.SetFocus
        Wait
        .ucOne.MoveInside
        Wait
        .txtOne.SetFocus
        Wait
        SendClick .ucOne.InnerWindow
        SendKey vbKeyTab
        .ucTwo.SetFocus
        Wait
        .ucOne.SetFocus
        Wait
        SendClick .ucTwo.InnerWindow
        SendClick .ucOne.InnerWindow
        SendClick .ucTwo.InnerWindow
        SendKey vbKeyTab
        .ucTwo.SetFocus
        Wait
        .ucOne.SetFocus
        Wait
        .ucOne.MoveInside
        Wait
        SendLetter vbKeyK
        .optOne.SetFocus
        Wait
        Log "options"
        SendKey vbKeyDown
        SendKey vbKeyTab
        .chkOne.SetFocus
        Wait
        SendKey vbKeyTab
        SendKey vbKeyTab
        SendKey vbKeyTab
        Log "Cancel"
        .txtOne.SetFocus
        Wait
        g_bCancel = True
        SendKey vbKeyTab
        SendClick .txtTwo.hWnd
        SendClick .txtFree.hWnd
        SendClick .txtTwo.hWnd
        SendKey vbKeyTab
        SendLetter vbKeyG
        SendLetter vbKeyK
        SetFocusTo .txtTwo.hWnd
        Wait
        SendKey vbKeyTab
        SendKey vbKeyTab
        .cmdGo.SetFocus
        Wait
        SendKey vbKeyRight
        SendKey vbKeyTab
        .optOne.SetFocus
        Wait
        SendKey vbKeyDown
        SendKey vbKeyTab
        g_bCancel = False
        Log "Controls.Add"
        Set oControl = .Controls.Add("FocusTest.ucFocus", "ucNew")
        Log TypeName(oControl) & " " & oControl.Name
        Log "Unload"
        .ucTwo.SetFocus
        Wait
    End With
    Unload fFocus
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
    Resume Next
End Sub
