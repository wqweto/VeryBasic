Attribute VB_Name = "mdKeys"
'--- keys for a window inside of a user control, the focus there, and a copied address of the control
Option Explicit

Private Const WM_KEYDOWN                    As Long = &H100
Private Const WM_KEYUP                      As Long = &H101

Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function SetKeyboardState Lib "user32" (lpKeyState As Any) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

Public g_bEnds              As Boolean

Private Sub SendKey(ByVal lKey As Long, Optional ByVal Shift As Boolean)
    Dim baState(0 To 255) As Byte
    Dim lIdx            As Long

    If Shift Then
        baState(vbKeyShift) = &H80
    End If
    SetKeyboardState baState(0)
    PostMessage GetFocus(), WM_KEYDOWN, lKey, 1
    For lIdx = 1 To 3
        DoEvents
    Next
    PostMessage GetFocus(), WM_KEYUP, lKey, &HC0000001
    For lIdx = 1 To 3
        DoEvents
    Next
    Log "key " & lKey & ": " & fKeys.ActiveControl.Name
End Sub

Private Function GetUserControl(ByVal oControl As Object) As VB.UserControl
    Dim oCopy           As VB.UserControl

    CopyMemory oCopy, ObjPtr(oControl), 4
    Set GetUserControl = oCopy
    CopyMemory oCopy, 0&, 4
End Function

Sub Main()
    fKeys.Show
    DoEvents
    fKeys.ucOne.ShowState "Show"
    fKeys.ucTwo.ShowState "Show"
    SendKey vbKeyF2
    SendKey vbKeyReturn
    SendKey vbKeyEscape
    SendKey vbKeyRight
    SendKey vbKeyRight, Shift:=True
    SendKey vbKeyLeft
    SendKey vbKeyTab
    fKeys.ucTwo.ShowState "Tab"
    SendKey vbKeyTab
    fKeys.ucTwo.ShowState "Tab"
    SendKey vbKeyTab, Shift:=True
    Log GetUserControl(fKeys.ucOne.Object).Ambient.DisplayName & " " & GetUserControl(fKeys.ucOne.Object).ParentControls.Count
    g_bEnds = True
    Unload fKeys
End Sub
