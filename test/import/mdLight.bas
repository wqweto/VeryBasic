Attribute VB_Name = "mdLight"
'--- user controls without a window: what they draw and in which order, the mouse, the focus and the keys
Option Explicit

Private Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function GetFocus Lib "user32" () As Long
Private Declare Function GetPixel Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hDC As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Sub ShowPicture(ByVal sTitle As String)
    Const STEP_SIZE     As Long = 4
    Dim lX              As Long
    Dim lY              As Long
    Dim hDC             As Long
    Dim sLine           As String

    DoEvents
    DoEvents
    Log sTitle
    hDC = GetDC(fLight.hWnd)
    For lY = 18 To 62 Step STEP_SIZE
        sLine = vbNullString
        For lX = 18 To 306 Step STEP_SIZE
            Select Case GetPixel(hDC, lX, lY)
            Case &HC0C0C0
                sLine = sLine & "."
            Case vbYellow
                sLine = sLine & "y"
            Case vbRed
                sLine = sLine & "r"
            Case vbGreen
                sLine = sLine & "g"
            Case vbMagenta
                sLine = sLine & "m"
            Case vbCyan
                sLine = sLine & "c"
            Case &HFFC0C0
                sLine = sLine & "l"
            Case Else
                sLine = sLine & "?"
            End Select
        Next
        Log "  " & sLine
    Next
    ReleaseDC fLight.hWnd, hDC
End Sub

Private Sub PressMouse(ByVal lX As Long, ByVal lY As Long)
    Const WM_LBUTTONDOWN As Long = &H201
    Const WM_LBUTTONUP  As Long = &H202

    Log "mouse " & lX & "," & lY
    SendMessage fLight.hWnd, WM_LBUTTONDOWN, 1, lY * &H10000 + lX
    SendMessage fLight.hWnd, WM_LBUTTONUP, 0, lY * &H10000 + lX
    DoEvents
End Sub

Private Sub PressKey(ByVal lKey As Long)
    Const WM_KEYDOWN    As Long = &H100

    Log "key " & lKey
    PostMessage GetFocus(), WM_KEYDOWN, lKey, 1
    DoEvents
    DoEvents
    Log "  active " & fLight.ActiveControl.Name
End Sub

Sub Main()
    fLight.Show
    DoEvents
    Log "window " & fLight.ctlSolid.WindowHandle & " scale " & fLight.ctlSolid.Width & "x" & fLight.ctlSolid.Height
    ShowPicture "start"
    fLight.ctlSolid.DrawOutside
    fLight.ctlClip.DrawOutside
    fLight.ctlFree.DrawOutside
    ShowPicture "drawn outside of Paint"
    fLight.ctlSolid.EraseAll
    fLight.ctlFree.EraseAll
    ShowPicture "erased"
    fLight.ctlFree.Move 2550, 360
    fLight.ctlSolid.Visible = False
    ShowPicture "moved and hidden"
    fLight.ctlSolid.Visible = True
    fLight.ctlSolid.ZOrder vbBringToFront
    ShowPicture "in front"
    PressMouse 100, 25
    PressMouse 142, 55
    PressMouse 174, 30
    PressMouse 172, 62
    PressMouse 250, 55
    fLight.txtWindow.SetFocus
    DoEvents
    PressKey vbKeyTab
    PressKey vbKeyA
    PressKey vbKeyTab
    PressKey vbKeyTab
    Unload fLight
End Sub
