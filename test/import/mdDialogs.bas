Attribute VB_Name = "mdDialogs"
'--- answers a dialog that is going to open: writes the text in its field and presses the button
Option Explicit

Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
Private Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWnd1 As Long, ByVal hWnd2 As Long, ByVal lpsz1 As String, ByVal lpsz2 As String) As Long
Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
Private Declare Function SendMessageText Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As String) As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As Long, lpdwProcessId As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long

Private m_lTimer            As Long
Private m_lTicks            As Long
Private m_sTitle            As String
Private m_sText             As String
Private m_lButton           As Long

Public Sub AnswerDialog(ByVal sTitle As String, ByVal sText As String, ByVal lButton As Long)
    m_sTitle = sTitle
    m_sText = sText
    m_lButton = lButton
    m_lTicks = 0
    m_lTimer = SetTimer(0, 0, 100, AddressOf OnTimer)
End Sub

Public Sub OnTimer(ByVal hWnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)
    Dim hDialog         As Long
    Dim hEdit           As Long

    m_lTicks = m_lTicks + 1
    hDialog = FindDialog()
    If hDialog = 0 Then
        If m_lTicks > 50 Then
            KillTimer 0, m_lTimer
            Log "no dialog " & m_sTitle
        End If
        Exit Sub
    End If
    If m_lTicks < 5 Then
        Exit Sub
    End If
    KillTimer 0, m_lTimer
    Log "dialog " & m_sTitle
    If Len(m_sText) <> 0 Then
        hEdit = FindEdit(hDialog)
        SendMessageText hEdit, &HC, 0, m_sText
    End If
    PostMessage hDialog, &H111, m_lButton, 0
End Sub

'--- its title is in the language of Windows
Private Function FindDialog() As Long
    Dim lProcess        As Long

    Do
        FindDialog = FindWindowEx(0, FindDialog, "#32770", vbNullString)
        If FindDialog <> 0 Then
            GetWindowThreadProcessId FindDialog, lProcess
        End If
    Loop While FindDialog <> 0 And lProcess <> GetCurrentProcessId()
End Function

Private Function FindEdit(ByVal hParent As Long) As Long
    Dim hChild          As Long
    Dim sClass          As String

    hChild = FindWindowEx(hParent, 0, vbNullString, vbNullString)
    Do While hChild <> 0 And FindEdit = 0
        If IsWindowVisible(hChild) <> 0 Then
            sClass = Space$(100)
            sClass = Left$(sClass, GetClassName(hChild, sClass, 100))
            If sClass = "Edit" Then
                FindEdit = hChild
            Else
                FindEdit = FindEdit(hChild)
            End If
        End If
        hChild = FindWindowEx(hParent, hChild, vbNullString, vbNullString)
    Loop
End Function