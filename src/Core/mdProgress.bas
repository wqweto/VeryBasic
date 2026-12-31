Attribute VB_Name = "mdProgress"
'=========================================================================
'
' VeryBasic
'
' Tells the IDE how far loading, compiling and building are, as events of
' doc/SERVICE-PROTOCOL.md. veb build does it with --progress
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const WM_APP                        As Long = &H8000&

Private Declare Function GetTickCount Lib "kernel32" () As Long
Private Declare Function PostMessage Lib "user32" Alias "PostMessageW" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_EVENT                 As String = "progress"
Private Const DBL_UNKNOWN               As Double = -1
'--- times in milliseconds
Private Const LNG_QUIET                 As Long = 300
Private Const LNG_INTERVAL              As Long = 100

Private m_bIsOn                     As Boolean
Private m_bIsShown                  As Boolean
Private m_hWnd                      As LongPtr
Private m_sStage                    As String
Private m_dblStarted                As Double
Private m_dblLast                   As Double

'=========================================================================
' Functions
'=========================================================================

'--- the window gets a message after each event, 0 when the other side reads without it
Public Sub StartProgress(ByVal hWnd As LongPtr)
    m_bIsOn = True
    m_bIsShown = False
    m_hWnd = hWnd
    m_sStage = vbNullString
    m_dblStarted = pvGetTime()
    m_dblLast = 0
End Sub

'--- an event without a text when something was shown
Public Sub EndProgress()
    If m_bIsShown Then
        pvSendEvent vbNullString, vbNullString, 0
    End If
    m_bIsOn = False
    m_bIsShown = False
End Sub

'--- Share is from 0 to 1, or missing when nobody knows it. What takes a short time shows nothing
Public Sub ReportProgress(sStage As String, Optional ByVal Share As Double = DBL_UNKNOWN, Optional Detail As String)
    Dim dblNow          As Double

    If Not m_bIsOn Then
        Exit Sub
    End If
    dblNow = pvGetTime()
    If dblNow - m_dblStarted < LNG_QUIET Then
        Exit Sub
    ElseIf sStage = m_sStage And dblNow - m_dblLast < LNG_INTERVAL Then
        Exit Sub
    End If
    m_bIsShown = True
    m_sStage = sStage
    m_dblLast = dblNow
    pvSendEvent sStage, Detail, IIf(Share < 0, -1, Int(Share * 100))
End Sub

Private Sub pvSendEvent(sStage As String, sDetail As String, ByVal lPercent As Long)
    WriteOutput Join(Array("0", STR_EVENT, EscapeField(sStage), CStr(lPercent), EscapeField(sDetail)), vbTab) & vbCrLf
    If m_hWnd <> 0 Then
        Call PostMessage(m_hWnd, WM_APP, 0, 0)
    End If
End Sub

'--- without a sign, so it is never smaller than before
Private Function pvGetTime() As Double
    pvGetTime = GetTickCount()
    If pvGetTime < 0 Then
        pvGetTime = pvGetTime + 4294967296#
    End If
End Function
