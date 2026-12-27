VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cCodeEdit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Rich edit window of the system for source text, with colored lines.
' It sends no events, the form asks it from a timer
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for CreateWindowEx
Private Const WS_CHILD                      As Long = &H40000000
Private Const WS_VISIBLE                    As Long = &H10000000
Private Const WS_VSCROLL                    As Long = &H200000
Private Const WS_HSCROLL                    As Long = &H100000
Private Const WS_TABSTOP                    As Long = &H10000
Private Const ES_MULTILINE                  As Long = &H4
Private Const ES_AUTOVSCROLL                As Long = &H40
Private Const ES_AUTOHSCROLL                As Long = &H80
Private Const ES_NOHIDESEL                  As Long = &H100
'--- for SendMessage
Private Const WM_SETREDRAW                  As Long = &HB
Private Const WM_SETTEXT                    As Long = &HC
Private Const WM_GETTEXT                    As Long = &HD
Private Const WM_GETTEXTLENGTH              As Long = &HE
Private Const EM_SCROLLCARET                As Long = &HB7
Private Const EM_GETMODIFY                  As Long = &HB8
Private Const EM_SETMODIFY                  As Long = &HB9
Private Const EM_GETLINECOUNT               As Long = &HBA
Private Const EM_LINEINDEX                  As Long = &HBB
Private Const EM_LINELENGTH                 As Long = &HC1
Private Const EM_EMPTYUNDOBUFFER            As Long = &HCD
Private Const EM_GETFIRSTVISIBLELINE        As Long = &HCE
Private Const EM_SETREADONLY                As Long = &HCF
Private Const EM_POSFROMCHAR                As Long = &HD6
Private Const EM_CHARFROMPOS                As Long = &HD7
Private Const EM_EXGETSEL                   As Long = &H434
Private Const EM_EXLIMITTEXT                As Long = &H435
Private Const EM_EXLINEFROMCHAR             As Long = &H436
Private Const EM_EXSETSEL                   As Long = &H437
Private Const EM_GETOLEINTERFACE            As Long = &H43C
Private Const EM_SETCHARFORMAT              As Long = &H444
Private Const EM_GETTEXTRANGE               As Long = &H44B
Private Const EM_GETSCROLLPOS               As Long = &H4DD
Private Const EM_SETSCROLLPOS               As Long = &H4DE
'--- for EM_SETCHARFORMAT
Private Const SCF_DEFAULT                   As Long = 0
Private Const SCF_SELECTION                 As Long = 1
Private Const SCF_ALL                       As Long = 4
Private Const CFM_BACKCOLOR                 As Long = &H4000000
Private Const CFM_FACE                      As Long = &H20000000
Private Const CFM_COLOR                     As Long = &H40000000
Private Const CFM_SIZE                      As Long = &H80000000
'--- for ITextDocument.Undo
Private Const tomSuspend                    As Long = -9999995
Private Const tomResume                     As Long = -9999994

Private Declare Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, ByVal dwStyle As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetFocus Lib "user32" () As LongPtr
Private Declare Function InvalidateRect Lib "user32" (ByVal hWnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare Function MoveWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SetFocusWindow Lib "user32" Alias "SetFocus" (ByVal hWnd As LongPtr) As LongPtr

Private Type POINTAPI
    X                   As Long
    Y                   As Long
End Type

Private Type CHARRANGE
    cpMin               As Long
    cpMax               As Long
End Type

Private Type TEXTRANGE
    chrg                As CHARRANGE
    lpstrText           As LongPtr
End Type

Private Type CHARFORMAT2
    cbSize              As Long
    dwMask              As Long
    dwEffects           As Long
    yHeight             As Long
    yOffset             As Long
    crTextColor         As Long
    bCharSet            As Byte
    bPitchAndFamily     As Byte
    szFaceName(0 To 63) As Byte
    wWeight             As Integer
    sSpacing            As Integer
    crBackColor         As Long
    lcid                As Long
    dwReserved          As Long
    sStyle              As Integer
    wKerning            As Integer
    bUnderlineType      As Byte
    bAnimation          As Byte
    bRevAuthor          As Byte
    bReserved1          As Byte
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_LIBRARY               As String = "riched20.dll"
Private Const STR_CLASS                 As String = "RichEdit20W"
Private Const STR_FONT                  As String = "Courier New"
Private Const LNG_FONT_SIZE             As Long = 200

Private m_hWnd                      As LongPtr
Private m_oDocument                 As Object
Private m_bModified                 As Boolean

'=========================================================================
' Properties
'=========================================================================

Property Get hWnd() As LongPtr
    hWnd = m_hWnd
End Property

Property Get Text() As String
    Dim lSize           As Long

    lSize = SendMessage(m_hWnd, WM_GETTEXTLENGTH, 0, 0)
    Text = String$(lSize + 1, 0)
    Text = Left$(Text, SendMessage(m_hWnd, WM_GETTEXT, lSize + 1, StrPtr(Text)))
End Property

'--- there is nothing to undo after that
Property Let Text(sValue As String)
    Call SendMessage(m_hWnd, WM_SETTEXT, 0, StrPtr(sValue))
    Call SendMessage(m_hWnd, EM_EMPTYUNDOBUFFER, 0, 0)
    IsModified = False
End Property

Property Get IsModified() As Boolean
    IsModified = (SendMessage(m_hWnd, EM_GETMODIFY, 0, 0) <> 0)
End Property

Property Let IsModified(ByVal bValue As Boolean)
    Call SendMessage(m_hWnd, EM_SETMODIFY, Abs(bValue), 0)
End Property

Property Let IsReadOnly(ByVal bValue As Boolean)
    Call SendMessage(m_hWnd, EM_SETREADONLY, Abs(bValue), 0)
End Property

Property Get HasFocus() As Boolean
    HasFocus = (GetFocus() = m_hWnd)
End Property

Property Get LineCount() As Long
    LineCount = SendMessage(m_hWnd, EM_GETLINECOUNT, 0, 0)
End Property

'--- the line with the caret. Lines are numbered from 1
Property Get Line() As Long
    Dim uRange          As CHARRANGE

    Call SendMessage(m_hWnd, EM_EXGETSEL, 0, VarPtr(uRange))
    Line = SendMessage(m_hWnd, EM_EXLINEFROMCHAR, 0, uRange.cpMax) + 1
End Property

'--- scrolls to it as well
Property Let Line(ByVal lValue As Long)
    Dim uRange          As CHARRANGE

    uRange.cpMin = SendMessage(m_hWnd, EM_LINEINDEX, lValue - 1, 0)
    If uRange.cpMin >= 0 Then
        uRange.cpMax = uRange.cpMin
        Call SendMessage(m_hWnd, EM_EXSETSEL, 0, VarPtr(uRange))
        Call SendMessage(m_hWnd, EM_SCROLLCARET, 0, 0)
    End If
End Property

Property Get FirstVisibleLine() As Long
    FirstVisibleLine = SendMessage(m_hWnd, EM_GETFIRSTVISIBLELINE, 0, 0) + 1
End Property

'=========================================================================
' Methods
'=========================================================================

Public Sub CreateEdit(ByVal hParent As LongPtr)
    Dim uFormat         As CHARFORMAT2
    Dim lIdx            As Long
    Dim pUnknown        As IUnknown

    Call LoadLibrary(StrPtr(STR_LIBRARY))
    m_hWnd = CreateWindowEx(0, StrPtr(STR_CLASS), 0, WS_CHILD Or WS_VISIBLE Or WS_VSCROLL Or WS_HSCROLL Or WS_TABSTOP Or ES_MULTILINE Or ES_AUTOVSCROLL Or ES_AUTOHSCROLL Or ES_NOHIDESEL, 0, 0, 100, 100, hParent, 0, App.hInstance, 0)
    Call SendMessage(m_hWnd, EM_EXLIMITTEXT, 0, &H7FFFFFF)
    uFormat.cbSize = LenB(uFormat)
    uFormat.dwMask = CFM_FACE Or CFM_SIZE Or CFM_COLOR Or CFM_BACKCOLOR
    uFormat.dwEffects = CFM_COLOR Or CFM_BACKCOLOR
    uFormat.yHeight = LNG_FONT_SIZE
    For lIdx = 1 To Len(STR_FONT)
        uFormat.szFaceName(2 * lIdx - 2) = Asc(Mid$(STR_FONT, lIdx, 1))
    Next
    Call SendMessage(m_hWnd, EM_SETCHARFORMAT, SCF_DEFAULT, VarPtr(uFormat))
    Call SendMessage(m_hWnd, EM_GETOLEINTERFACE, 0, VarPtr(pUnknown))
    Set m_oDocument = pUnknown
End Sub

Public Sub DestroyEdit()
    Set m_oDocument = Nothing
    If m_hWnd <> 0 Then
        Call DestroyWindow(m_hWnd)
        m_hWnd = 0
    End If
End Sub

Public Sub MoveEdit(ByVal lLeft As Long, ByVal lTop As Long, ByVal lWidth As Long, ByVal lHeight As Long)
    Call MoveWindow(m_hWnd, lLeft, lTop, lWidth, lHeight, 1)
End Sub

Public Sub SetFocus()
    Call SetFocusWindow(m_hWnd)
End Sub

'--- in pixels, -1 if there is no such line
Public Function GetLineTop(ByVal lLine As Long) As Long
    Dim lChar           As Long
    Dim uPoint          As POINTAPI

    lChar = SendMessage(m_hWnd, EM_LINEINDEX, lLine - 1, 0)
    If lChar < 0 Then
        GetLineTop = -1
    Else
        Call SendMessage(m_hWnd, EM_POSFROMCHAR, VarPtr(uPoint), lChar)
        GetLineTop = uPoint.Y
    End If
End Function

'--- a name with its members, such as oItem.Next.Value, that ends with the word at this place
Public Function GetNameAt(ByVal lLeft As Long, ByVal lTop As Long) As String
    Dim uPoint          As POINTAPI
    Dim lChar           As Long
    Dim lLine           As Long
    Dim lStart          As Long

    uPoint.X = lLeft
    uPoint.Y = lTop
    lChar = SendMessage(m_hWnd, EM_CHARFROMPOS, 0, VarPtr(uPoint))
    lLine = SendMessage(m_hWnd, EM_EXLINEFROMCHAR, 0, lChar)
    lStart = SendMessage(m_hWnd, EM_LINEINDEX, lLine, 0)
    GetNameAt = pvFindName(pvGetRange(lStart, lStart + SendMessage(m_hWnd, EM_LINELENGTH, lStart, 0)), lChar - lStart + 1)
End Function

'--- the selected text, or the name at the caret
Public Function GetSelectedName() As String
    Dim uRange          As CHARRANGE
    Dim lStart          As Long

    Call SendMessage(m_hWnd, EM_EXGETSEL, 0, VarPtr(uRange))
    If uRange.cpMax > uRange.cpMin Then
        GetSelectedName = pvGetRange(uRange.cpMin, uRange.cpMax)
        If InStr(GetSelectedName, vbCr) > 0 Then
            GetSelectedName = Left$(GetSelectedName, InStr(GetSelectedName, vbCr) - 1)
        End If
    Else
        lStart = SendMessage(m_hWnd, EM_LINEINDEX, SendMessage(m_hWnd, EM_EXLINEFROMCHAR, 0, uRange.cpMin), 0)
        GetSelectedName = pvFindName(pvGetRange(lStart, lStart + SendMessage(m_hWnd, EM_LINELENGTH, lStart, 0)), uRange.cpMin - lStart + 1)
    End If
End Function

'--- changes of color are not edits, not for undo and keep the selection
Public Sub BeginColors()
    m_bModified = IsModified
    pvSuspendUndo True
    Call SendMessage(m_hWnd, WM_SETREDRAW, 0, 0)
End Sub

'--- lLine is 0 for all lines, a color -1 for the usual one
Public Sub ColorLine(ByVal lLine As Long, ByVal clrText As Long, ByVal clrBack As Long)
    Dim uFormat         As CHARFORMAT2
    Dim uOld            As CHARRANGE
    Dim uRange          As CHARRANGE
    Dim uScroll         As POINTAPI

    uFormat.cbSize = LenB(uFormat)
    uFormat.dwMask = CFM_COLOR Or CFM_BACKCOLOR
    If clrText = -1 Then
        uFormat.dwEffects = CFM_COLOR
    Else
        uFormat.crTextColor = clrText
    End If
    If clrBack = -1 Then
        uFormat.dwEffects = uFormat.dwEffects Or CFM_BACKCOLOR
    Else
        uFormat.crBackColor = clrBack
    End If
    If lLine = 0 Then
        Call SendMessage(m_hWnd, EM_SETCHARFORMAT, SCF_ALL, VarPtr(uFormat))
        Exit Sub
    End If
    uRange.cpMin = SendMessage(m_hWnd, EM_LINEINDEX, lLine - 1, 0)
    If uRange.cpMin < 0 Then
        Exit Sub
    End If
    uRange.cpMax = uRange.cpMin + SendMessage(m_hWnd, EM_LINELENGTH, uRange.cpMin, 0)
    Call SendMessage(m_hWnd, EM_GETSCROLLPOS, 0, VarPtr(uScroll))
    Call SendMessage(m_hWnd, EM_EXGETSEL, 0, VarPtr(uOld))
    Call SendMessage(m_hWnd, EM_EXSETSEL, 0, VarPtr(uRange))
    Call SendMessage(m_hWnd, EM_SETCHARFORMAT, SCF_SELECTION, VarPtr(uFormat))
    Call SendMessage(m_hWnd, EM_EXSETSEL, 0, VarPtr(uOld))
    Call SendMessage(m_hWnd, EM_SETSCROLLPOS, 0, VarPtr(uScroll))
End Sub

Public Sub EndColors()
    Call SendMessage(m_hWnd, WM_SETREDRAW, 1, 0)
    Call InvalidateRect(m_hWnd, 0, 1)
    pvSuspendUndo False
    IsModified = m_bModified
End Sub

Private Sub pvSuspendUndo(ByVal bSuspend As Boolean)
    If Not m_oDocument Is Nothing Then
        m_oDocument.Undo IIf(bSuspend, tomSuspend, tomResume)
    End If
End Sub

Private Function pvGetRange(ByVal lFrom As Long, ByVal lTo As Long) As String
    Dim uRange          As TEXTRANGE

    pvGetRange = String$(lTo - lFrom + 1, 0)
    uRange.chrg.cpMin = lFrom
    uRange.chrg.cpMax = lTo
    uRange.lpstrText = StrPtr(pvGetRange)
    pvGetRange = Left$(pvGetRange, SendMessage(m_hWnd, EM_GETTEXTRANGE, 0, VarPtr(uRange)))
End Function

Private Function pvFindName(sLine As String, ByVal lPos As Long) As String
    Dim lStart          As Long
    Dim lEnd            As Long

    lStart = lPos
    Do While lStart > 1
        If Not Mid$(sLine, lStart - 1, 1) Like "[A-Za-z0-9_.]" Then
            Exit Do
        End If
        lStart = lStart - 1
    Loop
    lEnd = lPos
    Do While lEnd <= Len(sLine)
        If Not Mid$(sLine, lEnd, 1) Like "[A-Za-z0-9_]" Then
            Exit Do
        End If
        lEnd = lEnd + 1
    Loop
    pvFindName = Mid$(sLine, lStart, lEnd - lStart)
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Terminate()
    DestroyEdit
End Sub
