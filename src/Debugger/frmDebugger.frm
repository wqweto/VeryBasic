VERSION 5.00
Begin VB.Form frmDebugger 
   Caption         =   "VeryBasic"
   ClientHeight    =   8400
   ClientLeft      =   165
   ClientTop       =   735
   ClientWidth     =   12600
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   560
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   840
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picTip 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000018&
      ForeColor       =   &H80000017&
      Height          =   20
      Left            =   0
      ScaleHeight     =   18
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   98
      TabIndex        =   40
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   100
   End
   Begin VB.Timer tmrLook 
      Enabled         =   0   'False
      Interval        =   50
      Left            =   0
      Top             =   0
   End
   Begin VB.PictureBox picNotice 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   0  'None
      Height          =   48
      Left            =   0
      ScaleHeight     =   48
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   500
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   24
      Visible         =   0   'False
      Width           =   500
      Begin VB.CommandButton cmdIgnore 
         Caption         =   "Ignore From Now On"
         Height          =   25
         Left            =   360
         TabIndex        =   5
         Top             =   12
         Width           =   130
      End
      Begin VB.CommandButton cmdHandler 
         Caption         =   "Go to Handler"
         Height          =   25
         Left            =   240
         TabIndex        =   4
         Top             =   12
         Width           =   110
      End
      Begin VB.TextBox txtNotice 
         BackColor       =   &H00C0E0FF&
         BorderStyle     =   0  'None
         Height          =   40
         Left            =   8
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   4
         Width           =   220
      End
   End
   Begin VB.ComboBox cboFile 
      Height          =   315
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   0
      Width           =   500
   End
   Begin VB.PictureBox picCode 
      Height          =   300
      Left            =   0
      ScaleHeight     =   296
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   496
      TabIndex        =   0
      Top             =   72
      Width           =   500
      Begin VB.PictureBox picGutter 
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
         Height          =   300
         Left            =   0
         ScaleHeight     =   300
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   60
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   0
         Width           =   60
      End
   End
   Begin VB.TextBox txtImmediate 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   100
      Left            =   0
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   7
      Top             =   400
      Width           =   500
   End
   Begin VB.ListBox lstStack 
      Height          =   840
      IntegralHeight  =   0   'False
      Left            =   512
      TabIndex        =   22
      Top             =   16
      Width           =   300
   End
   Begin VB.Label labStack 
      Caption         =   "Calls"
      Height          =   16
      Left            =   512
      TabIndex        =   21
      Top             =   0
      Width           =   300
   End
   Begin VB.ListBox lstLocals 
      Height          =   840
      IntegralHeight  =   0   'False
      Left            =   512
      TabIndex        =   24
      Top             =   136
      Width           =   300
   End
   Begin VB.Label labLocals 
      Caption         =   "Local variables"
      Height          =   16
      Left            =   512
      TabIndex        =   23
      Top             =   120
      Width           =   300
   End
   Begin VB.ListBox lstGlobals 
      Height          =   840
      IntegralHeight  =   0   'False
      Left            =   512
      TabIndex        =   26
      Top             =   256
      Width           =   300
   End
   Begin VB.Label labGlobals 
      Caption         =   "Module variables"
      Height          =   16
      Left            =   512
      TabIndex        =   25
      Top             =   240
      Width           =   300
   End
   Begin VB.ListBox lstWatches 
      Height          =   840
      IntegralHeight  =   0   'False
      Left            =   512
      TabIndex        =   28
      Top             =   376
      Width           =   300
   End
   Begin VB.Label labWatches 
      Caption         =   "Watches"
      Height          =   16
      Left            =   512
      TabIndex        =   27
      Top             =   360
      Width           =   300
   End
   Begin VB.TextBox txtStatus 
      BackColor       =   &H8000000F&
      Height          =   20
      Left            =   0
      Locked          =   -1  'True
      TabIndex        =   30
      TabStop         =   0   'False
      Top             =   536
      Width           =   840
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuSave 
         Caption         =   "&Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuReload 
         Caption         =   "&Reload"
      End
      Begin VB.Menu mnuFileLine 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "E&xit"
      End
   End
   Begin VB.Menu mnuRun 
      Caption         =   "&Run"
      Begin VB.Menu mnuContinue 
         Caption         =   "&Continue"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuPause 
         Caption         =   "&Pause"
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuStepInto 
         Caption         =   "Step &Into"
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuStepOver 
         Caption         =   "Step &Over"
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuStepOut 
         Caption         =   "Step O&ut"
         Shortcut        =   +^{F8}
      End
      Begin VB.Menu mnuRunToCursor 
         Caption         =   "Run to C&ursor"
         Shortcut        =   ^{F8}
      End
      Begin VB.Menu mnuSetNext 
         Caption         =   "Set &Next Statement"
         Shortcut        =   ^{F9}
      End
      Begin VB.Menu mnuRunLine 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRestart 
         Caption         =   "Start &Again"
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuEnd 
         Caption         =   "&End Program"
      End
   End
   Begin VB.Menu mnuDebug 
      Caption         =   "&Debug"
      Begin VB.Menu mnuBreakpoint 
         Caption         =   "Toggle &Breakpoint"
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuRules 
         Caption         =   "Breakpoint &Condition..."
         Shortcut        =   +{F9}
      End
      Begin VB.Menu mnuDebugLine1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuAddWatch 
         Caption         =   "Add &Watch..."
         Shortcut        =   ^W
      End
      Begin VB.Menu mnuStopOnChange 
         Caption         =   "&Stop When It Changes"
      End
      Begin VB.Menu mnuRemoveWatch 
         Caption         =   "&Remove Watch"
      End
      Begin VB.Menu mnuShowValue 
         Caption         =   "Show &Value at Cursor"
         Shortcut        =   ^Q
      End
      Begin VB.Menu mnuDebugLine2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuStopAtHandled 
         Caption         =   "Stop at &Handled Errors"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuIgnored 
         Caption         =   "&Ignored Errors..."
      End
   End
End
Attribute VB_Name = "frmDebugger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Window of the debugger: source text that can be edited while the program
' is stopped, calls, variables, watches and an Immediate window
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As LongPtr, lpPoint As POINTAPI) As Long
Private Declare Function SetWindowText Lib "user32" Alias "SetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare Function WindowFromPoint Lib "user32" (ByVal X As Long, ByVal Y As Long) As LongPtr

Private Type POINTAPI
    X                   As Long
    Y                   As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_TITLE                 As String = "VeryBasic"
Private Const STR_NOT_RUNNING           As String = "The program is not running, F5 starts it"
Private Const STR_LOST                  As String = "The process of the program is gone. It was last seen here"
Private Const LNG_GUTTER                As Long = 64
Private Const LNG_BAR                   As Long = 24
Private Const LNG_NOTICE                As Long = 48
Private Const LNG_LABEL                 As Long = 16
Private Const LNG_MAX_IMMEDIATE         As Long = 30000
Private Const LNG_TIP_TICKS             As Long = 8
Private Const CLR_CURRENT               As Long = &H80FFFF
Private Const CLR_CALLER                As Long = &HC0FFC0
Private Const CLR_BREAK                 As Long = &HC0C0FF
Private Const CLR_ERROR                 As Long = &HFF&

Private WithEvents m_oSession       As cDebugSession
Private m_oCode                     As cCodeEdit
Private m_uDiags                    As UcsDiagnostics
Private m_lFile                     As Long
Private m_lDepth                    As Long
Private m_lLine                     As Long
Private m_cUnsaved                  As Collection
Private m_cWatches                  As Collection
Private m_cToggles                  As Collection
Private m_bLoading                  As Boolean
Private m_bIsPending                As Boolean
Private m_bGoesOn                   As Boolean
Private m_bCloses                   As Boolean
Private m_sGutter                   As String
Private m_uCursor                   As POINTAPI
Private m_lCursorTicks              As Long

'=========================================================================
' Methods
'=========================================================================

Friend Sub frStart(sFile As String, sText As String)
    Set m_cUnsaved = New Collection
    Set m_cWatches = New Collection
    Set m_cToggles = New Collection
    m_lFile = 1
    Set m_oSession = New cDebugSession
    m_oSession.PausesByKey = False
    m_oSession.StartSession sFile, sText
    pvFillFiles
    pvShowFile 1
    tmrLook.Enabled = True
    pvShowStop
    m_oCode.SetFocus
End Sub

'--- running

Private Sub pvContinue(ByVal eMode As UcsRunModeEnum, Optional ByVal UntilLine As Long)
    If m_oSession.State = ucsSesRunning Then
        Exit Sub
    End If
    pvCommitEdit
    If m_oSession.State <> ucsSesStopped Then
        '--- as in VB6, a step starts the program and stops at once
        pvRestart
        If eMode <> ucsRunFree Or m_oSession.State <> ucsSesStopped Then
            Exit Sub
        End If
    End If
    If UntilLine <> 0 And Not m_oSession.HasStatement(UntilLine, File:=m_lFile) Then
        txtStatus.Text = "No statement on this line"
        Exit Sub
    End If
    pvShowRunning
    Do
        m_bGoesOn = False
        m_oSession.ContinueProgram eMode, UntilLine:=UntilLine, UntilFile:=m_lFile
        pvDoPending
    Loop While m_bGoesOn
    pvShowStop
End Sub

'--- changes that were made while the program ran. It goes on if it has stopped only for them
Private Sub pvDoPending()
    Dim vElem           As Variant

    If Not m_bIsPending Then
        Exit Sub
    End If
    m_bIsPending = False
    If m_oSession.State = ucsSesStopped Then
        m_bGoesOn = (m_oSession.Reason = ucsStpPause)
        pvCommitEdit
        For Each vElem In m_cToggles
            m_oSession.ToggleBreakpoint CLng(vElem), File:=m_lFile
        Next
        pvColorLines
        m_bGoesOn = m_bGoesOn And m_oSession.State = ucsSesStopped
    End If
    Set m_cToggles = New Collection
End Sub

Private Sub pvRestart()
    Dim oOld            As cDebugSession

    pvCommitEdit
    Set oOld = m_oSession
    pvShowRunning
    Set m_oSession = New cDebugSession
    m_oSession.PausesByKey = False
    m_oSession.StartAgain oOld, oOld.SourceText()
    pvFillFiles
    If m_lFile > m_oSession.FileCount Then
        pvShowFile 1
    End If
    pvShowStop
End Sub

Private Sub pvShowRunning()
    m_lDepth = 0
    picNotice.Visible = False
    pvArrange
    pvColorLines
    pvShowTitle "running"
    txtStatus.Text = "Running"
End Sub

'--- everything about the place where the program is now
Private Sub pvShowStop()
    Dim vElem           As Variant
    Dim sText           As String
    Dim lIdx            As Long

    pvFlushPrinted
    m_lDepth = 0
    m_oSession.frGetDiagnostics m_uDiags
    For Each vElem In m_oSession.GetNotes()
        sText = sText & vElem & vbCrLf
    Next
    Select Case m_oSession.State
    Case ucsSesStopped
        For lIdx = 1 To m_oSession.ChangeCount
            sText = sText & m_oSession.GetChangeText(lIdx) & vbCrLf
        Next
        If m_oSession.Reason = ucsStpError Then
            sText = sText & "Error " & m_oSession.ErrorNumber & ": " & m_oSession.ErrorText & vbCrLf & "Correct it and go on to run this line again"
        ElseIf m_oSession.Reason = ucsStpBroken Then
            sText = sText & "This procedure has errors, correct them to continue"
        End If
        pvShowTitle "stopped"
    Case ucsSesLost
        sText = STR_LOST
        If m_oSession.FrameCount = 0 Then
            sText = "Cannot start the program"
        End If
        pvShowTitle "gone"
    Case Else
        If m_oSession.State = ucsSesEnded Then
            pvPrintText "The program has ended with exit code " & m_oSession.ExitCode & vbCrLf
        End If
        pvShowTitle "ended"
    End Select
    pvShowNotice sText
    pvShowPlace
    pvShowLists
    pvShowStatus
End Sub

Private Sub pvShowNotice(sText As String)
    Dim bError          As Boolean

    bError = (m_oSession.State = ucsSesStopped And m_oSession.Reason = ucsStpError)
    txtNotice.Text = sText
    cmdHandler.Caption = IIf(m_oSession.HasErrorHandler, "Go to Handler", "End Program")
    cmdHandler.Visible = bError
    cmdIgnore.Visible = bError And m_oSession.HasErrorHandler
    picNotice.Visible = (LenB(sText) <> 0)
    pvArrange
End Sub

Private Sub pvShowTitle(sState As String)
    Dim sName           As String

    sName = m_oSession.FileName(1)
    Caption = Mid$(sName, InStrRev(sName, "\") + 1) & " - " & STR_TITLE & " [" & sState & "]"
End Sub

'--- the line of the selected call
Private Sub pvShowPlace()
    Dim lLine           As Long

    If m_oSession.FrameCount > m_lDepth Then
        If m_oSession.FrameFile(m_lDepth) <> m_lFile Then
            pvShowFile m_oSession.FrameFile(m_lDepth)
        End If
        lLine = m_oSession.FrameLine(m_lDepth)
        If lLine > 0 Then
            m_oCode.Line = lLine
            m_lLine = lLine
        End If
    End If
    pvColorLines
End Sub

Private Sub pvFlushPrinted()
    Dim sText           As String

    sText = m_oSession.PrintedText
    If LenB(sText) <> 0 Then
        pvPrintText sText
    End If
End Sub

'--- source text

Private Sub pvFillFiles()
    Dim lIdx            As Long

    m_bLoading = True
    cboFile.Clear
    For lIdx = 1 To m_oSession.FileCount
        cboFile.AddItem m_oSession.FileName(lIdx) & IIf(pvIsUnsaved(lIdx), " *", vbNullString)
    Next
    If m_lFile <= cboFile.ListCount Then
        cboFile.ListIndex = m_lFile - 1
    End If
    m_bLoading = False
End Sub

Private Sub pvShowFile(ByVal lFile As Long)
    m_lFile = lFile
    m_oCode.Text = m_oSession.SourceText(File:=lFile)
    m_oCode.IsReadOnly = IsLibraryFile(m_oSession.FileName(lFile))
    m_lLine = 1
    m_bLoading = True
    cboFile.ListIndex = lFile - 1
    m_bLoading = False
    pvColorLines
End Sub

'--- brings what was typed into the program
Private Sub pvCommitEdit()
    Dim lFiles          As Long

    If Not m_oCode.IsModified Then
        Exit Sub
    ElseIf m_oSession.State = ucsSesRunning Then
        m_bIsPending = True
        m_oSession.PauseProgram
        Exit Sub
    End If
    m_oCode.IsModified = False
    lFiles = m_oSession.FileCount
    pvSetUnsaved m_lFile, True
    m_oSession.ApplyText m_oCode.Text, File:=m_lFile
    m_oSession.frGetDiagnostics m_uDiags
    If m_bGoesOn Then
        '--- it does not stay here
        pvColorLines
    ElseIf m_oSession.State = ucsSesLost Then
        pvShowStop
    Else
        pvShowEdit
    End If
    If m_oSession.FileCount <> lFiles Then
        pvFillFiles
    End If
End Sub

Private Sub pvShowEdit()
    Dim vElem           As Variant
    Dim sText           As String

    m_lDepth = 0
    For Each vElem In m_oSession.GetNotes()
        sText = sText & vElem & vbCrLf
    Next
    If LenB(sText) <> 0 Then
        pvShowNotice sText
    End If
    pvColorLines
    pvShowLists
    pvShowStatus
End Sub

Private Function pvIsUnsaved(ByVal lFile As Long) As Boolean
    Dim vElem           As Variant

    For Each vElem In m_cUnsaved
        If StrComp(vElem, m_oSession.FileName(lFile), vbTextCompare) = 0 Then
            pvIsUnsaved = True
        End If
    Next
End Function

Private Sub pvSetUnsaved(ByVal lFile As Long, ByVal bUnsaved As Boolean)
    If pvIsUnsaved(lFile) <> bUnsaved Then
        If bUnsaved Then
            m_cUnsaved.Add m_oSession.FileName(lFile), LCase$(m_oSession.FileName(lFile))
        Else
            m_cUnsaved.Remove LCase$(m_oSession.FileName(lFile))
        End If
        pvFillFiles
    End If
End Sub

Private Function pvSaveFile(ByVal lFile As Long) As Boolean
    pvSaveFile = WriteSourceFile(m_oSession.FileName(lFile), m_oSession.SourceText(File:=lFile))
    If pvSaveFile Then
        pvSetUnsaved lFile, False
        txtStatus.Text = "Saved"
    Else
        MsgBox "Cannot write " & m_oSession.FileName(lFile), vbExclamation, STR_TITLE
    End If
End Function

'--- marks the current line, breakpoints and errors
Private Sub pvColorLines()
    Dim lIdx            As Long
    Dim lLine           As Long
    Dim lFile           As Long
    Dim sCondition      As String
    Dim lHits           As Long
    Dim sLog            As String

    m_oCode.BeginColors
    m_oCode.ColorLine 0, -1, -1
    For lIdx = 1 To m_oSession.frGetBreakCount()
        m_oSession.frGetBreak lIdx, lLine, lFile, sCondition, lHits, sLog
        If lFile = m_lFile Then
            m_oCode.ColorLine lLine, -1, CLR_BREAK
        End If
    Next
    For lIdx = 1 To m_uDiags.Count
        If m_uDiags.Items(lIdx).File = m_lFile Then
            m_oCode.ColorLine m_uDiags.Items(lIdx).Line, CLR_ERROR, -1
        End If
    Next
    lLine = pvGetMarkedLine()
    If lLine > 0 Then
        m_oCode.ColorLine lLine, -1, IIf(m_lDepth = 0, CLR_CURRENT, CLR_CALLER)
    End If
    m_oCode.EndColors
    m_sGutter = vbNullString
    pvDrawGutter
End Sub

'--- the line of the selected call if it is in this file
Private Function pvGetMarkedLine() As Long
    If m_oSession.State <> ucsSesRunning And m_oSession.FrameCount > m_lDepth Then
        If m_oSession.FrameFile(m_lDepth) = m_lFile Then
            pvGetMarkedLine = m_oSession.FrameLine(m_lDepth)
        End If
    End If
End Function

'--- line numbers, breakpoints and the arrow. Its window text has the same for a screen reader
Private Sub pvDrawGutter()
    Dim lLine           As Long
    Dim lTop            As Long
    Dim sKey            As String
    Dim lMarked         As Long
    Dim lHeight         As Long
    Dim sText           As String

    lLine = m_oCode.FirstVisibleLine
    sKey = lLine & "," & m_oCode.GetLineTop(lLine) & "," & m_oCode.LineCount & "," & picGutter.ScaleHeight
    If sKey = m_sGutter Then
        Exit Sub
    End If
    m_sGutter = sKey
    lMarked = pvGetMarkedLine()
    picGutter.Cls
    lHeight = picGutter.TextHeight("0")
    Do While lLine <= m_oCode.LineCount
        lTop = m_oCode.GetLineTop(lLine)
        If lTop > picGutter.ScaleHeight Then
            Exit Do
        End If
        If m_oSession.HasBreakpoint(lLine, File:=m_lFile) Then
            picGutter.FillStyle = vbFSSolid
            picGutter.FillColor = IIf(LenB(m_oSession.GetBreakpointRules(lLine, File:=m_lFile)) = 0, vbRed, &H80FF&)
            picGutter.Circle (8, lTop + lHeight \ 2), 5, vbRed
            sText = sText & " breakpoint " & lLine
        End If
        If lLine = lMarked Then
            picGutter.CurrentX = 15
            picGutter.CurrentY = lTop
            picGutter.Print ">"
            sText = sText & " current " & lLine
        End If
        picGutter.CurrentX = picGutter.ScaleWidth - 4 - picGutter.TextWidth(CStr(lLine))
        picGutter.CurrentY = lTop
        picGutter.Print CStr(lLine)
        lLine = lLine + 1
    Loop
    sText = LTrim$(sText)
    Call SetWindowText(picGutter.hWnd, StrPtr(sText))
End Sub

Private Sub pvToggleBreakpoint(ByVal lLine As Long)
    pvCommitEdit
    If m_oSession.State = ucsSesRunning Then
        m_cToggles.Add lLine
        m_bIsPending = True
        m_oSession.PauseProgram
    ElseIf m_oSession.ToggleBreakpoint(lLine, File:=m_lFile) Then
        pvColorLines
    Else
        txtStatus.Text = "No statement on this line"
    End If
End Sub

'--- lists

Private Sub pvShowLists()
    Dim lIdx            As Long
    Dim cItems          As Collection

    If m_oSession.State = ucsSesRunning Then
        Exit Sub
    End If
    Set cItems = New Collection
    For lIdx = 0 To m_oSession.FrameCount - 1
        cItems.Add m_oSession.FrameName(lIdx) & ", line " & m_oSession.FrameLine(lIdx)
    Next
    If m_oSession.FrameTotal > m_oSession.FrameCount Then
        cItems.Add "and " & m_oSession.FrameTotal - m_oSession.FrameCount & " more"
    End If
    pvFillList lstStack, cItems
    If lstStack.ListCount > m_lDepth Then
        m_bLoading = True
        lstStack.ListIndex = m_lDepth
        m_bLoading = False
    End If
    If m_oSession.State = ucsSesStopped Then
        pvFillList lstLocals, m_oSession.GetLocals(m_lDepth)
        pvFillList lstGlobals, m_oSession.GetGlobals()
    ElseIf m_oSession.State <> ucsSesLost Then
        '--- the last values stay visible when the process is gone
        lstLocals.Clear
        lstGlobals.Clear
    End If
    pvShowWatches
End Sub

'--- keeps the place in the list
Private Sub pvFillList(oList As ListBox, cItems As Collection)
    Dim lTop            As Long
    Dim lSelected       As Long
    Dim vElem           As Variant

    lTop = oList.TopIndex
    lSelected = oList.ListIndex
    m_bLoading = True
    oList.Clear
    For Each vElem In cItems
        oList.AddItem vElem
    Next
    If lSelected < oList.ListCount Then
        oList.ListIndex = lSelected
    End If
    If lTop >= 0 And lTop < oList.ListCount Then
        oList.TopIndex = lTop
    End If
    m_bLoading = False
End Sub

Private Sub pvShowWatches()
    Dim cItems          As Collection
    Dim vElem           As Variant
    Dim sText           As String
    Dim sResult         As String

    If m_oSession.State = ucsSesLost Then
        Exit Sub
    End If
    Set cItems = New Collection
    For Each vElem In m_cWatches
        sText = vElem
        sResult = "?"
        If m_oSession.State = ucsSesStopped Then
            If Not m_oSession.Evaluate(m_lDepth, sText, sResult) Then
                sResult = "<" & sResult & ">"
            End If
        End If
        cItems.Add IIf(pvFindWatch(sText) <> 0, "[stop] ", vbNullString) & sText & " = " & sResult
    Next
    pvFillList lstWatches, cItems
End Sub

'--- the number of the data breakpoint for it, or 0
Private Function pvFindWatch(sText As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_oSession.WatchCount
        If m_oSession.GetWatchText(lIdx) = sText Then
            pvFindWatch = lIdx
        End If
    Next
End Function

Private Sub pvAddWatch(sText As String)
    If LenB(sText) <> 0 Then
        m_cWatches.Add sText
        pvShowWatches
        lstWatches.ListIndex = lstWatches.ListCount - 1
    End If
End Sub

Private Sub pvShowStatus()
    Dim lIdx            As Long

    For lIdx = 1 To m_uDiags.Count
        If m_uDiags.Items(lIdx).File = m_lFile And m_uDiags.Items(lIdx).Line = m_oCode.Line Then
            txtStatus.Text = "Error " & m_uDiags.Items(lIdx).Number & ": " & m_uDiags.Items(lIdx).Text
            Exit Sub
        End If
    Next
    If m_uDiags.Count > 0 Then
        With m_uDiags.Items(1)
            txtStatus.Text = m_uDiags.Count & IIf(m_uDiags.Count = 1, " error", " errors") & ", the first one in " & m_oSession.FileName(.File) & ", line " & .Line & ": " & .Text
        End With
        Exit Sub
    End If
    Select Case m_oSession.State
    Case ucsSesStopped
        Select Case m_oSession.Reason
        Case ucsStpBreakpoint
            txtStatus.Text = "Breakpoint"
        Case ucsStpPause
            txtStatus.Text = "Paused"
        Case ucsStpError
            txtStatus.Text = "Run-time error " & m_oSession.ErrorNumber
        Case ucsStpData
            txtStatus.Text = "A watched variable has changed"
        Case Else
            txtStatus.Text = "Stopped"
        End Select
    Case ucsSesEnded
        txtStatus.Text = "The program has ended with exit code " & m_oSession.ExitCode
    Case ucsSesLost
        txtStatus.Text = "The process of the program is gone"
    Case ucsSesNone
        txtStatus.Text = STR_NOT_RUNNING
    End Select
End Sub

'--- Immediate window

Private Sub pvPrintText(sText As String)
    With txtImmediate
        If Len(.Text) + Len(sText) > LNG_MAX_IMMEDIATE Then
            .Text = Right$(.Text, LNG_MAX_IMMEDIATE \ 2)
        End If
        .SelStart = Len(.Text)
        .SelText = Right$(sText, LNG_MAX_IMMEDIATE)
    End With
End Sub

'--- runs the line with the caret, as the Immediate window of VB6 does
Private Sub pvRunImmediate()
    Dim lStart          As Long
    Dim lEnd            As Long
    Dim sLine           As String
    Dim sResult         As String
    Dim bStatement      As Boolean

    With txtImmediate
        lEnd = InStr(.SelStart + 1, .Text & vbCr, vbCr)
        If .SelStart > 0 Then
            lStart = InStrRev(.Text, vbLf, .SelStart)
        End If
        sLine = Trim$(Mid$(.Text, lStart + 1, lEnd - lStart - 1))
        .SelStart = lEnd - 1
        If lEnd <= Len(.Text) Then
            '--- a line above is repeated below
            .SelStart = Len(.Text)
            If Right$(.Text, 2) <> vbCrLf Then
                .SelText = vbCrLf
            End If
        Else
            .SelText = vbCrLf
        End If
    End With
    If LenB(sLine) = 0 Then
        Exit Sub
    ElseIf m_oSession.State <> ucsSesStopped Then
        pvPrintText IIf(m_oSession.State = ucsSesRunning, "The program is running", STR_NOT_RUNNING) & vbCrLf
        Exit Sub
    End If
    pvCommitEdit
    bStatement = (Left$(sLine, 1) <> "?")
    If Not bStatement Then
        sLine = Mid$(sLine, 2)
    End If
    pvShowTitle "running"
    If m_oSession.Evaluate(m_lDepth, sLine, sResult, IsStatement:=bStatement) Then
        pvFlushPrinted
        If Not bStatement And m_oSession.State = ucsSesStopped Then
            pvPrintText sResult & vbCrLf
        End If
    Else
        pvFlushPrinted
        pvPrintText "Error: " & sResult & vbCrLf
    End If
    If m_oSession.State <> ucsSesStopped Then
        pvShowStop
    Else
        pvShowTitle "stopped"
        pvShowLists
    End If
End Sub

'--- puts "name = value" of a list in the Immediate window, ready to be changed
Private Sub pvEditValue(oList As ListBox)
    Dim sText           As String
    Dim lName           As Long
    Dim lValue          As Long

    If oList.ListIndex < 0 Then
        Exit Sub
    End If
    sText = oList.List(oList.ListIndex)
    lName = InStr(sText, " As ")
    lValue = InStr(sText, " = ")
    If lName = 0 Or lValue = 0 Then
        Exit Sub
    End If
    With txtImmediate
        .SelStart = Len(.Text)
        If LenB(.Text) <> 0 And Right$(.Text, 2) <> vbCrLf Then
            .SelText = vbCrLf
        End If
        .SelText = Left$(sText, lName - 1) & " = " & Mid$(sText, lValue + 3)
        .SelStart = Len(.Text) - Len(sText) + lValue + 2
        .SelLength = Len(.Text)
        .SetFocus
    End With
End Sub

'--- the value of the variable under the mouse

Private Sub pvTrackTip()
    Dim uPoint          As POINTAPI
    Dim sName           As String

    Call GetCursorPos(uPoint)
    If uPoint.X <> m_uCursor.X Or uPoint.Y <> m_uCursor.Y Then
        m_uCursor = uPoint
        m_lCursorTicks = 0
        If picTip.Visible Then
            picTip.Visible = False
        End If
        Exit Sub
    End If
    m_lCursorTicks = m_lCursorTicks + 1
    If m_lCursorTicks <> LNG_TIP_TICKS Or m_oSession.State <> ucsSesStopped Then
        Exit Sub
    End If
    If WindowFromPoint(uPoint.X, uPoint.Y) = m_oCode.hWnd Then
        Call ScreenToClient(m_oCode.hWnd, uPoint)
        sName = m_oCode.GetNameAt(uPoint.X, uPoint.Y)
        If pvIsVariable(sName) Then
            pvShowTip sName, uPoint.X, uPoint.Y + 20
        End If
    End If
End Sub

Private Sub pvShowTip(sName As String, ByVal lLeft As Long, ByVal lTop As Long)
    Dim sResult         As String

    If Not m_oSession.Evaluate(m_lDepth, sName, sResult) Then
        sResult = "<" & sResult & ">"
    End If
    sResult = " " & sName & " = " & Left$(sResult, 200) & " "
    picTip.Move picCode.Left + LNG_GUTTER + lLeft, picCode.Top + lTop, picTip.TextWidth(sResult) + 4, picTip.TextHeight(sResult) + 4
    picTip.Cls
    picTip.Print sResult
    Call SetWindowText(picTip.hWnd, StrPtr(sResult))
    picTip.ZOrder vbBringToFront
    picTip.Visible = True
End Sub

'--- a function is not called only because the mouse is over it
Private Function pvIsVariable(sName As String) As Boolean
    Dim lIdx            As Long
    Dim sFirst          As String

    If LenB(sName) = 0 Then
        Exit Function
    End If
    sFirst = LCase$(Split(sName, ".")(0)) & " as "
    For lIdx = 0 To lstLocals.ListCount - 1
        If LCase$(Left$(lstLocals.List(lIdx), Len(sFirst))) = sFirst Then
            pvIsVariable = True
        End If
    Next
    For lIdx = 0 To lstGlobals.ListCount - 1
        If LCase$(Left$(lstGlobals.List(lIdx), Len(sFirst))) = sFirst Then
            pvIsVariable = True
        End If
    Next
End Function

'--- layout

Private Sub pvArrange()
    Dim lWidth          As Long
    Dim lBottom         As Long
    Dim lTop            As Long
    Dim lSide           As Long

    If WindowState = vbMinimized Or ScaleHeight < 200 Or ScaleWidth < 300 Then
        Exit Sub
    End If
    lSide = ScaleWidth * 0.36
    lWidth = ScaleWidth - lSide - 4
    lBottom = ScaleHeight * 0.76
    cboFile.Move 0, 0, lWidth
    lTop = LNG_BAR
    If picNotice.Visible Then
        picNotice.Move 0, lTop, lWidth, LNG_NOTICE
        cmdIgnore.Left = lWidth - cmdIgnore.Width - 8
        cmdHandler.Left = cmdIgnore.Left - cmdHandler.Width - 8
        txtNotice.Width = IIf(cmdHandler.Visible, cmdHandler.Left, lWidth) - 16
        lTop = lTop + LNG_NOTICE
    End If
    picCode.Move 0, lTop, lWidth, lBottom - lTop
    picGutter.Move 0, 0, LNG_GUTTER, picCode.ScaleHeight
    m_oCode.MoveEdit LNG_GUTTER, 0, picCode.ScaleWidth - LNG_GUTTER, picCode.ScaleHeight
    txtStatus.Move 0, ScaleHeight - 20, ScaleWidth, 20
    txtImmediate.Move 0, lBottom + 4, lWidth, ScaleHeight - lBottom - 28
    pvArrangeList labStack, lstStack, 0, lSide
    pvArrangeList labLocals, lstLocals, 1, lSide
    pvArrangeList labGlobals, lstGlobals, 2, lSide
    pvArrangeList labWatches, lstWatches, 3, lSide
End Sub

Private Sub pvArrangeList(oLabel As Label, oList As ListBox, ByVal lIndex As Long, ByVal lWidth As Long)
    Dim lHeight         As Long

    lHeight = (ScaleHeight - 24) \ 4
    oLabel.Move ScaleWidth - lWidth, lIndex * lHeight + 2, lWidth, LNG_LABEL
    oList.Move ScaleWidth - lWidth, lIndex * lHeight + LNG_LABEL + 2, lWidth, lHeight - LNG_LABEL - 4
End Sub

'=========================================================================
' Control events
'=========================================================================

'--- windows and menus work while the program runs
Private Sub m_oSession_Waiting()
    pvFlushPrinted
    DoEvents
End Sub

Private Sub tmrLook_Timer()
    Dim lLine           As Long

    If m_oSession.State <> ucsSesRunning Then
        If m_bCloses Then
            Unload Me
            Exit Sub
        ElseIf m_bIsPending Then
            pvDoPending
            m_bGoesOn = False
        End If
    End If
    lLine = m_oCode.Line
    If m_oCode.IsModified And lLine <> m_lLine And Not m_bIsPending Then
        '--- as in VB6, an edit counts when the caret leaves the line
        m_lLine = lLine
        pvCommitEdit
    ElseIf lLine <> m_lLine Then
        m_lLine = lLine
        If m_oSession.State <> ucsSesRunning Then
            pvShowStatus
        End If
    End If
    pvDrawGutter
    pvTrackTip
End Sub

Private Sub mnuContinue_Click()
    pvContinue ucsRunFree
End Sub

Private Sub mnuStepInto_Click()
    pvContinue ucsRunInto
End Sub

Private Sub mnuStepOver_Click()
    pvContinue ucsRunOver
End Sub

Private Sub mnuStepOut_Click()
    pvContinue ucsRunOut
End Sub

Private Sub mnuRunToCursor_Click()
    pvContinue ucsRunFree, UntilLine:=m_oCode.Line
End Sub

Private Sub mnuPause_Click()
    If m_oSession.State = ucsSesRunning Then
        m_oSession.PauseProgram
    End If
End Sub

Private Sub mnuSetNext_Click()
    pvCommitEdit
    If m_oSession.State <> ucsSesStopped Then
        txtStatus.Text = STR_NOT_RUNNING
    ElseIf m_oSession.SetNextLine(m_oCode.Line) Then
        pvShowStop
    Else
        txtStatus.Text = "No statement of the current procedure on this line"
    End If
End Sub

Private Sub mnuRestart_Click()
    If m_oSession.State <> ucsSesRunning Then
        pvRestart
    End If
End Sub

Private Sub mnuEnd_Click()
    If m_oSession.State = ucsSesRunning Then
        m_oSession.EndProgram
    ElseIf m_oSession.State = ucsSesStopped Then
        m_oSession.EndProgram
        pvShowStop
    End If
End Sub

Private Sub mnuBreakpoint_Click()
    pvToggleBreakpoint m_oCode.Line
End Sub

Private Sub mnuRules_Click()
    pvCommitEdit
    If m_oSession.State <> ucsSesRunning Then
        frmBreakpoint.frEdit m_oSession, m_oCode.Line, m_lFile, Me
        pvColorLines
    End If
End Sub

Private Sub mnuAddWatch_Click()
    If m_oSession.State <> ucsSesRunning Then
        pvAddWatch Trim$(InputBox("Expression:", "Add Watch", m_oCode.GetSelectedName()))
    End If
End Sub

Private Sub mnuStopOnChange_Click()
    Dim sText           As String
    Dim sResult         As String
    Dim lWatch          As Long

    If lstWatches.ListIndex < 0 Or m_oSession.State <> ucsSesStopped Then
        txtStatus.Text = "Select a watch while the program is stopped"
        Exit Sub
    End If
    sText = m_cWatches.Item(lstWatches.ListIndex + 1)
    lWatch = pvFindWatch(sText)
    If lWatch <> 0 Then
        m_oSession.RemoveWatch lWatch
    ElseIf Not m_oSession.AddWatch(m_lDepth, sText, sResult) Then
        txtStatus.Text = sResult
        Exit Sub
    End If
    pvShowWatches
End Sub

Private Sub mnuRemoveWatch_Click()
    Dim lWatch          As Long

    If lstWatches.ListIndex >= 0 And m_oSession.State <> ucsSesRunning Then
        lWatch = pvFindWatch(m_cWatches.Item(lstWatches.ListIndex + 1))
        If lWatch <> 0 Then
            m_oSession.RemoveWatch lWatch
        End If
        m_cWatches.Remove lstWatches.ListIndex + 1
        pvShowWatches
    End If
End Sub

Private Sub mnuShowValue_Click()
    Dim sName           As String

    sName = m_oCode.GetSelectedName()
    If m_oSession.State <> ucsSesStopped Then
        txtStatus.Text = STR_NOT_RUNNING
    ElseIf LenB(sName) <> 0 Then
        pvShowTip sName, 0, m_oCode.GetLineTop(m_oCode.Line) + 20
    End If
End Sub

Private Sub mnuStopAtHandled_Click()
    If m_oSession.State <> ucsSesRunning Then
        mnuStopAtHandled.Checked = Not mnuStopAtHandled.Checked
        m_oSession.IgnoreAllErrors Not mnuStopAtHandled.Checked
    End If
End Sub

Private Sub mnuIgnored_Click()
    Dim vElem           As Variant
    Dim sText           As String

    If m_oSession.State = ucsSesRunning Then
        Exit Sub
    End If
    For Each vElem In m_oSession.GetIgnoredErrors()
        sText = sText & "  " & vElem & vbCrLf
    Next
    sText = InputBox("The program does not stop at these errors when it handles them:" & vbCrLf & sText & vbCrLf & "Number to add or remove:", "Ignored Errors")
    If LenB(sText) <> 0 And Len(sText) < 10 And Not sText Like "*[!0-9]*" Then
        m_oSession.ToggleIgnoredError CLng(sText)
    End If
End Sub

Private Sub mnuSave_Click()
    pvCommitEdit
    If m_oSession.State = ucsSesRunning Then
        txtStatus.Text = "Pause the program first"
    ElseIf IsLibraryFile(m_oSession.FileName(m_lFile)) Then
        txtStatus.Text = "The standard library is part of veb and cannot be written"
    Else
        pvSaveFile m_lFile
    End If
End Sub

Private Sub mnuReload_Click()
    Dim sText           As String

    If m_oSession.State = ucsSesRunning Then
        txtStatus.Text = "Pause the program first"
    ElseIf ReadSourceFile(m_oSession.FileName(m_lFile), sText) Then
        m_oCode.Text = sText
        m_oCode.IsModified = True
        pvCommitEdit
        pvSetUnsaved m_lFile, False
    Else
        txtStatus.Text = "Cannot read the file"
    End If
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub cmdHandler_Click()
    If m_oSession.State = ucsSesStopped Then
        pvCommitEdit
        pvShowRunning
        m_oSession.HandleError
        pvShowStop
    End If
End Sub

Private Sub cmdIgnore_Click()
    If m_oSession.State = ucsSesStopped Then
        m_oSession.ToggleIgnoredError m_oSession.ErrorNumber
        pvContinue ucsRunFree
    End If
End Sub

Private Sub cboFile_Click()
    If Not m_bLoading Then
        If m_oSession.State = ucsSesRunning Then
            pvFillFiles
        Else
            pvCommitEdit
            pvShowFile cboFile.ListIndex + 1
        End If
    End If
End Sub

Private Sub lstStack_Click()
    If Not m_bLoading And m_oSession.State = ucsSesStopped And lstStack.ListIndex < m_oSession.FrameCount Then
        m_lDepth = lstStack.ListIndex
        pvCommitEdit
        m_lDepth = lstStack.ListIndex
        pvShowPlace
        pvShowLists
    End If
End Sub

Private Sub lstLocals_DblClick()
    pvEditValue lstLocals
End Sub

Private Sub lstGlobals_DblClick()
    pvEditValue lstGlobals
End Sub

Private Sub lstWatches_DblClick()
    mnuStopOnChange_Click
End Sub

Private Sub lstWatches_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDelete Then
        mnuRemoveWatch_Click
    End If
End Sub

Private Sub txtImmediate_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        pvRunImmediate
    End If
End Sub

Private Sub picGutter_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim lLine           As Long

    lLine = m_oCode.FirstVisibleLine
    Do While lLine < m_oCode.LineCount
        If m_oCode.GetLineTop(lLine + 1) > Y Then
            Exit Do
        End If
        lLine = lLine + 1
    Loop
    m_oCode.Line = lLine
    pvToggleBreakpoint lLine
End Sub

Private Sub picCode_GotFocus()
    m_oCode.SetFocus
End Sub

'=========================================================================
' Base class events
'=========================================================================

Private Sub Form_Load()
    Set m_oCode = New cCodeEdit
    m_oCode.CreateEdit picCode.hWnd
End Sub

Private Sub Form_Resize()
    pvArrange
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Dim lIdx            As Long

    If m_oSession.State = ucsSesRunning Then
        '--- the call that waits for the program has to return first
        Cancel = True
        m_bCloses = True
        m_oSession.EndProgram
        Exit Sub
    End If
    If m_oCode.IsModified Then
        pvCommitEdit
    End If
    For lIdx = 1 To m_oSession.FileCount
        If pvIsUnsaved(lIdx) Then
            Select Case MsgBox("Save the changes in " & m_oSession.FileName(lIdx) & "?", vbQuestion Or vbYesNoCancel, STR_TITLE)
            Case vbYes
                Cancel = Not pvSaveFile(lIdx)
            Case vbCancel
                Cancel = True
            End Select
            If Cancel Then
                m_bCloses = False
                Exit Sub
            End If
        End If
    Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tmrLook.Enabled = False
    If Not m_oSession Is Nothing Then
        m_oSession.EndSession
        Set m_oSession = Nothing
    End If
    m_oCode.DestroyEdit
    Set m_oCode = Nothing
End Sub
