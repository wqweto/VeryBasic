Attribute VB_Name = "mdDebugger"
'=========================================================================
'
' VeryBasic
'
' Console debugger
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_HELP                  As String = "c [ms]         Continue, at most for this time. A key pauses the program" & vbCrLf & _
                                                    "s, n, o        Step into, over, out" & vbCrLf & _
                                                    "u <line>       Run until the line" & vbCrLf & _
                                                    "g <line>       Set the next statement, without running" & vbCrLf & _
                                                    "b [line]       Set or remove a breakpoint, list all" & vbCrLf & _
                                                    "k              Call stack" & vbCrLf & _
                                                    "f <number>     Select a call of the stack for l, ? and !" & vbCrLf & _
                                                    "l, v           Local variables, module variables" & vbCrLf & _
                                                    "? <expression> Print a value" & vbCrLf & _
                                                    "! <statement>  Run a statement, such as x = 5" & vbCrLf & _
                                                    "p [from] [to]  Show the source text" & vbCrLf & _
                                                    "e <line> text  Change a line" & vbCrLf & _
                                                    "i <line> text  Insert a line before this one" & vbCrLf & _
                                                    "d <line> [to]  Delete lines" & vbCrLf & _
                                                    "hold, apply    Collect several edits and apply them together" & vbCrLf & _
                                                    "reload, save   Read the source file again, write it" & vbCrLf & _
                                                    "r              Start the program again, with the text as it is now" & vbCrLf & _
                                                    "q              End the program and the debugger" & vbCrLf

Private m_oSession                  As cDebugSession
Private m_sFile                     As String
Private m_aLines()                  As String
Private m_bInline                   As Boolean
Private m_bHold                     As Boolean
Private m_lDepth                    As Long

'=========================================================================
' Functions
'=========================================================================

'--- bInline runs the program in the same console. Returns False if it could not be started
Public Function RunDebugger(sFile As String, ByVal bInline As Boolean, lExitCode As Long) As Boolean
    Dim sText           As String
    Dim bEcho           As Boolean
    Dim sLine           As String

    If Not ReadSourceFile(sFile, sText) Then
        WriteErrorOutput FormatError(sFile, 1, 1, ucsErrCannotRead, Replace(GetErrorText(ucsErrCannotRead), "%1", sFile)) & vbCrLf
        Exit Function
    End If
    m_sFile = sFile
    m_bInline = bInline
    m_bHold = False
    SplitLines sText, m_aLines
    If Not pvStartProgram() Then
        Set m_oSession = Nothing
        Exit Function
    End If
    bEcho = IsInputRedirected()
    Do
        WriteOutput "> "
        If Not ReadInputLine(sLine) Then
            Exit Do
        End If
        If bEcho Then
            WriteOutput sLine & vbCrLf
        End If
        If Trim$(sLine) = "q" Then
            Exit Do
        End If
        pvRunCommand sLine
    Loop
    lExitCode = m_oSession.ExitCode
    m_oSession.EndSession
    Set m_oSession = Nothing
    RunDebugger = True
End Function

Private Function pvStartProgram() As Boolean
    Set m_oSession = New cDebugSession
    pvStartProgram = m_oSession.StartSession(m_sFile, Join(m_aLines, vbCrLf), Inline:=m_bInline)
    pvPrintErrors
    If pvStartProgram Then
        pvPrintStop
    ElseIf m_oSession.State = ucsSesLost Then
        WriteErrorOutput "Cannot start the program" & vbCrLf
    End If
End Function

'--- breakpoints stay
Private Sub pvRestartProgram()
    Dim cBreaks         As Collection
    Dim lIdx            As Long
    Dim vElem           As Variant

    Set cBreaks = New Collection
    For lIdx = 1 To UBound(m_aLines)
        If m_oSession.HasBreakpoint(lIdx) Then
            cBreaks.Add lIdx
        End If
    Next
    m_oSession.EndSession
    pvStartProgram
    For Each vElem In cBreaks
        m_oSession.ToggleBreakpoint vElem, Force:=True
    Next
End Sub

Private Sub pvRunCommand(sLine As String)
    Dim sCommand        As String
    Dim lPos            As Long
    Dim sArgs           As String
    Dim lFirst          As Long

    sCommand = LTrim$(sLine)
    lPos = InStr(sCommand, " ")
    If Left$(sCommand, 1) = "?" Or Left$(sCommand, 1) = "!" Then
        sArgs = Mid$(sCommand, 2)
        sCommand = Left$(sCommand, 1)
    ElseIf lPos > 0 Then
        sArgs = Mid$(sCommand, lPos + 1)
        sCommand = Left$(sCommand, lPos - 1)
    End If
    If LenB(sCommand) = 0 Then
        Exit Sub
    End If
    sCommand = LCase$(sCommand)
    Select Case sCommand
    Case "h", "help"
        WriteOutput STR_HELP
    Case "p"
        lFirst = pvReadNumber(sArgs)
        pvPrintSource lFirst, pvReadNumber(sArgs)
    Case "e", "i", "d", "hold", "apply", "reload", "save"
        pvEditSource sCommand, sArgs
    Case "r"
        pvRestartProgram
    Case "b"
        pvToggleBreakpoint pvReadNumber(sArgs)
    Case "k"
        '--- the last known calls stay visible when the process is gone
        pvPrintStack
    Case "c", "s", "n", "o", "u", "g", "f", "l", "v", "?", "!"
        If m_oSession.State = ucsSesStopped Then
            pvRunLiveCommand sCommand, sArgs
        Else
            WriteOutput "The program is not running, r starts it" & vbCrLf
        End If
    Case Else
        WriteOutput "Unknown command, h shows all of them" & vbCrLf
    End Select
End Sub

'--- the commands that need a running program
Private Sub pvRunLiveCommand(sCommand As String, sArgs As String)
    Dim lNumber         As Long

    Select Case sCommand
    Case "c"
        m_oSession.ContinueProgram ucsRunFree, Timeout:=pvReadNumber(sArgs)
        pvPrintStop
    Case "s"
        m_oSession.ContinueProgram ucsRunInto
        pvPrintStop
    Case "n"
        m_oSession.ContinueProgram ucsRunOver
        pvPrintStop
    Case "o"
        m_oSession.ContinueProgram ucsRunOut
        pvPrintStop
    Case "u"
        lNumber = pvReadNumber(sArgs)
        If m_oSession.HasStatement(lNumber) Then
            m_oSession.ContinueProgram ucsRunFree, UntilLine:=lNumber
            pvPrintStop
        Else
            WriteOutput "No statement on this line" & vbCrLf
        End If
    Case "g"
        If m_oSession.SetNextLine(pvReadNumber(sArgs)) Then
            m_lDepth = 0
            pvPrintPlace
        Else
            WriteOutput "No statement of the current procedure on this line" & vbCrLf
        End If
    Case "f"
        lNumber = pvReadNumber(sArgs)
        If lNumber < m_oSession.FrameCount Then
            m_lDepth = lNumber
            pvPrintPlace
        Else
            WriteOutput "No such call" & vbCrLf
        End If
    Case "l"
        pvPrintList m_oSession.GetLocals(m_lDepth)
    Case "v"
        pvPrintList m_oSession.GetGlobals()
    Case "?", "!"
        pvEvaluate sArgs, sCommand = "!"
    End Select
End Sub

Private Sub pvEvaluate(sText As String, ByVal bStatement As Boolean)
    Dim sResult         As String

    If m_oSession.Evaluate(m_lDepth, sText, sResult, IsStatement:=bStatement) Then
        If Not bStatement Then
            WriteOutput sResult & vbCrLf
        End If
    Else
        WriteOutput "Error: " & sResult & vbCrLf
    End If
End Sub

'--- editing

Private Sub pvEditSource(sCommand As String, sArgs As String)
    Dim sText           As String

    Select Case sCommand
    Case "hold"
        m_bHold = True
    Case "apply"
        m_bHold = False
        pvApplyEdit
    Case "save"
        If Not WriteSourceFile(m_sFile, Join(m_aLines, vbCrLf)) Then
            WriteOutput "Cannot write the file" & vbCrLf
        End If
    Case "reload"
        If ReadSourceFile(m_sFile, sText) Then
            SplitLines sText, m_aLines
            pvApplyEdit
        Else
            WriteOutput "Cannot read the file" & vbCrLf
        End If
    Case Else
        If Not pvEditLine(sCommand, sArgs) Then
            WriteOutput "No such line" & vbCrLf
        ElseIf Not m_bHold Then
            pvApplyEdit
        End If
    End Select
End Sub

Private Function pvEditLine(sCommand As String, sArgs As String) As Boolean
    Dim lLine           As Long
    Dim lIdx            As Long

    lLine = pvReadNumber(sArgs)
    If lLine < 1 Or lLine > UBound(m_aLines) + Abs(sCommand = "i") Then
        Exit Function
    End If
    Select Case sCommand
    Case "e"
        m_aLines(lLine) = sArgs
    Case "i"
        ReDim Preserve m_aLines(1 To UBound(m_aLines) + 1) As String
        For lIdx = UBound(m_aLines) To lLine + 1 Step -1
            m_aLines(lIdx) = m_aLines(lIdx - 1)
        Next
        m_aLines(lLine) = sArgs
    Case "d"
        pvDeleteLines lLine, pvReadNumber(sArgs)
    End Select
    pvEditLine = True
End Function

Private Sub pvDeleteLines(ByVal lFirst As Long, ByVal lLast As Long)
    Dim lCount          As Long
    Dim lIdx            As Long

    If lLast < lFirst Then
        lLast = lFirst
    End If
    If lLast > UBound(m_aLines) Then
        lLast = UBound(m_aLines)
    End If
    lCount = lLast - lFirst + 1
    If lCount = UBound(m_aLines) Then
        ReDim m_aLines(1 To 1) As String
        Exit Sub
    End If
    For lIdx = lFirst To UBound(m_aLines) - lCount
        m_aLines(lIdx) = m_aLines(lIdx + lCount)
    Next
    ReDim Preserve m_aLines(1 To UBound(m_aLines) - lCount) As String
End Sub

Private Sub pvApplyEdit()
    Dim bRunning        As Boolean

    bRunning = (m_oSession.State = ucsSesStopped)
    m_oSession.ApplyText Join(m_aLines, vbCrLf)
    pvPrintErrors
    m_lDepth = 0
    If m_oSession.State = ucsSesStopped Then
        pvPrintPlace
    ElseIf bRunning Then
        pvPrintStop
    End If
End Sub

'--- printing

Private Sub pvPrintErrors()
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long

    m_oSession.frGetDiagnostics uDiags
    For lIdx = 1 To uDiags.Count
        With uDiags.Items(lIdx)
            WriteOutput FormatError(m_sFile, .Line, .Column, .Number, .Text) & vbCrLf
        End With
    Next
End Sub

Private Sub pvPrintStop()
    m_lDepth = 0
    Select Case m_oSession.State
    Case ucsSesEnded
        WriteOutput "The program has ended with exit code " & m_oSession.ExitCode & vbCrLf
        Exit Sub
    Case ucsSesLost
        WriteOutput "The process of the program is gone" & vbCrLf
        If m_oSession.FrameCount = 0 Then
            Exit Sub
        End If
        WriteOutput "It was last seen here:" & vbCrLf
    Case Else
        Select Case m_oSession.Reason
        Case ucsStpBreakpoint
            WriteOutput "Breakpoint" & vbCrLf
        Case ucsStpPause
            WriteOutput "Paused" & vbCrLf
        Case ucsStpError
            WriteOutput "Error " & m_oSession.ErrorNumber & ": " & GetErrorText(m_oSession.ErrorNumber) & vbCrLf
        Case ucsStpBroken
            WriteOutput "This procedure has errors, correct them to continue" & vbCrLf
        End Select
    End Select
    pvPrintPlace
End Sub

Private Sub pvPrintPlace()
    WriteOutput pvGetPlace(m_lDepth) & vbCrLf
End Sub

Private Function pvGetPlace(ByVal lDepth As Long) As String
    Dim lLine           As Long

    lLine = m_oSession.FrameLine(lDepth)
    If lLine = 0 Then
        pvGetPlace = m_oSession.FrameName(lDepth) & ", deleted line"
    Else
        pvGetPlace = m_oSession.FrameName(lDepth) & ", line " & lLine & ": " & Trim$(m_oSession.LineText(lLine))
    End If
End Function

Private Sub pvPrintStack()
    Dim lIdx            As Long

    If m_oSession.FrameCount = 0 Then
        WriteOutput "The program is not running, r starts it" & vbCrLf
    End If
    For lIdx = 0 To m_oSession.FrameCount - 1
        WriteOutput IIf(lIdx = m_lDepth, "* ", "  ") & lIdx & "  " & pvGetPlace(lIdx) & vbCrLf
    Next
    If m_oSession.FrameTotal > m_oSession.FrameCount Then
        WriteOutput "  and " & m_oSession.FrameTotal - m_oSession.FrameCount & " more" & vbCrLf
    End If
End Sub

Private Sub pvPrintList(cItems As Collection)
    Dim vElem           As Variant

    For Each vElem In cItems
        WriteOutput "  " & vElem & vbCrLf
    Next
    If cItems.Count = 0 Then
        WriteOutput "  none" & vbCrLf
    End If
End Sub

Private Sub pvPrintSource(ByVal lFirst As Long, ByVal lLast As Long)
    Dim lCurrent        As Long
    Dim lIdx            As Long

    If m_oSession.State = ucsSesStopped Then
        lCurrent = m_oSession.FrameLine(m_lDepth)
    End If
    If lFirst < 1 Then
        lFirst = 1
        lLast = UBound(m_aLines)
    ElseIf lLast < lFirst Then
        lLast = lFirst
    End If
    If lLast > UBound(m_aLines) Then
        lLast = UBound(m_aLines)
    End If
    For lIdx = lFirst To lLast
        WriteOutput IIf(lIdx = lCurrent, ">", " ") & IIf(m_oSession.HasBreakpoint(lIdx), "*", " ") & Right$("    " & lIdx, 5) & "  " & m_aLines(lIdx) & vbCrLf
    Next
End Sub

Private Sub pvToggleBreakpoint(ByVal lLine As Long)
    Dim lIdx            As Long

    If lLine > 0 Then
        If Not m_oSession.ToggleBreakpoint(lLine) Then
            WriteOutput "No statement on this line" & vbCrLf
        End If
        Exit Sub
    End If
    For lIdx = 1 To m_oSession.LineCount
        If m_oSession.HasBreakpoint(lIdx) Then
            WriteOutput "  line " & lIdx & ": " & Trim$(m_oSession.LineText(lIdx)) & vbCrLf
        End If
    Next
End Sub

'--- takes a number and one space from the start of the text, 0 if there is none
Private Function pvReadNumber(sText As String) As Long
    Dim lSize           As Long

    sText = LTrim$(sText)
    Do While Mid$(sText, lSize + 1, 1) Like "#" And lSize < 9
        lSize = lSize + 1
    Loop
    If lSize > 0 Then
        pvReadNumber = CLng(Left$(sText, lSize))
        sText = Mid$(sText, lSize + 2)
    End If
End Function
