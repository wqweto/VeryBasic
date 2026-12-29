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
                                                    "g <line>       Set the next statement, without running. In a call of the" & vbCrLf & _
                                                    "               stack the ones that it has made end" & vbCrLf & _
                                                    "b [line]       Set or remove a breakpoint, list all" & vbCrLf & _
                                                    "b <line> [hits <number>] [if <condition>] [log <text>]" & vbCrLf & _
                                                    "               Stop from this hit on, when the condition is true, or only" & vbCrLf & _
                                                    "               write the text, which can have {expressions}" & vbCrLf & _
                                                    "w [variable]   Stop when it changes, list all. With a number remove one" & vbCrLf & _
                                                    "x              After an error, go on to its handler" & vbCrLf & _
                                                    "x <number>     Do not stop at this error when it is handled, or stop again." & vbCrLf & _
                                                    "               all for every error, list shows them" & vbCrLf
Private Const STR_HELP_MORE             As String = "k              Call stack" & vbCrLf & _
                                                    "f <number>     Select a call of the stack for l, ? and !" & vbCrLf & _
                                                    "l, v           Local variables, module variables" & vbCrLf & _
                                                    "? <expression> Print a value" & vbCrLf & _
                                                    "! <statement>  Run a statement, such as x = 5" & vbCrLf & _
                                                    "p [from] [to]  Show the source text" & vbCrLf & _
                                                    "file [number]  Select a file for p, b, u and the edits, list all" & vbCrLf & _
                                                    "e <line> text  Change a line" & vbCrLf & _
                                                    "i <line> text  Insert a line before this one" & vbCrLf & _
                                                    "d <line> [to]  Delete lines" & vbCrLf & _
                                                    "hold, apply    Collect several edits and apply them together" & vbCrLf & _
                                                    "reload, save   Read the source file again, write it" & vbCrLf & _
                                                    "r              Start the program again, with the text as it is now" & vbCrLf & _
                                                    "q              End the program and the debugger" & vbCrLf

'--- session
Private m_oSession                  As cDebugSession
Private m_bInline                   As Boolean
Private m_bHold                     As Boolean
'--- texts
Private m_sFile                     As String
Private m_aTexts()                  As UcsTextType
Private m_lTexts                    As Long
'--- shown place
Private m_lFile                     As Long
Private m_lDepth                    As Long

'--- the text of the user, which the program gets when it is applied
Private Type UcsTextType
    Lines()             As String
    IsChanged           As Boolean
End Type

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
    m_lTexts = 1
    m_lFile = 1
    ReDim m_aTexts(1 To 1) As UcsTextType
    SplitLines sText, m_aTexts(1).Lines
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

'--- Old is a session with the same program. Its breakpoints stay
Private Function pvStartProgram(Optional ByVal Old As cDebugSession) As Boolean
    Dim sText           As String

    sText = Join(m_aTexts(1).Lines, vbCrLf)
    Set m_oSession = New cDebugSession
    m_oSession.EchoPrinted = True
    If Old Is Nothing Then
        pvStartProgram = m_oSession.StartSession(m_sFile, sText, Inline:=m_bInline)
    Else
        pvStartProgram = m_oSession.StartAgain(Old, sText, Inline:=m_bInline)
    End If
    pvLoadTexts
    pvPrintErrors
    If pvStartProgram Then
        pvPrintStop
    ElseIf m_oSession.State = ucsSesLost Then
        WriteErrorOutput "Cannot start the program" & vbCrLf
    End If
End Function

'--- the files that the program has imported since the last time
Private Sub pvLoadTexts()
    Dim lIdx            As Long

    If m_oSession.FileCount > m_lTexts Then
        ReDim Preserve m_aTexts(1 To m_oSession.FileCount) As UcsTextType
        For lIdx = m_lTexts + 1 To m_oSession.FileCount
            SplitLines m_oSession.SourceText(File:=lIdx), m_aTexts(lIdx).Lines
        Next
        m_lTexts = m_oSession.FileCount
    End If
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
        WriteOutput STR_HELP & STR_HELP_MORE
    Case "p"
        lFirst = pvReadNumber(sArgs)
        pvPrintSource lFirst, pvReadNumber(sArgs)
    Case "file"
        pvSelectFile pvReadNumber(sArgs)
    Case "e", "i", "d", "hold", "apply", "reload", "save"
        pvEditSource sCommand, sArgs
    Case "r"
        pvStartProgram Old:=m_oSession
    Case "b"
        pvSetBreakpoint sArgs
    Case "k"
        '--- the last known calls stay visible when the process is gone
        pvPrintStack
    Case "x"
        pvHandleError LCase$(Trim$(sArgs))
    Case "c", "s", "n", "o", "u", "g", "f", "l", "v", "w", "?", "!"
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
    Dim lDepth          As Long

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
        If m_oSession.HasStatement(lNumber, File:=m_lFile) Then
            m_oSession.ContinueProgram ucsRunFree, UntilLine:=lNumber, UntilFile:=m_lFile
            pvPrintStop
        Else
            WriteOutput "No statement on this line" & vbCrLf
        End If
    Case "g"
        lNumber = pvReadNumber(sArgs)
        lDepth = m_oSession.FindCall(lNumber, File:=m_lFile, Depth:=m_lDepth)
        If lDepth < 0 Then
            WriteOutput "No statement of the procedures in the call stack on this line" & vbCrLf
        ElseIf m_oSession.SetNextLine(lNumber, Depth:=lDepth) Then
            m_lDepth = 0
            pvPrintPlace
        Else
            WriteOutput "Code outside of the program has called the procedures after this one" & vbCrLf
        End If
    Case "f"
        lNumber = pvReadNumber(sArgs)
        If lNumber < m_oSession.FrameCount Then
            m_lDepth = lNumber
            m_lFile = m_oSession.FrameFile(m_lDepth)
            pvPrintPlace
        Else
            WriteOutput "No such call" & vbCrLf
        End If
    Case "l"
        pvPrintList m_oSession.GetLocals(m_lDepth)
    Case "v"
        pvPrintList m_oSession.GetGlobals()
    Case "w"
        pvSetWatch sArgs
    Case "?", "!"
        pvEvaluate sArgs, sCommand = "!"
    End Select
End Sub

'--- continues after an error, or selects the errors at which the program does not stop
Private Sub pvHandleError(sArgs As String)
    If sArgs = "all" Then
        m_oSession.IgnoreAllErrors Not m_oSession.IgnoresAllErrors
        pvPrintIgnored
    ElseIf sArgs = "list" Then
        pvPrintIgnored
    ElseIf LenB(sArgs) <> 0 Then
        m_oSession.ToggleIgnoredError pvReadNumber(sArgs)
        pvPrintIgnored
    ElseIf m_oSession.State <> ucsSesStopped Then
        WriteOutput "The program is not running, r starts it" & vbCrLf
    ElseIf m_oSession.Reason <> ucsStpError Then
        WriteOutput "The program has not stopped at an error" & vbCrLf
    Else
        m_oSession.HandleError
        pvPrintStop
    End If
End Sub

Private Sub pvPrintIgnored()
    WriteOutput "The program does not stop at these errors when it handles them:" & vbCrLf
    pvPrintList m_oSession.GetIgnoredErrors()
End Sub

'--- a number alone removes one, no text lists all
Private Sub pvSetWatch(sArgs As String)
    Dim lIdx            As Long
    Dim sResult         As String

    If LenB(Trim$(sArgs)) = 0 Then
        For lIdx = 1 To m_oSession.WatchCount
            WriteOutput "  " & lIdx & "  " & m_oSession.GetWatchText(lIdx) & vbCrLf
        Next
        If m_oSession.WatchCount = 0 Then
            WriteOutput "  none" & vbCrLf
        End If
    ElseIf Not Trim$(sArgs) Like "*[!0-9]*" Then
        lIdx = pvReadNumber(sArgs)
        If lIdx >= 1 And lIdx <= m_oSession.WatchCount Then
            m_oSession.RemoveWatch lIdx
        Else
            WriteOutput "No such watch" & vbCrLf
        End If
    ElseIf m_oSession.AddWatch(m_lDepth, Trim$(sArgs), sResult) Then
        WriteOutput Trim$(sArgs) & " = " & sResult & vbCrLf
    Else
        WriteOutput "Error: " & sResult & vbCrLf
    End If
End Sub

Private Sub pvEvaluate(sText As String, ByVal bStatement As Boolean)
    Dim sResult         As String

    If m_oSession.Evaluate(m_lDepth, sText, sResult, IsStatement:=bStatement) Then
        If Not bStatement And m_oSession.State = ucsSesStopped Then
            WriteOutput sResult & vbCrLf
        End If
    Else
        WriteOutput "Error: " & sResult & vbCrLf
    End If
    If m_oSession.State <> ucsSesStopped Then
        pvPrintStop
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
        If IsLibraryFile(m_oSession.FileName(m_lFile)) Then
            WriteOutput "The standard library is part of veb and cannot be written" & vbCrLf
        ElseIf Not WriteSourceFile(m_oSession.FileName(m_lFile), Join(m_aTexts(m_lFile).Lines, vbCrLf)) Then
            WriteOutput "Cannot write the file" & vbCrLf
        End If
    Case "reload"
        If ReadSourceFile(m_oSession.FileName(m_lFile), sText) Then
            SplitLines sText, m_aTexts(m_lFile).Lines
            m_aTexts(m_lFile).IsChanged = True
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
    With m_aTexts(m_lFile)
        If lLine < 1 Or lLine > UBound(.Lines) + Abs(sCommand = "i") Then
            Exit Function
        End If
        .IsChanged = True
        Select Case sCommand
        Case "e"
            .Lines(lLine) = sArgs
        Case "i"
            ReDim Preserve .Lines(1 To UBound(.Lines) + 1) As String
            For lIdx = UBound(.Lines) To lLine + 1 Step -1
                .Lines(lIdx) = .Lines(lIdx - 1)
            Next
            .Lines(lLine) = sArgs
        Case "d"
            pvDeleteLines m_aTexts(m_lFile).Lines, lLine, pvReadNumber(sArgs)
        End Select
    End With
    pvEditLine = True
End Function

Private Sub pvDeleteLines(aLines() As String, ByVal lFirst As Long, ByVal lLast As Long)
    Dim lCount          As Long
    Dim lIdx            As Long

    If lLast < lFirst Then
        lLast = lFirst
    End If
    If lLast > UBound(aLines) Then
        lLast = UBound(aLines)
    End If
    lCount = lLast - lFirst + 1
    If lCount = UBound(aLines) Then
        ReDim aLines(1 To 1) As String
        Exit Sub
    End If
    For lIdx = lFirst To UBound(aLines) - lCount
        aLines(lIdx) = aLines(lIdx + lCount)
    Next
    ReDim Preserve aLines(1 To UBound(aLines) - lCount) As String
End Sub

Private Sub pvApplyEdit()
    Dim bRunning        As Boolean
    Dim lIdx            As Long

    bRunning = (m_oSession.State = ucsSesStopped)
    For lIdx = 1 To m_lTexts
        If m_aTexts(lIdx).IsChanged Or m_lTexts = 1 Then
            m_aTexts(lIdx).IsChanged = False
            m_oSession.ApplyText Join(m_aTexts(lIdx).Lines, vbCrLf), File:=lIdx
        End If
    Next
    pvLoadTexts
    pvPrintErrors
    pvPrintNotes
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
            WriteOutput FormatError(m_oSession.FileName(.File), .Line, .Column, .Number, .Text) & vbCrLf
        End With
    Next
End Sub

Private Sub pvPrintNotes()
    Dim vElem           As Variant

    For Each vElem In m_oSession.GetNotes()
        WriteOutput "Note: " & vElem & vbCrLf
    Next
End Sub

'--- lists all without a number
Private Sub pvSelectFile(ByVal lFile As Long)
    Dim lIdx            As Long

    If lFile > 0 Then
        If lFile > m_lTexts Then
            WriteOutput "No such file" & vbCrLf
        Else
            m_lFile = lFile
        End If
        Exit Sub
    End If
    For lIdx = 1 To m_lTexts
        WriteOutput IIf(lIdx = m_lFile, "* ", "  ") & lIdx & "  " & m_oSession.FileName(lIdx) & vbCrLf
    Next
End Sub

Private Sub pvPrintStop()
    Dim lIdx            As Long

    m_lDepth = 0
    If m_oSession.FrameCount > 0 Then
        m_lFile = m_oSession.FrameFile(0)
    End If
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
        pvPrintNotes
        For lIdx = 1 To m_oSession.ChangeCount
            WriteOutput m_oSession.GetChangeText(lIdx) & vbCrLf
        Next
        Select Case m_oSession.Reason
        Case ucsStpBreakpoint
            WriteOutput "Breakpoint" & vbCrLf
        Case ucsStpPause
            WriteOutput "Paused" & vbCrLf
        Case ucsStpError
            WriteOutput "Error " & m_oSession.ErrorNumber & ": " & m_oSession.ErrorText & vbCrLf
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
    Dim lFile           As Long

    lLine = m_oSession.FrameLine(lDepth)
    lFile = m_oSession.FrameFile(lDepth)
    pvGetPlace = m_oSession.FrameName(lDepth)
    If Not m_oSession.FrameHasText(lDepth) Then
        Exit Function
    End If
    pvGetPlace = pvGetPlace & ", "
    If lFile > 1 Then
        pvGetPlace = pvGetPlace & m_oSession.FileName(lFile) & ", "
    End If
    If lLine = 0 Then
        pvGetPlace = pvGetPlace & "deleted line"
    Else
        pvGetPlace = pvGetPlace & "line " & lLine & ": " & Trim$(m_oSession.LineText(lLine, File:=lFile))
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
        If m_oSession.FrameFile(m_lDepth) = m_lFile Then
            lCurrent = m_oSession.FrameLine(m_lDepth)
        End If
    End If
    With m_aTexts(m_lFile)
        If lFirst < 1 Then
            lFirst = 1
            lLast = UBound(.Lines)
        ElseIf lLast < lFirst Then
            lLast = lFirst
        End If
        If lLast > UBound(.Lines) Then
            lLast = UBound(.Lines)
        End If
        For lIdx = lFirst To lLast
            WriteOutput IIf(lIdx = lCurrent, ">", " ") & IIf(m_oSession.HasBreakpoint(lIdx, File:=m_lFile), "*", " ") & Right$("    " & lIdx, 5) & "  " & .Lines(lIdx) & vbCrLf
        Next
    End With
End Sub

'--- a line, then any of: hits <number>, if <condition>, log <text with {expressions}>
Private Sub pvSetBreakpoint(sArgs As String)
    Dim lLine           As Long
    Dim lPos            As Long
    Dim sLog            As String
    Dim lHits           As Long
    Dim sError          As String
    Dim lFile           As Long
    Dim lIdx            As Long

    lLine = pvReadNumber(sArgs)
    If lLine > 0 And LenB(Trim$(sArgs)) = 0 Then
        If Not m_oSession.ToggleBreakpoint(lLine, File:=m_lFile) Then
            WriteOutput "No statement on this line" & vbCrLf
        End If
        Exit Sub
    ElseIf lLine > 0 Then
        lPos = InStr(1, " " & sArgs, " log ", vbTextCompare)
        If lPos > 0 Then
            sLog = Mid$(sArgs, lPos + 4)
            sArgs = Left$(sArgs, lPos - 1)
        End If
        If LCase$(Left$(sArgs, 5)) = "hits " Then
            sArgs = Mid$(sArgs, 6)
            lHits = pvReadNumber(sArgs)
        End If
        If LCase$(Left$(sArgs, 3)) = "if " Then
            sArgs = Mid$(sArgs, 4)
        ElseIf LenB(Trim$(sArgs)) <> 0 Then
            WriteOutput "Expected: b <line> [hits <number>] [if <condition>] [log <text>]" & vbCrLf
            Exit Sub
        End If
        sError = m_oSession.SetBreakpoint(lLine, File:=m_lFile, Condition:=Trim$(sArgs), Hits:=lHits, Log:=sLog)
        If LenB(sError) <> 0 Then
            WriteOutput "Error: " & sError & vbCrLf
        End If
        Exit Sub
    End If
    For lFile = 1 To m_oSession.FileCount
        For lIdx = 1 To m_oSession.LineCount(File:=lFile)
            If m_oSession.HasBreakpoint(lIdx, File:=lFile) Then
                WriteOutput "  " & IIf(lFile > 1, m_oSession.FileName(lFile) & ", ", vbNullString) & "line " & lIdx & ": " & Trim$(m_oSession.LineText(lIdx, File:=lFile)) & vbCrLf
                If LenB(m_oSession.GetBreakpointRules(lIdx, File:=lFile)) <> 0 Then
                    WriteOutput "    " & m_oSession.GetBreakpointRules(lIdx, File:=lFile) & vbCrLf
                End If
            End If
        Next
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
