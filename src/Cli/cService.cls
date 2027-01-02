VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cService"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Compiler and debugger for the IDE, see doc/SERVICE-PROTOCOL.md. Commands
' come from the input, answers and events go to the output
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Const WM_APP                        As Long = &H8000&

Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function PostMessage Lib "user32" Alias "PostMessageW" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- errors
Private Const STR_ERR_COMMAND           As String = "Unknown command"
Private Const STR_ERR_NOT_STOPPED       As String = "The program is not stopped"
Private Const STR_ERR_NO_PROGRAM        As String = "There is no program"
Private Const STR_ERR_NO_STATEMENT      As String = "No statement of the procedures in the call stack on this line"
Private Const STR_ERR_NO_LINE           As String = "No statement on this line"
Private Const STR_ERR_OUTSIDE           As String = "Code outside of the program or the Immediate pane has called the procedures after this one"
Private Const STR_ERR_NO_FILE           As String = "The file is not part of the program"
Private Const STR_ERR_NO_CALL           As String = "No such call"
Private Const STR_ERR_CANNOT_WRITE      As String = "Cannot write the file '%1'"
Private Const STR_ERR_OTHER_WITH        As String = "The program is not in this With now"
Private Const STR_ERR_NO_ITEM           As String = "This variable was found before the program went on"
'--- commands
Private Const STR_AT_ONCE               As String = " pause end quit wait complete describe parameters uses format locate libraries types members search "
Private Const STR_PAUSING               As String = " text close breaks stopat ignore "
Private Const STR_PRINT                 As String = "Debug.Print "
'--- times in milliseconds
Private Const LNG_LARGE                 As Long = 400
Private Const LNG_MAX_QUIET             As Long = 3000
Private Const LNG_SLEEP                 As Long = 15

'--- texts
Private m_sFile                     As String
Private m_aTexts()                  As UcsTextType
Private m_lTexts                    As Long
'--- errors
Private m_uDiags                    As UcsDiagnostics
Private m_aDiagFiles()              As String
Private m_lErrors                   As Long
Private m_bWindowed                 As Boolean
'--- last program
Private m_oCompiler                 As cCompiler
Private m_sCompiled                 As String
Private m_bCompiled                 As Boolean
Private m_lDuration                 As Long
Private m_bIsLarge                  As Boolean
'--- session
Private WithEvents m_oSession       As cDebugSession
Private m_sDebugged                 As String
Private m_bRuns                     As Boolean
Private m_bGoesOn                   As Boolean
Private m_bWasInside                As Boolean
'--- open variables
Private m_aItems()                  As UcsInspectItem
Private m_lItems                    As Long
'--- commands and answers
Private m_hWnd                      As LongPtr
Private m_aFields()                 As String
Private m_cAnswer                   As Collection
Private m_cQueue                    As Collection
Private m_cPending                  As Collection
Private m_bWaits                    As Boolean
Private m_bQuit                     As Boolean

'--- the text of a file that is open in the IDE
Private Type UcsTextType
    File                As String
    Text                As String
End Type

'=========================================================================
' Methods
'=========================================================================

'--- until the IDE is gone
Public Sub RunService(sFile As String)
    Dim sLine           As String

    m_sFile = sFile
    Set m_cQueue = New Collection
    Set m_cPending = New Collection
    Do While Not m_bQuit
        If Not pvTakeLine(sLine) Then
            Exit Do
        End If
        pvHandleLine sLine
    Loop
    If Not m_oSession Is Nothing Then
        m_oSession.EndSession
        Set m_oSession = Nothing
    End If
End Sub

'--- the next command, empty after something that was done without one. False if the IDE is gone
Private Function pvTakeLine(sLine As String) As Boolean
    pvTakeLine = True
    If m_cQueue.Count > 0 Then
        sLine = m_cQueue.Item(1)
        m_cQueue.Remove 1
    ElseIf pvIsPausedToGoOn() Then
        sLine = vbNullString
        m_bGoesOn = False
        pvContinue ucsRunFree, vbNullString, 0
    ElseIf pvIsQuiet() Then
        sLine = vbNullString
        pvCompileErrors Not pvHasSession()
    Else
        pvTakeLine = ReadInputLine(sLine)
    End If
End Function

'--- True when the errors that wait can be found now, without a command that would wait for them
Private Function pvIsQuiet() As Boolean
    Dim lLeft           As Long

    If m_cPending.Count > 0 Then
        lLeft = IIf(m_lDuration < LNG_MAX_QUIET And Not m_bIsLarge, m_lDuration, LNG_MAX_QUIET)
        Do While lLeft > 0 And Not pvHasSession()
            If HasInputLine() Then
                Exit Function
            End If
            Call Sleep(LNG_SLEEP)
            lLeft = lLeft - LNG_SLEEP
        Loop
        pvIsQuiet = Not HasInputLine() Or pvHasSession()
    End If
End Function

'--- an edit of a running program has stopped it for a moment
Private Function pvIsPausedToGoOn() As Boolean
    If m_bGoesOn Then
        If m_oSession.State = ucsSesStopped Then
            pvIsPausedToGoOn = (m_oSession.Reason = ucsStpPause)
        End If
        m_bGoesOn = pvIsPausedToGoOn
    End If
End Function

Private Sub pvHandleLine(sLine As String)
    Dim lIdx            As Long

    If LenB(sLine) = 0 Then
        Exit Sub
    End If
    m_aFields = Split(sLine, vbTab)
    For lIdx = 0 To UBound(m_aFields)
        m_aFields(lIdx) = UnescapeField(m_aFields(lIdx))
    Next
    ReDim Preserve m_aFields(0 To UBound(m_aFields) + 8) As String
    pvStartAnswer m_aFields(0)
    Select Case m_aFields(1)
    Case "window"
        m_hWnd = pvGetNumber(2)
        pvSendLine
    Case "large"
        '--- for tests, as if the program was too large to be compiled after each change
        m_bIsLarge = True
        pvSendLine
    Case "wait"
        '--- for tests, what follows is read after the program has stopped
        m_bWaits = pvIsRunning()
    Case "open", "text", "close", "check", "files", "read", "save", "outline", "breaks"
        pvHandleFiles
    Case "format"
        pvFormatLines
    Case "complete", "describe", "parameters", "uses", "locate"
        pvHandleNames
    Case "libraries", "types", "members", "search"
        pvHandleLibraries
    Case "start", "go", "next", "handler", "pause", "end", "quit"
        pvHandleRun
    Case "eval", "exec", "immediate", "stack", "locals", "globals", "items", "watch", "stopat", "ignore"
        If m_aFields(1) = "ignore" Or pvIsStopped() Then
            pvHandleValues
        End If
    Case Else
        pvSendError STR_ERR_COMMAND
    End Select
End Sub

'--- files and their errors

Private Sub pvHandleFiles()
    Dim sText           As String

    Select Case m_aFields(1)
    Case "open"
        m_sFile = m_aFields(2)
        pvEndSession
        pvAnswerErrors True
    Case "text"
        pvSetText m_aFields(2), m_aFields(3)
        pvApplyText m_aFields(2), m_aFields(3)
        If pvHasSession() Then
            pvAnswerErrors False
        ElseIf pvCheckChanges() Then
            m_cPending.Add m_aFields(0)
            pvSendErrors
        ElseIf pvIsLarge() And LenB(m_sCompiled) <> 0 Then
            m_cPending.Add m_aFields(0)
        Else
            pvAnswerErrors True
        End If
    Case "close"
        pvRemoveText m_aFields(2)
        pvSendLine
    Case "check"
        pvAnswerErrors Not pvHasSession()
    Case "files"
        pvAnswerFiles
    Case "read"
        If pvReadText(m_aFields(2), sText, FromDisk:=(m_aFields(3) = "disk")) Then
            m_cAnswer.Add sText
            pvSendLine
        Else
            pvSendError Replace(GetErrorText(ucsErrCannotRead), "%1", m_aFields(2))
        End If
    Case "save"
        If WriteSourceFile(m_aFields(2), m_aFields(3)) Then
            pvSendLine
        Else
            pvSendError Replace(STR_ERR_CANNOT_WRITE, "%1", m_aFields(2))
        End If
    Case "outline"
        pvAnswerOutline m_aFields(2)
    Case "breaks"
        pvSetBreakpoints
    End Select
End Sub

'--- the text in the editor, or that of the file
Private Function pvReadText(sFile As String, sText As String, Optional ByVal FromDisk As Boolean) As Boolean
    Dim lIdx            As Long

    If Not FromDisk Then
        lIdx = pvFindText(sFile)
    End If
    If lIdx > 0 Then
        sText = m_aTexts(lIdx).Text
        pvReadText = True
    ElseIf IsLibraryFile(sFile) Then
        pvReadText = GetLibraryText(Replace(Mid$(sFile, InStrRev(sFile, "\") + 1), ".veb", vbNullString), sText)
    Else
        pvReadText = ReadSourceFile(sFile, sText)
    End If
End Function

'--- the statements on these lines of a file as VB6 writes them, with the names as they are declared. When a declaration on
'--- them has another case, it goes to all places where the name is used. The answer has the lines that change
Private Sub pvFormatLines()
    Dim aOld()          As String
    Dim aLines()        As String
    Dim lLine           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim oCompiler       As cCompiler
    Dim cNames          As Collection
    Dim cOther          As Collection
    Dim vElem           As Variant
    Dim vOther          As Variant

    SplitLines m_aFields(5), aOld
    aLines = aOld
    Set oCompiler = pvGetNamesCompiler(m_aFields(2))
    Set cNames = New Collection
    lLine = pvGetNumber(3)
    Do While lLine <= pvGetNumber(4) And lLine >= 1 And lLine <= UBound(aLines)
        FindStatementLines aLines, lLine, lFirst, lLast
        If pvFormatStatement(aLines, lFirst, lLast) Then
            If Not oCompiler Is Nothing Then
                oCompiler.frFixCases m_aFields(2), aLines, lFirst, lLast
            End If
            If HasDeclaration(aLines, lFirst) Then
                SplitLines SpreadNames(Join(aLines, vbCrLf), lFirst, lLast, cNames), aLines
            End If
        End If
        lLine = lLast + 1
    Loop
    Set cOther = New Collection
    For lLine = 1 To UBound(aLines)
        If aLines(lLine) <> aOld(lLine) Then
            cOther.Add Array(m_aFields(2), lLine, aLines(lLine))
        End If
    Next
    If Not oCompiler Is Nothing Then
        For Each vElem In cNames
            For Each vOther In oCompiler.frSpreadName(m_aFields(2), aLines, vElem(0), vElem(1))
                If pvFindText(CStr(vOther(0))) > 0 Then
                    cOther.Add vOther
                End If
            Next
        Next
    End If
    m_cAnswer.Add cOther.Count
    For Each vElem In cOther
        For Each vOther In vElem
            m_cAnswer.Add vOther
        Next
    Next
    pvSendLine
End Sub

'--- False if there is an error in it
Private Function pvFormatStatement(aLines() As String, ByVal lFirst As Long, ByVal lLast As Long) As Boolean
    Dim sText           As String
    Dim lIdx            As Long
    Dim sFormatted      As String
    Dim aNew()          As String

    sText = aLines(lFirst)
    For lIdx = lFirst + 1 To lLast
        sText = sText & vbCrLf & aLines(lIdx)
    Next
    If LenB(Trim$(sText)) <> 0 Then
        pvFormatStatement = FormatStatement(sText, GetBlockWord(aLines, lFirst), sFormatted)
    End If
    If pvFormatStatement Then
        SplitLines sFormatted, aNew
        For lIdx = lFirst To lLast
            aLines(lIdx) = aNew(lIdx - lFirst + 1)
        Next
    End If
End Function

'--- the last program, Nothing if the file is not a part of it
Private Function pvGetNamesCompiler(sFile As String) As cCompiler
    If pvHasSession() Then
        If pvFindSessionFile(sFile) > 0 Then
            Set pvGetNamesCompiler = m_oSession.frKeepCompiler()
        End If
    Else
        If pvGetCompiler() Is Nothing And LenB(m_sFile) <> 0 Then
            pvCompile
        End If
        Set pvGetNamesCompiler = pvGetCompiler()
        If Not pvGetNamesCompiler Is Nothing Then
            pvGetNamesCompiler.frClearTexts
            pvAddTexts pvGetNamesCompiler
        End If
    End If
End Function
Private Sub pvAnswerOutline(sFile As String)
    Dim sText           As String
    Dim aItems()        As UcsOutlineItem
    Dim lCount          As Long
    Dim lIdx            As Long

    pvReadText sFile, sText
    ListOutline sText, aItems, lCount
    m_cAnswer.Add lCount
    For lIdx = 1 To lCount
        m_cAnswer.Add aItems(lIdx).Level
        m_cAnswer.Add aItems(lIdx).Kind
        m_cAnswer.Add aItems(lIdx).Name
        m_cAnswer.Add aItems(lIdx).Line
        m_cAnswer.Add aItems(lIdx).EndLine
    Next
    pvSendLine
End Sub

Private Sub pvSetText(sFile As String, sText As String)
    Dim lIdx            As Long

    lIdx = pvFindText(sFile)
    If lIdx = 0 Then
        m_lTexts = m_lTexts + 1
        ReDim Preserve m_aTexts(1 To m_lTexts) As UcsTextType
        lIdx = m_lTexts
        m_aTexts(lIdx).File = sFile
    End If
    m_aTexts(lIdx).Text = sText
End Sub

Private Function pvFindText(sFile As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lTexts
        If StrComp(m_aTexts(lIdx).File, sFile, vbTextCompare) = 0 Then
            pvFindText = lIdx
            Exit Function
        End If
    Next
End Function

Private Sub pvRemoveText(sFile As String)
    Dim lIdx            As Long

    m_bCompiled = False
    lIdx = pvFindText(sFile)
    If lIdx > 0 Then
        m_aTexts(lIdx) = m_aTexts(m_lTexts)
        m_lTexts = m_lTexts - 1
    End If
End Sub

Private Sub pvAddTexts(oCompiler As cCompiler)
    Dim lIdx            As Long

    For lIdx = 1 To m_lTexts
        oCompiler.frAddText m_aTexts(lIdx).File, m_aTexts(lIdx).Text
    Next
End Sub

'--- the running program gets the new text at once
Private Sub pvApplyText(sFile As String, sText As String)
    Dim lFile           As Long

    If pvHasSession() Then
        lFile = pvFindSessionFile(sFile)
        If lFile > 0 Then
            m_lItems = 0
            m_oSession.ApplyText sText, File:=lFile
            pvSendNotes
            If m_oSession.State <> ucsSesStopped Then
                pvReportState
            End If
        End If
    End If
End Sub

Private Function pvFindSessionFile(sFile As String) As Long
    Dim sPath           As String
    Dim lIdx            As Long

    sPath = GetFullPath(sFile)
    For lIdx = 1 To m_oSession.FileCount
        If StrComp(GetFullPath(m_oSession.FileName(lIdx)), sPath, vbTextCompare) = 0 Then
            pvFindSessionFile = lIdx
            Exit Function
        End If
    Next
End Function

Private Sub pvAnswerErrors(ByVal bCompile As Boolean)
    m_cPending.Add m_aFields(0)
    pvCompileErrors bCompile
End Sub

'--- the errors after a change of declarations then wait until there are no commands for some time, and until then names
'--- come from the last program
Private Function pvIsLarge() As Boolean
    pvIsLarge = (m_bIsLarge Or m_lDuration > LNG_LARGE)
End Function

'--- the errors after a change inside of procedures
Private Function pvCheckChanges() As Boolean
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim uWarnings       As UcsDiagnostics

    Set oCompiler = pvGetCompiler()
    If Not oCompiler Is Nothing And m_sCompiled = m_sFile Then
        oCompiler.frClearTexts
        pvAddTexts oCompiler
        If oCompiler.frCheckChanges(uDiags, uWarnings) Then
            pvSetErrors uDiags, uWarnings
            pvCheckChanges = True
        End If
    End If
End Function

'--- Nothing if the program has to be compiled first. After a session it is the one of the debugger
Private Function pvGetCompiler() As cCompiler
    If Not m_oCompiler Is Nothing Then
        If m_oCompiler.frHasState Then
            Set pvGetCompiler = m_oCompiler
        End If
    End If
    If pvGetCompiler Is Nothing And Not m_oSession Is Nothing Then
        Set pvGetCompiler = m_oSession.frGetCompiler()
        If Not pvGetCompiler Is Nothing Then
            Set m_oCompiler = pvGetCompiler
            m_sCompiled = m_sDebugged
        End If
    End If
End Function

Private Sub pvCompileErrors(ByVal bCompile As Boolean)
    Dim lIdx            As Long

    If bCompile Then
        pvCompile
    Else
        m_oSession.frGetDiagnostics m_uDiags
        m_lErrors = m_uDiags.Count
        ReDim m_aDiagFiles(1 To m_oSession.FileCount) As String
        For lIdx = 1 To m_oSession.FileCount
            m_aDiagFiles(lIdx) = m_oSession.FileName(lIdx)
        Next
    End If
    pvSendErrors
End Sub

'--- to all commands that wait for them
Private Sub pvSendErrors()
    Dim vElem           As Variant

    For Each vElem In m_cPending
        pvStartAnswer CStr(vElem)
        pvAddErrors
        pvSendLine
    Next
    Set m_cPending = New Collection
End Sub

Private Sub pvAddErrors()
    Dim lIdx            As Long

    m_cAnswer.Add m_uDiags.Count
    For lIdx = 1 To m_uDiags.Count
        With m_uDiags.Items(lIdx)
            m_cAnswer.Add IIf(lIdx <= m_lErrors, "error", "warning")
            m_cAnswer.Add m_aDiagFiles(.File)
            m_cAnswer.Add .Line
            m_cAnswer.Add .Column
            m_cAnswer.Add .Text
        End With
    Next
End Sub

Private Sub pvCompile()
    Dim uDiags          As UcsDiagnostics
    Dim uWarnings       As UcsDiagnostics

    pvKeepFile m_sFile
    m_bCompiled = True
    m_oCompiler.frGetFiles m_aDiagFiles
    m_oCompiler.frGetDiagnostics uDiags
    m_oCompiler.frGetWarnings uWarnings
    pvSetErrors uDiags, uWarnings
    m_bWindowed = (m_oCompiler.frGetSetting("Windowed") = CStr(True))
End Sub

'--- compiles a file so that it can be asked and checked later. The program that was kept is gone
Private Sub pvKeepFile(sFile As String)
    Dim dblTimer        As Double

    dblTimer = Timer
    Set m_oCompiler = New cCompiler
    pvAddTexts m_oCompiler
    pvStartProgress
    m_oCompiler.CompileFile sFile, Debugging:=True, KeepState:=True
    EndProgress
    m_sCompiled = sFile
    m_lDuration = Abs(Timer - dblTimer) * 1000
End Sub

'--- warnings come after the errors
Private Sub pvSetErrors(uDiags As UcsDiagnostics, uWarnings As UcsDiagnostics)
    Dim lIdx            As Long

    m_uDiags = uDiags
    m_lErrors = m_uDiags.Count
    If uWarnings.Count > 0 Then
        ReDim Preserve m_uDiags.Items(1 To m_lErrors + uWarnings.Count) As UcsDiagnostic
        For lIdx = 1 To uWarnings.Count
            m_uDiags.Items(m_lErrors + lIdx) = uWarnings.Items(lIdx)
        Next
        m_uDiags.Count = m_lErrors + uWarnings.Count
    End If
End Sub

'--- those of the last compiling
Private Sub pvAnswerFiles()
    Dim lIdx            As Long

    If pvHasSession() Then
        m_cAnswer.Add m_oSession.FileCount
        For lIdx = 1 To m_oSession.FileCount
            m_cAnswer.Add m_oSession.FileName(lIdx)
        Next
    Else
        If Not m_bCompiled Then
            pvCompile
        End If
        m_cAnswer.Add UBound(m_aDiagFiles)
        For lIdx = 1 To UBound(m_aDiagFiles)
            m_cAnswer.Add m_aDiagFiles(lIdx)
        Next
    End If
    pvSendLine
End Sub

'--- all breakpoints of a file. Those that stay keep their number of hits. The answer has the lines without a statement
Private Sub pvSetBreakpoints()
    Dim lFile           As Long
    Dim lIdx            As Long
    Dim cWanted         As Collection
    Dim vElem           As Variant
    Dim cBad            As Collection

    If Not pvIsStopped() Then
        Exit Sub
    End If
    lFile = pvFindSessionFile(m_aFields(2))
    Set cBad = New Collection
    If lFile > 0 Then
        Set cWanted = New Collection
        For lIdx = 0 To pvGetNumber(3) - 1
            cWanted.Add 4 + lIdx * 4
        Next
        pvRemoveBreakpoints lFile, cWanted
        For Each vElem In cWanted
            If LenB(m_oSession.SetBreakpoint(pvGetNumber(vElem), File:=lFile, Hits:=pvGetNumber(vElem + 1), Condition:=m_aFields(vElem + 2), Log:=m_aFields(vElem + 3))) <> 0 Then
                cBad.Add pvGetNumber(vElem)
            End If
        Next
    End If
    m_cAnswer.Add cBad.Count
    For Each vElem In cBad
        m_cAnswer.Add vElem
    Next
    pvSendLine
End Sub

'--- takes the breakpoints that are already there out of the wanted ones, the items are places in m_aFields
Private Sub pvRemoveBreakpoints(ByVal lFile As Long, cWanted As Collection)
    Dim lIdx            As Long
    Dim lLine           As Long
    Dim lBreakFile      As Long
    Dim sCondition      As String
    Dim lHits           As Long
    Dim sLog            As String
    Dim lWanted         As Long
    Dim lField          As Long
    Dim bFound          As Boolean

    For lIdx = m_oSession.frGetBreakCount() To 1 Step -1
        m_oSession.frGetBreak lIdx, lLine, lBreakFile, sCondition, lHits, sLog
        If lBreakFile = lFile Then
            bFound = False
            For lWanted = 1 To cWanted.Count
                lField = cWanted.Item(lWanted)
                If pvGetNumber(lField) = lLine And pvGetNumber(lField + 1) = lHits And m_aFields(lField + 2) = sCondition And m_aFields(lField + 3) = sLog Then
                    cWanted.Remove lWanted
                    bFound = True
                    Exit For
                End If
            Next
            If Not bFound Then
                m_oSession.ToggleBreakpoint lLine, File:=lFile
            End If
        End If
    Next
End Sub

'--- names. The place is a file, a line and a column. An empty text is the one of the editor or of the file

Private Sub pvHandleNames()
    Dim sText           As String
    Dim sPrepared       As String
    Dim lName           As Long
    Dim lArgument       As Long
    Dim eQuery          As UcsQueryEnum

    sText = m_aFields(5)
    If LenB(m_aFields(2)) = 0 Then
        pvHandleStatement
        Exit Sub
    ElseIf pvAskNotes(sText) Then
        Exit Sub
    ElseIf LenB(sText) = 0 Then
        If Not pvReadText(m_aFields(2), sText) Then
            pvSendError Replace(GetErrorText(ucsErrCannotRead), "%1", m_aFields(2))
            Exit Sub
        End If
    End If
    Select Case m_aFields(1)
    Case "complete"
        eQuery = PrepareNames(sText, pvGetNumber(3), pvGetNumber(4), sPrepared, lName)
        pvAskCompiler eQuery, sPrepared, pvGetNumber(4), IsStatement:=True
        pvAnswerNames lName
    Case "describe"
        pvAskCompiler ucsQryUse, sText, pvGetNumber(4)
        pvAnswerDescription
    Case "parameters"
        If PrepareCall(sText, pvGetNumber(3), pvGetNumber(4), sPrepared, lName, lArgument) Then
            pvAskCompiler ucsQryUse, sPrepared, lName, IsStatement:=True
        Else
            pvAskCompiler ucsQryNone, vbNullString, 0
        End If
        m_cAnswer.Add lArgument
        pvAnswerDescription
    Case "locate"
        pvAskCompiler ucsQryUse, sText, pvGetNumber(4)
        pvAnswerLibraryPlace
    Case "uses"
        pvAskCompiler ucsQryUses, sText, pvGetNumber(4)
        pvAnswerUses
    End Select
End Sub

'--- without a file the text is a line of the Immediate pane, and instead of the number of the line there is the one of the
'--- call. When the program is not debugged the names are those of the file where it starts
Private Sub pvHandleStatement()
    Dim sText           As String
    Dim lSkip           As Long
    Dim lColumn         As Long
    Dim eQuery          As UcsQueryEnum
    Dim sPrepared       As String
    Dim lName           As Long
    Dim lArgument       As Long

    sText = m_aFields(5)
    lSkip = pvGetPrintSize(sText)
    lColumn = pvGetNumber(4)
    If lSkip > 0 And lColumn > lSkip Then
        sText = STR_PRINT & Mid$(sText, lSkip + 1)
        lSkip = Len(STR_PRINT) - lSkip
        lColumn = lColumn + lSkip
    Else
        lSkip = 0
    End If
    Select Case m_aFields(1)
    Case "complete"
        eQuery = PrepareNames(sText, 1, lColumn, sPrepared, lName)
        pvAskStatement eQuery, sPrepared, lColumn
        pvAnswerNames lName - lSkip
    Case "parameters"
        If PrepareCall(sText, 1, lColumn, sPrepared, lName, lArgument) Then
            pvAskStatement ucsQryUse, sPrepared, lName
        Else
            pvAskStatement ucsQryNone, vbNullString, 0
        End If
        m_cAnswer.Add lArgument
        pvAnswerDescription
    Case Else
        pvAskStatement ucsQryUse, sText, lColumn
        If m_aFields(1) = "locate" Then
            pvAnswerLibraryPlace
        Else
            pvAnswerDescription
        End If
    End Select
End Sub

Private Sub pvAskStatement(ByVal eQuery As UcsQueryEnum, sText As String, ByVal lColumn As Long)
    StartQuery ucsQryNone, vbNullString, 0, 0
    If eQuery = ucsQryNone Then
        '--- there are no names
    ElseIf Not pvHasSession() Then
        If pvGetCompiler() Is Nothing Or m_sCompiled <> m_sFile Then
            pvCompile
        End If
        If m_oCompiler.frHasState Then
            m_oCompiler.frAskStatement eQuery, 1, ucsTypNone, sText, lColumn
        End If
    ElseIf m_oSession.State = ucsSesStopped And pvGetNumber(3) < m_oSession.FrameCount Then
        m_oSession.frAskStatement eQuery, pvGetNumber(3), sText, lColumn
    End If
End Sub

'--- the program has the answer already, if the text is the one that was compiled
Private Function pvAskNotes(sText As String) As Boolean
    Dim lFile           As Long
    Dim eQuery          As UcsQueryEnum

    If m_aFields(1) = "describe" Or m_aFields(1) = "uses" Then
        eQuery = IIf(m_aFields(1) = "uses", ucsQryUses, ucsQryUse)
        If pvHasSession() Then
            lFile = pvFindSessionFile(m_aFields(2))
            If lFile > 0 Then
                pvAskNotes = m_oSession.frAskNotes(eQuery, lFile, pvGetNumber(3), pvGetNumber(4), sText)
            End If
        ElseIf Not pvGetCompiler() Is Nothing Then
            If eQuery = ucsQryUse Or m_sCompiled = m_sFile Then
                pvAskNotes = pvAskKept(eQuery, sText)
            End If
        End If
        If Not pvAskNotes And eQuery = ucsQryUses And LenB(sText) = 0 And Not pvHasSession() And LenB(m_sFile) <> 0 Then
            '--- in the whole program, so all of it has to be new
            pvCompile
            pvAskNotes = pvAskKept(eQuery, sText)
        End If
    End If
    If pvAskNotes Then
        If m_aFields(1) = "uses" Then
            pvAnswerUses
        Else
            pvAnswerDescription
        End If
    End If
End Function

Private Function pvAskKept(ByVal eQuery As UcsQueryEnum, sText As String) As Boolean
    m_oCompiler.frClearTexts
    pvAddTexts m_oCompiler
    pvAskKept = m_oCompiler.frAskSame(eQuery, m_aFields(2), pvGetNumber(3), pvGetNumber(4), sText)
End Function

'--- first the program that was compiled already is asked. A file that it does not have is compiled alone
Private Sub pvAskCompiler(ByVal eQuery As UcsQueryEnum, sText As String, ByVal lColumn As Long, Optional ByVal IsStatement As Boolean)
    Dim oCompiler       As cCompiler

    If eQuery = ucsQryNone Then
        StartQuery eQuery, m_aFields(2), pvGetNumber(3), lColumn
        Exit Sub
    ElseIf eQuery <> ucsQryUses Then
        If pvAskChanged(eQuery, sText, lColumn, IsStatement) Then
            Exit Sub
        End If
    End If
    StartQuery eQuery, m_aFields(2), pvGetNumber(3), lColumn
    Set oCompiler = New cCompiler
    oCompiler.frAddText m_aFields(2), sText
    pvAddTexts oCompiler
    oCompiler.CompileFile m_sFile
    If Not HasQueryFile() Then
        Set oCompiler = New cCompiler
        oCompiler.frAddText m_aFields(2), sText
        pvAddTexts oCompiler
        oCompiler.CompileFile m_aFields(2)
    End If
    EndQuery
End Sub

'--- False if the declarations of the program have changed and it is not large, so it can be compiled as it is now
Private Function pvAskChanged(ByVal eQuery As UcsQueryEnum, sText As String, ByVal lColumn As Long, ByVal bStatement As Boolean) As Boolean
    Dim oCompiler       As cCompiler
    Dim aFiles()        As String
    Dim sPath           As String
    Dim sFile           As String
    Dim lIdx            As Long

    If pvHasSession() Then
        If pvFindSessionFile(m_aFields(2)) > 0 Then
            pvAskChanged = m_oSession.frKeepCompiler().frAskChanged(eQuery, m_aFields(2), sText, pvGetNumber(3), lColumn, bStatement, True)
        End If
        Exit Function
    End If
    Set oCompiler = pvGetCompiler()
    If LenB(m_sFile) <> 0 And Not m_bCompiled And (oCompiler Is Nothing Or m_sCompiled <> m_sFile) Then
        pvCompile
        Set oCompiler = m_oCompiler
    End If
    sFile = m_aFields(2)
    If LenB(m_sFile) <> 0 Then
        If m_sCompiled = m_sFile And Not oCompiler Is Nothing Then
            oCompiler.frGetFiles aFiles
        Else
            aFiles = m_aDiagFiles
        End If
        sPath = GetFullPath(sFile)
        For lIdx = 1 To UBound(aFiles)
            If StrComp(GetFullPath(aFiles(lIdx)), sPath, vbTextCompare) = 0 Then
                sFile = m_sFile
                Exit For
            End If
        Next
    End If
    If oCompiler Is Nothing Or m_sCompiled <> sFile Then
        pvKeepFile sFile
        Set oCompiler = m_oCompiler
    End If
    oCompiler.frClearTexts
    pvAddTexts oCompiler
    pvAskChanged = oCompiler.frAskChanged(eQuery, m_aFields(2), sText, pvGetNumber(3), lColumn, bStatement, pvIsLarge())
End Function
Private Sub pvAnswerNames(ByVal lStart As Long)
    Dim aNames()        As UcsNameItem
    Dim lCount          As Long
    Dim lIdx            As Long

    GetQueryNames aNames, lCount
    m_cAnswer.Add lStart
    m_cAnswer.Add lCount
    For lIdx = 1 To lCount
        m_cAnswer.Add aNames(lIdx).Kind
        m_cAnswer.Add aNames(lIdx).Name
    Next
    pvSendLine
End Sub

Private Sub pvAnswerDescription()
    Dim aPlaces()       As UcsPlace
    Dim lCount          As Long
    Dim sText           As String

    GetQueryPlaces aPlaces, lCount, sText
    m_cAnswer.Add sText
    If lCount > 0 Then
        pvAddPlace aPlaces(1)
    End If
    pvSendLine
End Sub

Private Sub pvAnswerLibraryPlace()
    Dim sType           As String
    Dim sMember         As String

    GetQueryLibraryPlace sType, sMember
    m_cAnswer.Add sType
    m_cAnswer.Add sMember
    pvSendLine
End Sub

Private Sub pvAnswerUses()
    Dim aPlaces()       As UcsPlace
    Dim lCount          As Long
    Dim sText           As String
    Dim lIdx            As Long

    GetQueryPlaces aPlaces, lCount, sText
    m_cAnswer.Add sText
    m_cAnswer.Add lCount
    For lIdx = 1 To lCount
        pvAddPlace aPlaces(lIdx)
    Next
    pvSendLine
End Sub

Private Sub pvAddPlace(uPlace As UcsPlace)
    m_cAnswer.Add uPlace.File
    m_cAnswer.Add uPlace.Line
    m_cAnswer.Add uPlace.Column
    m_cAnswer.Add uPlace.Size
End Sub

'--- type libraries of the program that was compiled last

Private Sub pvHandleLibraries()
    Dim aItems()        As UcsBrowserItem
    Dim lCount          As Long
    Dim lIdx            As Long

    Select Case m_aFields(1)
    Case "libraries"
        ListBrowserLibraries aItems, lCount
    Case "types"
        ListBrowserTypes m_aFields(2), aItems, lCount
    Case "members"
        ListBrowserMembers m_aFields(2), m_aFields(3), aItems, lCount
    Case "search"
        If FindBrowserText(m_aFields(2), m_aFields(3), m_aFields(4), m_aFields(5), m_aFields(6)) Then
            m_cAnswer.Add m_aFields(4)
            m_cAnswer.Add m_aFields(5)
            m_cAnswer.Add m_aFields(6)
        End If
        pvSendLine
        Exit Sub
    End Select
    m_cAnswer.Add lCount
    For lIdx = 1 To lCount
        m_cAnswer.Add aItems(lIdx).Kind
        m_cAnswer.Add aItems(lIdx).Name
        m_cAnswer.Add aItems(lIdx).Text
        m_cAnswer.Add aItems(lIdx).Help
        m_cAnswer.Add Abs(aItems(lIdx).IsHidden)
    Next
    pvSendLine
End Sub

'--- running

Private Sub pvHandleRun()
    Dim lDepth          As Long

    Select Case m_aFields(1)
    Case "quit"
        m_bQuit = True
        If pvIsRunning() Then
            m_oSession.EndProgram
        End If
        pvSendLine
    Case "pause"
        If pvIsRunning() Then
            m_bGoesOn = False
            m_oSession.PauseProgram
        End If
        pvSendLine
    Case "end"
        If Not pvHasSession() Then
            pvSendError STR_ERR_NO_PROGRAM
            Exit Sub
        End If
        pvSendLine
        If pvIsRunning() Then
            m_oSession.EndProgram
        ElseIf pvHasSession() Then
            m_oSession.EndProgram
            pvReportState
        End If
    Case "start"
        pvStartProgram
    Case "next"
        If pvIsStopped() Then
            lDepth = m_oSession.FindCall(pvGetNumber(3), File:=pvFindSessionFile(m_aFields(2)), Depth:=pvGetNumber(4))
            If lDepth < 0 Then
                pvSendError STR_ERR_NO_STATEMENT
            ElseIf Not m_oSession.SetNextLine(pvGetNumber(3), Depth:=lDepth) Then
                pvSendError STR_ERR_OUTSIDE
            Else
                m_lItems = 0
                pvSendLine
                pvReportState
            End If
        End If
    Case "handler"
        If pvIsStopped() Then
            pvSendLine
            m_bRuns = True
            m_lItems = 0
            m_oSession.HandleError
            pvEndRun
        End If
    Case "go"
        If pvIsStopped() Then
            If m_aFields(5) = "first" Then
                '--- a breakpoint on the first statement stops too
                m_oSession.ReenterStatement
            End If
            pvContinue pvGetNumber(2), m_aFields(3), pvGetNumber(4)
        End If
    End Select
End Sub

'--- it stops at the first statement and has no breakpoints yet
Private Sub pvStartProgram()
    Dim oOld            As cDebugSession
    Dim oCompiler       As cCompiler
    Dim sText           As String
    Dim lIdx            As Long
    Dim lLine           As Long
    Dim lFile           As Long
    Dim sCondition      As String
    Dim lHits           As Long
    Dim sLog            As String

    lIdx = pvFindText(m_sFile)
    If lIdx > 0 Then
        sText = m_aTexts(lIdx).Text
    ElseIf Not ReadSourceFile(m_sFile, sText) Then
        pvSendError Replace(GetErrorText(ucsErrCannotRead), "%1", m_sFile)
        Exit Sub
    End If
    g_sProgramFile = GetFullPath(m_sFile)
    g_sCommand = m_aFields(2)
    Set oOld = m_oSession
    pvEndSession
    Set oCompiler = pvGetCompiler()
    Set m_oSession = New cDebugSession
    If Not oCompiler Is Nothing Then
        oCompiler.frClearTexts
        pvAddTexts oCompiler
        If oCompiler.frIsCurrent(m_sFile) Then
            m_oSession.frUseCompiler oCompiler
        End If
    End If
    m_sDebugged = m_sFile
    m_oSession.PausesByKey = False
    For lIdx = 1 To m_lTexts
        m_oSession.frAddText m_aTexts(lIdx).File, m_aTexts(lIdx).Text
    Next
    pvStartProgress
    m_oSession.StartSession m_sFile, sText, Inline:=(m_aFields(3) = "inline"), Windowed:=m_bWindowed
    EndProgress
    If m_oSession.State = ucsSesStopped And Not oOld Is Nothing Then
        m_oSession.frCopySettings oOld
        For lIdx = m_oSession.frGetBreakCount() To 1 Step -1
            m_oSession.frGetBreak lIdx, lLine, lFile, sCondition, lHits, sLog
            m_oSession.ToggleBreakpoint lLine, File:=lFile
        Next
        For lIdx = 1 To oOld.WatchCount
            m_oSession.AddWatch 0, oOld.GetWatchText(lIdx), sText
        Next
    End If
    m_oSession.frGetDiagnostics m_uDiags
    If m_oSession.State = ucsSesStopped Or m_oSession.State = ucsSesEnded Then
        pvSendLine
        pvReportState
    ElseIf m_uDiags.Count > 0 Then
        lFile = m_uDiags.Items(1).File
        pvSendError m_oSession.FileName(lFile) & ", line " & m_uDiags.Items(1).Line & ": " & m_uDiags.Items(1).Text
    Else
        pvSendError "Cannot start the program"
    End If
End Sub

Private Sub pvEndSession()
    If Not m_oSession Is Nothing Then
        m_oSession.EndSession
    End If
End Sub

'--- ByVal, because the fields change when a command comes while the program runs
Private Sub pvContinue(ByVal eMode As UcsRunModeEnum, ByVal sFile As String, ByVal lLine As Long)
    Dim lFile           As Long

    If lLine > 0 Then
        lFile = pvFindSessionFile(sFile)
        If lFile = 0 Then
            pvSendError STR_ERR_NO_FILE
            Exit Sub
        ElseIf Not m_oSession.HasStatement(lLine, File:=lFile) Then
            pvSendError STR_ERR_NO_LINE
            Exit Sub
        End If
    End If
    If Not m_cAnswer Is Nothing Then
        pvSendLine
        pvSendEvent "running"
    End If
    m_bRuns = True
    m_lItems = 0
    m_oSession.ContinueProgram eMode, UntilLine:=lLine, UntilFile:=lFile
    pvEndRun
End Sub

Private Sub pvEndRun()
    m_bRuns = False
    m_bWaits = False
    If Not m_oSession.IsEvaluated Then
        '--- otherwise the program is where it was before the Immediate pane
        pvReportState
    End If
End Sub

Private Sub pvReportState()
    Dim cLine           As Collection
    Dim lIdx            As Long

    pvFlushPrinted
    pvSendNotes
    If pvIsPausedToGoOn() Then
        Exit Sub
    End If
    Set cLine = New Collection
    cLine.Add "0"
    Select Case m_oSession.State
    Case ucsSesStopped
        cLine.Add "stopped"
        cLine.Add Split("none ended error broken breakpoint step pause change", " ")(m_oSession.Reason)
        cLine.Add m_oSession.ErrorNumber
        cLine.Add m_oSession.ErrorText
        cLine.Add Abs(m_oSession.HasErrorHandler)
        pvAddFrames cLine
        cLine.Add m_oSession.ChangeCount
        For lIdx = 1 To m_oSession.ChangeCount
            cLine.Add m_oSession.GetChangeText(lIdx)
        Next
    Case ucsSesEnded
        cLine.Add "ended"
        cLine.Add m_oSession.ExitCode
    Case Else
        cLine.Add "lost"
    End Select
    pvWriteLine cLine
End Sub

Private Sub pvAddFrames(cLine As Collection)
    Dim lIdx            As Long

    cLine.Add m_oSession.FrameCount
    For lIdx = 0 To m_oSession.FrameCount - 1
        cLine.Add m_oSession.FrameName(lIdx)
        cLine.Add m_oSession.FileName(m_oSession.FrameFile(lIdx))
        cLine.Add m_oSession.FrameLine(lIdx)
    Next
End Sub

Private Sub pvSendNotes()
    Dim cNotes          As Collection
    Dim vElem           As Variant

    Set cNotes = m_oSession.GetNotes()
    For Each vElem In cNotes
        pvSendEvent "note", Text:=CStr(vElem)
    Next
End Sub

Private Sub pvFlushPrinted()
    Dim sText           As String

    sText = m_oSession.PrintedText
    If LenB(sText) <> 0 Then
        pvSendEvent "printed", Text:=sText
    End If
End Sub

'--- values

Private Sub pvHandleValues()
    Dim lDepth          As Long
    Dim sNumber         As String
    Dim uList           As UcsInspectList
    Dim uParent         As UcsInspectItem
    Dim sText           As String
    Dim sResult         As String
    Dim bOk             As Boolean

    lDepth = pvGetNumber(2)
    If InStr(" eval exec immediate locals watch ", " " & m_aFields(1) & " ") > 0 Then
        If lDepth < 0 Or lDepth >= m_oSession.FrameCount Then
            pvSendError STR_ERR_NO_CALL
            Exit Sub
        End If
    End If
    Select Case m_aFields(1)
    Case "eval", "exec"
        sNumber = m_aFields(0)
        m_bRuns = True
        m_lItems = 0
        sText = m_aFields(3)
        bOk = m_oSession.Evaluate(lDepth, sText, sResult, IsStatement:=(m_aFields(1) = "exec"))
        m_bRuns = False
        pvFlushPrinted
        '--- other commands may have come in the meantime
        m_aFields(0) = sNumber
        pvStartAnswer sNumber
        If bOk Then
            m_cAnswer.Add sResult
            pvSendLine
        Else
            pvSendError sResult
        End If
        If m_oSession.State <> ucsSesStopped Then
            pvReportState
        End If
    Case "immediate"
        pvRunImmediate lDepth, m_aFields(3)
    Case "stack"
        pvAddFrames m_cAnswer
        pvSendLine
    Case "locals"
        m_oSession.frGetVariables lDepth, uList
        pvAnswerItems uList
    Case "globals"
        m_oSession.frGetModuleVariables uList
        pvAnswerItems uList
    Case "items"
        If lDepth >= 1 And lDepth <= m_lItems Then
            uParent = m_aItems(lDepth)
            m_oSession.frListItems uParent, uList, First:=pvGetNumber(3)
            pvAnswerItems uList
        Else
            pvSendError STR_ERR_NO_ITEM
        End If
    Case "watch"
        pvAnswerWatch lDepth
    Case "stopat"
        If LenB(m_aFields(4)) <> 0 Then
            pvRemoveStop m_aFields(3)
            pvSendLine
        ElseIf m_oSession.AddWatch(lDepth, m_aFields(3), sResult) Then
            m_cAnswer.Add sResult
            pvSendLine
        Else
            pvSendError sResult
        End If
    Case "ignore"
        If Not m_oSession Is Nothing Then
            If m_aFields(2) = "all" Then
                If LenB(m_aFields(3)) <> 0 Then
                    m_oSession.IgnoreAllErrors m_aFields(3) = "on"
                Else
                    m_oSession.IgnoreAllErrors Not m_oSession.IgnoresAllErrors
                End If
            Else
                m_oSession.ToggleIgnoredError lDepth
            End If
        End If
        pvSendLine
    End Select
End Sub

'--- a line of the Immediate pane: the answer has a value, or it is empty after a statement. ByVal, because other commands
'--- come while the program is debugged inside
Private Sub pvRunImmediate(ByVal lDepth As Long, ByVal sText As String)
    Dim sNumber         As String
    Dim lSkip           As Long
    Dim sResult         As String
    Dim bOk             As Boolean

    sNumber = m_aFields(0)
    m_bRuns = True
    m_bWasInside = False
    m_lItems = 0
    lSkip = pvGetPrintSize(sText)
    bOk = m_oSession.Evaluate(lDepth, Mid$(sText, lSkip + 1), sResult, IsStatement:=(lSkip = 0), MayStop:=True)
    If lSkip > 0 And Not bOk And Not m_oSession.WasCompiled Then
        '--- more than one value, or with ; at the end
        lSkip = 0
        bOk = m_oSession.Evaluate(lDepth, STR_PRINT & Mid$(sText, pvGetPrintSize(sText) + 1), sResult, IsStatement:=True, MayStop:=True)
    End If
    m_bRuns = False
    m_bWaits = False
    m_lItems = 0
    pvFlushPrinted
    If m_oSession.State <> ucsSesStopped Then
        If Not m_bWasInside Then
            pvReportState
        End If
    ElseIf m_bWasInside Then
        '--- back to where it was before
        pvReportState
    End If
    m_bWasInside = False
    ReDim m_aFields(0 To 8) As String
    m_aFields(0) = sNumber
    If bOk Then
        pvStartAnswer sNumber
        m_cAnswer.Add sResult
        m_cAnswer.Add Abs(lSkip > 0)
        pvSendLine
    Else
        pvSendError sResult
    End If
End Sub

'--- the characters up to the end of ? or Print, 0 for a statement
Private Function pvGetPrintSize(sText As String) As Long
    If Left$(LTrim$(sText), 1) = "?" Then
        pvGetPrintSize = InStr(sText, "?")
    ElseIf LCase$(LTrim$(sText)) Like "print *" Then
        pvGetPrintSize = InStr(1, sText, "print", vbTextCompare) + 4
    End If
End Function

Private Sub pvRemoveStop(sText As String)
    Dim lIdx            As Long

    For lIdx = m_oSession.WatchCount To 1 Step -1
        If StrComp(m_oSession.GetWatchText(lIdx), sText, vbTextCompare) = 0 Then
            m_oSession.RemoveWatch lIdx
        End If
    Next
End Sub

'--- a name under the mouse comes with the word read, and calls no functions. One that starts with a dot has the object of the
'--- With around the call, but on another line it gets what is after With there, and the answer has the whole expression
Private Sub pvAnswerWatch(ByVal lDepth As Long)
    Dim bOnlyReads      As Boolean
    Dim sText           As String
    Dim uItem           As UcsInspectItem
    Dim uList           As UcsInspectList
    Dim sError          As String

    bOnlyReads = (m_aFields(6) = "read")
    sText = m_aFields(3)
    If Left$(sText, 1) = "." And LenB(m_aFields(4)) <> 0 Then
        If Not m_oSession.frIsSameWith(lDepth, pvFindSessionFile(m_aFields(4)), pvGetNumber(5)) Then
            sText = pvAddWith(sText, pvFindSessionFile(m_aFields(4)), pvGetNumber(5))
            If Left$(sText, 1) = "." Then
                pvSendError STR_ERR_OTHER_WITH
                Exit Sub
            End If
        End If
    End If
    If Not m_oSession.frFindVariable(lDepth, sText, uItem, OnlyReads:=bOnlyReads) Then
        If Not m_oSession.frHoldValue(lDepth, sText, uItem, sError, OnlyReads:=bOnlyReads) Then
            pvSendError sError
            pvFlushPrinted
            Exit Sub
        End If
    End If
    If uItem.DataType <> ucsTypNone Then
        m_oSession.frListItems uItem, uList, First:=-1
    End If
    If uList.Count = 0 Then
        '--- only a text
        ReDim uList.Items(1 To 1) As UcsInspectItem
        uList.Items(1) = uItem
        uList.Count = 1
        uList.Total = 1
    ElseIf LenB(uItem.TypeName) <> 0 Then
        uList.Items(1).TypeName = uItem.TypeName
    End If
    uList.Items(1).Name = sText
    pvAnswerItems uList
    pvFlushPrinted
End Sub

'--- still with a dot at the start when there is no such object
Private Function pvAddWith(ByVal sText As String, ByVal lFile As Long, ByVal lLine As Long) As String
    Dim aLines()        As String
    Dim sWith           As String

    If lFile > 0 Then
        SplitLines m_oSession.SourceText(File:=lFile), aLines
        Do While Left$(sText, 1) = "."
            sWith = FindWithExpression(aLines, lLine)
            If LenB(sWith) = 0 Then
                Exit Do
            End If
            sText = sWith & sText
        Loop
    End If
    pvAddWith = sText
End Function

Private Sub pvAnswerItems(uList As UcsInspectList)
    Dim lIdx            As Long

    m_cAnswer.Add uList.Total
    m_cAnswer.Add uList.Count
    For lIdx = 1 To uList.Count
        With uList.Items(lIdx)
            m_cAnswer.Add .Name
            m_cAnswer.Add .TypeName
            m_cAnswer.Add .Text
            m_cAnswer.Add IIf(.HasItems, m_lItems + 1, 0)
            If .HasItems Then
                m_lItems = m_lItems + 1
                ReDim Preserve m_aItems(1 To m_lItems + m_lItems \ 2) As UcsInspectItem
                m_aItems(m_lItems) = uList.Items(lIdx)
            End If
        End With
    Next
    pvSendLine
End Sub

'--- state

Private Function pvHasSession() As Boolean
    If Not m_oSession Is Nothing Then
        pvHasSession = (m_oSession.State = ucsSesStopped Or m_oSession.State = ucsSesRunning)
    End If
End Function

Private Function pvIsRunning() As Boolean
    If Not m_oSession Is Nothing Then
        pvIsRunning = (m_oSession.State = ucsSesRunning)
    End If
End Function

'--- otherwise the answer is an error
Private Function pvIsStopped() As Boolean
    If pvHasSession() Then
        pvIsStopped = (m_oSession.State = ucsSesStopped)
    End If
    If Not pvIsStopped Then
        pvSendError STR_ERR_NOT_STOPPED
    End If
End Function

'--- messages

Private Function pvGetNumber(ByVal lField As Long) As Long
    If lField <= UBound(m_aFields) Then
        If IsNumeric(m_aFields(lField)) Then
            pvGetNumber = CLng(m_aFields(lField))
        End If
    End If
End Function

Private Sub pvStartAnswer(sNumber As String)
    Set m_cAnswer = New Collection
    m_cAnswer.Add sNumber
    m_cAnswer.Add "ok"
End Sub

Private Sub pvSendLine()
    pvWriteLine m_cAnswer
    Set m_cAnswer = Nothing
End Sub

Private Sub pvSendError(sText As String)
    pvStartAnswer m_aFields(0)
    m_cAnswer.Remove 2
    m_cAnswer.Add "error"
    m_cAnswer.Add sText
    pvSendLine
End Sub

'--- only for the IDE, which has a window
Private Sub pvStartProgress()
    If m_hWnd <> 0 Then
        StartProgress m_hWnd
    End If
End Sub

Private Sub pvSendEvent(sEvent As String, Optional Text As String)
    Dim cLine           As Collection

    Set cLine = New Collection
    cLine.Add "0"
    cLine.Add sEvent
    If LenB(Text) <> 0 Then
        cLine.Add Text
    End If
    pvWriteLine cLine
End Sub

Private Sub pvWriteLine(cLine As Collection)
    Dim aParts()        As String
    Dim vElem           As Variant
    Dim lIdx            As Long

    ReDim aParts(0 To cLine.Count - 1) As String
    For Each vElem In cLine
        aParts(lIdx) = EscapeField(CStr(vElem))
        lIdx = lIdx + 1
    Next
    WriteOutput Join(aParts, vbTab) & vbCrLf
    If m_hWnd <> 0 Then
        Call PostMessage(m_hWnd, WM_APP, 0, 0)
    End If
End Sub

'=========================================================================
' Control events
'=========================================================================

'--- a procedure called by the Immediate pane has stopped. It is debugged with the same commands until it has ended
Private Sub m_oSession_StoppedInside()
    Dim sLine           As String
    Dim sCommand        As String

    m_bRuns = False
    m_bWaits = False
    pvReportState
    Do While m_oSession.State = ucsSesStopped And Not m_oSession.IsEvaluated
        If m_bQuit Then
            m_oSession.EndProgram
        ElseIf Not pvTakeLine(sLine) Then
            m_bQuit = True
        Else
            sCommand = Split(sLine & vbTab & vbTab, vbTab)(1)
            If sCommand = "start" Or sCommand = "open" Then
                '--- for another session, after this one is not in use any more
                If m_cQueue.Count > 0 Then
                    m_cQueue.Add sLine, Before:=1
                Else
                    m_cQueue.Add sLine
                End If
                m_oSession.EndProgram
            Else
                pvHandleLine sLine
            End If
        End If
    Loop
    m_bRuns = True
    m_bWasInside = True
End Sub

'--- while the program runs. What has to wait for it is done when it stops, the commands in STR_PAUSING need only a
'--- short pause
Private Sub m_oSession_Waiting()
    Dim sLine           As String
    Dim sCommand        As String

    If Not m_bRuns Then
        Exit Sub
    End If
    pvFlushPrinted
    Do While Not m_bWaits
        If Not HasInputLine() Then
            Exit Do
        End If
        If Not ReadInputLine(sLine) Then
            '--- the IDE is gone
            m_bQuit = True
            m_oSession.EndProgram
            Exit Do
        End If
        sCommand = " " & Split(sLine & vbTab & vbTab, vbTab)(1) & " "
        If InStr(STR_AT_ONCE, sCommand) > 0 Then
            pvHandleLine sLine
        Else
            If InStr(STR_PAUSING, sCommand) > 0 Then
                m_bGoesOn = True
                m_oSession.PauseProgram
            End If
            m_cQueue.Add sLine
        End If
    Loop
End Sub
