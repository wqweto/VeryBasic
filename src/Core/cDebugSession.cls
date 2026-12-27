VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cDebugSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' VeryBasic
'
' Debug client. Keeps the source text, starts the program in its own
' process, controls it and brings every edit into the running program
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsSessionStateEnum
    ucsSesNone = 0
    ucsSesStopped
    ucsSesEnded
    ucsSesLost
End Enum

'=========================================================================
' API
'=========================================================================

Private Const WAIT_OBJECT_0                 As Long = 0
Private Const INVALID_HANDLE_VALUE          As Long = -1
'--- for CreateProcess
Private Const CREATE_SUSPENDED              As Long = &H4
Private Const CREATE_NEW_CONSOLE            As Long = &H10
Private Const STARTF_USESTDHANDLES          As Long = &H100
'--- for GetStdHandle
Private Const STD_OUTPUT_HANDLE             As Long = -11
Private Const STD_ERROR_HANDLE              As Long = -12
'--- for CreateNamedPipe
Private Const PIPE_ACCESS_DUPLEX            As Long = 3
Private Const FILE_FLAG_FIRST_PIPE_INSTANCE As Long = &H80000
'--- for CreateFileMapping
Private Const PAGE_READWRITE                As Long = &H4
Private Const FILE_MAP_WRITE                As Long = 2
'--- for SetInformationJobObject
Private Const JobObjectExtendedLimitInformation As Long = 9
Private Const JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE As Long = &H2000

Private Declare Function AssignProcessToJobObject Lib "kernel32" (ByVal hJob As LongPtr, ByVal hProcess As LongPtr) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function CreateFileMapping Lib "kernel32" Alias "CreateFileMappingW" (ByVal hFile As LongPtr, ByVal lpAttributes As LongPtr, ByVal flProtect As Long, ByVal dwMaximumSizeHigh As Long, ByVal dwMaximumSizeLow As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function CreateJobObject Lib "kernel32" Alias "CreateJobObjectW" (ByVal lpJobAttributes As LongPtr, ByVal lpName As LongPtr) As LongPtr
Private Declare Function CreateNamedPipe Lib "kernel32" Alias "CreateNamedPipeW" (ByVal lpName As LongPtr, ByVal dwOpenMode As Long, ByVal dwPipeMode As Long, ByVal nMaxInstances As Long, ByVal nOutBufferSize As Long, ByVal nInBufferSize As Long, ByVal nDefaultTimeOut As Long, ByVal lpSecurityAttributes As LongPtr) As LongPtr
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessW" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Function GetModuleFileName Lib "kernel32" Alias "GetModuleFileNameW" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As Long) As LongPtr
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBufferSize As Long, ByVal lpBytesRead As LongPtr, lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As LongPtr) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare Function ResumeThread Lib "kernel32" (ByVal hThread As LongPtr) As Long
Private Declare Function SetInformationJobObject Lib "kernel32" (ByVal hJob As LongPtr, ByVal JobObjectInfoClass As Long, ByVal lpJobObjectInfo As LongPtr, ByVal cbJobObjectInfoLength As Long) As Long
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As LongPtr) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long

Private Type STARTUPINFO
    cb                  As Long
    lpReserved          As LongPtr
    lpDesktop           As LongPtr
    lpTitle             As LongPtr
    dwX                 As Long
    dwY                 As Long
    dwXSize             As Long
    dwYSize             As Long
    dwXCountChars       As Long
    dwYCountChars       As Long
    dwFillAttribute     As Long
    dwFlags             As Long
    wShowWindow         As Integer
    cbReserved2         As Integer
    lpReserved2         As LongPtr
    hStdInput           As LongPtr
    hStdOutput          As LongPtr
    hStdError           As LongPtr
End Type

Private Type PROCESS_INFORMATION
    hProcess            As LongPtr
    hThread             As LongPtr
    dwProcessId         As Long
    dwThreadId          As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_EVALUATE              As String = "Veb__Immediate"
Private Const LNG_ROLE_BYREF            As Long = -1
Private Const LNG_START_TIMEOUT         As Long = 15000

'--- one compiled form of a procedure. Lines says where its statements are in the current text, negative with
'--- the line before it for a deleted one. TextLines says where they were in UcsRoutineType.Text
Private Type UcsVersionType
    Procedure           As UcsProcedure
    Routine             As Long
    Lines()             As Long
    Ordinals()          As Long
    TextLines()         As Long
    IsStub              As Boolean
    IsBroken            As Boolean
    NewIndex            As Long
End Type

'--- a procedure of the source text. Callers use the version Index, Source is the last one without errors.
'--- Text has the lines of a deleted one, which continues from there if it comes back
Private Type UcsRoutineType
    Name                As String
    Index               As Long
    Source              As Long
    StartLine           As Long
    EndLine             As Long
    HasErrors           As Boolean
    IsDeleted           As Boolean
    IsReturning         As Boolean
    Fresh               As Long
    Text()              As String
End Type

Private Type UcsGlobalType
    Name                As String
    DataType            As UcsDataTypeEnum
    IsDeleted           As Boolean
End Type

Private Type UcsFrameType
    Version             As Long
    Position            As Long
End Type

'--- lists of a patch that is being built
Private Type UcsPatchType
    Globals             As UcsMessage
    GlobalCount         As Long
    Saves               As UcsMessage
    SaveCount           As Long
    Loads               As UcsMessage
    LoadCount           As Long
    Replaces            As UcsMessage
    ReplaceCount        As Long
    Broken              As UcsMessage
    BrokenCount         As Long
End Type

Private m_sFile                     As String
Private m_aLines()                  As String
Private m_uDiags                    As UcsDiagnostics
Private m_aVersions()               As UcsVersionType
Private m_lVersions                 As Long
Private m_aRoutines()               As UcsRoutineType
Private m_lRoutines                 As Long
Private m_aGlobals()                As UcsGlobalType
Private m_lGlobals                  As Long
Private m_aBreaks()                 As Long
Private m_lBreaks                   As Long
Private m_lEvaluateIndex            As Long
Private m_uPatch                    As UcsPatchType
Private m_eState                    As UcsSessionStateEnum
Private m_eReason                   As UcsStopEnum
Private m_eError                    As UcsErrorEnum
Private m_sErrorText                As String
Private m_lExitCode                 As Long
Private m_aFrames()                 As UcsFrameType
Private m_lFrames                   As Long
Private m_lFrameTotal               As Long
Private m_hPipe                     As LongPtr
Private m_hMapping                  As LongPtr
Private m_lpView                    As LongPtr
Private m_hJob                      As LongPtr
Private m_hProcess                  As LongPtr
Private m_bInline                   As Boolean

'=========================================================================
' Properties
'=========================================================================

Property Get State() As UcsSessionStateEnum
    State = m_eState
End Property

Property Get Reason() As UcsStopEnum
    Reason = m_eReason
End Property

Property Get ErrorNumber() As UcsErrorEnum
    ErrorNumber = m_eError
End Property

Property Get ErrorText() As String
    ErrorText = m_sErrorText
End Property

Property Get ExitCode() As Long
    ExitCode = m_lExitCode
End Property

Property Get LineCount() As Long
    LineCount = UBound(m_aLines)
End Property

Property Get LineText(ByVal lLine As Long) As String
    If lLine >= 1 And lLine <= UBound(m_aLines) Then
        LineText = m_aLines(lLine)
    End If
End Property

Property Get SourceText() As String
    SourceText = Join(m_aLines, vbCrLf)
End Property

'--- can be more than the frames that are available
Property Get FrameTotal() As Long
    FrameTotal = m_lFrameTotal
End Property

Property Get FrameCount() As Long
    FrameCount = m_lFrames
End Property

Property Get FrameName(ByVal lDepth As Long) As String
    FrameName = m_aRoutines(m_aVersions(m_aFrames(lDepth).Version).Routine).Name
End Property

'--- 0 if the line is no longer in the text
Property Get FrameLine(ByVal lDepth As Long) As Long
    With m_aVersions(m_aFrames(lDepth).Version)
        If Not m_aRoutines(.Routine).IsDeleted Then
            FrameLine = .Lines(FindStatement(.Procedure, m_aFrames(lDepth).Position))
        End If
    End With
    If FrameLine < 0 Then
        FrameLine = 0
    End If
End Property

'=========================================================================
' Methods
'=========================================================================

'--- the program stops at its first statement. Inline shares the console with the debugger
Public Function StartSession(sFile As String, sText As String, Optional ByVal Inline As Boolean) As Boolean
    Dim uMessage        As UcsMessage
    Dim lStart          As Long
    Dim lIdx            As Long

    m_sFile = sFile
    m_bInline = Inline
    ReDim m_aLines(1 To 1) As String
    ReDim m_aVersions(1 To 64) As UcsVersionType
    ReDim m_aRoutines(1 To 64) As UcsRoutineType
    ReDim m_aGlobals(0 To 63) As UcsGlobalType
    ReDim m_aFrames(0 To 0) As UcsFrameType
    If Not pvStartHost() Then
        m_eState = ucsSesLost
        Exit Function
    End If
    lStart = pvUpdateText(sText)
    If lStart <> 0 And m_eState = ucsSesStopped Then
        For lIdx = 1 To m_lRoutines
            If m_aRoutines(lIdx).Fresh = lStart Then
                StartMessage uMessage, ucsMsgStart
                AddLong uMessage, m_aRoutines(lIdx).Index
                pvSendCommand uMessage
                StartSession = True
                Exit Function
            End If
        Next
    End If
    If m_eState = ucsSesStopped Then
        EndSession
    End If
End Function

Public Sub EndSession()
    Dim uMessage        As UcsMessage

    If m_hPipe <> 0 Then
        If m_eState = ucsSesStopped Or m_eState = ucsSesEnded Then
            StartMessage uMessage, ucsMsgQuit
            SendPipeMessage m_hPipe, uMessage
            Call WaitForSingleObject(m_hProcess, 1000)
        End If
        Call CloseHandle(m_hPipe)
        m_hPipe = 0
    End If
    If m_hProcess <> 0 Then
        Call CloseHandle(m_hProcess)
        m_hProcess = 0
    End If
    '--- ends the program if it still runs
    If m_hJob <> 0 Then
        Call CloseHandle(m_hJob)
        m_hJob = 0
    End If
    If m_lpView <> 0 Then
        Call UnmapViewOfFile(m_lpView)
        m_lpView = 0
    End If
    If m_hMapping <> 0 Then
        Call CloseHandle(m_hMapping)
        m_hMapping = 0
    End If
    m_eState = ucsSesNone
End Sub

'--- UntilLine stops there once. Timeout in milliseconds pauses the program, as does a key
Public Sub ContinueProgram(ByVal eMode As UcsRunModeEnum, Optional ByVal UntilLine As Long, Optional ByVal Timeout As Long)
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Sub
    End If
    If UntilLine <> 0 Then
        pvSendBreakpoints UntilLine:=UntilLine
    End If
    pvSetPauseFlag False
    StartMessage uMessage, ucsMsgResume
    AddLong uMessage, eMode
    pvSendCommand uMessage, Timeout:=Timeout
    If UntilLine <> 0 And m_eState = ucsSesStopped Then
        pvSendBreakpoints
    End If
End Sub

Public Function SetNextLine(ByVal lLine As Long) As Boolean
    Dim lStatement      As Long
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Function
    End If
    lStatement = pvFindLine(m_aFrames(0).Version, lLine)
    If lStatement = 0 Then
        Exit Function
    End If
    StartMessage uMessage, ucsMsgSetStatement
    AddLong uMessage, lStatement
    pvSendCommand uMessage
    SetNextLine = True
End Function

Public Function HasBreakpoint(ByVal lLine As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx) = lLine Then
            HasBreakpoint = True
            Exit Function
        End If
    Next
End Function

'--- returns False if there is no statement on the line, unless Force is used
Public Function ToggleBreakpoint(ByVal lLine As Long, Optional ByVal Force As Boolean) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx) = lLine Then
            m_aBreaks(lIdx) = m_aBreaks(m_lBreaks)
            m_lBreaks = m_lBreaks - 1
            pvSendBreakpoints
            ToggleBreakpoint = True
            Exit Function
        End If
    Next
    If Not HasStatement(lLine) And Not Force Then
        Exit Function
    End If
    m_lBreaks = m_lBreaks + 1
    ReDim Preserve m_aBreaks(1 To m_lBreaks) As Long
    m_aBreaks(m_lBreaks) = lLine
    pvSendBreakpoints
    ToggleBreakpoint = True
End Function

Public Function HasStatement(ByVal lLine As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lRoutines
        If Not m_aRoutines(lIdx).IsDeleted Then
            If m_aRoutines(lIdx).Source <> 0 Then
                If pvFindLine(m_aRoutines(lIdx).Source, lLine) <> 0 Then
                    HasStatement = True
                    Exit Function
                End If
            End If
        End If
    Next
End Function

'--- lines of text such as "lValue As Long = 5"
Public Function GetLocals(ByVal lDepth As Long) As Collection
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long
    Dim sValue          As String

    Set GetLocals = New Collection
    StartMessage uMessage, ucsMsgGetLocals
    AddLong uMessage, lDepth
    If Not pvSendCommand(uMessage) Then
        Exit Function
    End If
    With m_aVersions(m_aFrames(lDepth).Version).Procedure
        For lIdx = 0 To ReadLong(uMessage) - 1
            sValue = ReadText(uMessage)
            If LenB(.Locals(lIdx).Name) <> 0 Then
                GetLocals.Add .Locals(lIdx).Name & " As " & GetTypeText(.Locals(lIdx).DataType) & " = " & sValue
            End If
        Next
    End With
End Function

Public Function GetGlobals() As Collection
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long
    Dim sValue          As String

    Set GetGlobals = New Collection
    StartMessage uMessage, ucsMsgGetGlobals
    If Not pvSendCommand(uMessage) Then
        Exit Function
    End If
    For lIdx = 0 To ReadLong(uMessage) - 1
        sValue = ReadText(uMessage)
        If Not m_aGlobals(lIdx).IsDeleted Then
            GetGlobals.Add m_aGlobals(lIdx).Name & " As " & GetTypeText(m_aGlobals(lIdx).DataType) & " = " & sValue
        End If
    Next
End Function

'--- an expression or a statement, with the variables of a frame. On failure the result is the error
Public Function Evaluate(ByVal lDepth As Long, sText As String, Result As String, Optional ByVal IsStatement As Boolean) As Boolean
    Dim oCompiler       As cCompiler
    Dim aSlots()        As Long
    Dim sSource         As String
    Dim uProgram        As UcsProgram
    Dim uProcedure      As UcsProcedure
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long

    sSource = pvBuildEvaluate(lDepth, sText, IsStatement, aSlots)
    Set oCompiler = New cCompiler
    oCompiler.CompileText m_sFile, SourceText & vbCrLf & sSource, Debugging:=True
    oCompiler.frGetProgram uProgram
    For lIdx = 1 To uProgram.ProcedureCount
        If uProgram.Procedures(lIdx).Name = STR_EVALUATE Then
            uProcedure = uProgram.Procedures(lIdx)
        End If
    Next
    If uProcedure.CodeSize = 0 Or uProcedure.HasErrors Then
        Result = pvFindEvaluateError(oCompiler)
        Exit Function
    End If
    pvRenumberCalls uProcedure, uProgram
    If m_lEvaluateIndex = 0 Then
        m_lEvaluateIndex = pvAddVersion()
    End If
    StartMessage uMessage, ucsMsgEvaluate
    AddLong uMessage, lDepth
    AddLong uMessage, m_lEvaluateIndex
    AddProcedure uMessage, uProcedure
    pvAddMap uMessage, aSlots, 0, uProcedure.ParamCount
    pvSetPauseFlag False
    If Not pvSendCommand(uMessage) Then
        Result = "The program has ended"
        Exit Function
    End If
    Select Case ReadLong(uMessage)
    Case ucsStpEnded
        lIdx = ReadLong(uMessage)
        Result = ReadText(uMessage)
        Result = ReadText(uMessage)
        Evaluate = True
    Case ucsStpError
        lIdx = ReadLong(uMessage)
        Result = ReadText(uMessage)
    Case ucsStpBroken
        Result = "A called procedure has errors"
    Case Else
        Result = "Interrupted"
    End Select
End Function

'--- brings a new text into the program. Errors are in frGetDiagnostics, the program keeps running without them
Public Sub ApplyText(sText As String)
    pvUpdateText sText
End Sub

Friend Sub frGetDiagnostics(uDiags As UcsDiagnostics)
    uDiags = m_uDiags
End Sub

'--- process and messages

Private Function pvStartHost() As Boolean
    Dim sName           As String
    Dim cyNow           As Currency
    Dim sExe            As String
    Dim sCommand        As String
    Dim uStartup        As STARTUPINFO
    Dim uProcess        As PROCESS_INFORMATION
    Dim lFlags          As Long
    Dim uMessage        As UcsMessage

    Call QueryPerformanceCounter(cyNow)
    sName = "VeryBasic-" & Hex$(GetCurrentProcessId()) & "-" & Replace(Replace(CStr(cyNow), ".", vbNullString), ",", vbNullString)
    m_hPipe = CreateNamedPipe(StrPtr(STR_PIPE_PREFIX & sName), PIPE_ACCESS_DUPLEX Or FILE_FLAG_FIRST_PIPE_INSTANCE, 0, 1, 65536, 65536, 0, 0)
    m_hMapping = CreateFileMapping(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, 4096, StrPtr(sName))
    If m_hPipe = INVALID_HANDLE_VALUE Or m_hMapping = 0 Then
        m_hPipe = 0
        Exit Function
    End If
    m_lpView = MapViewOfFile(m_hMapping, FILE_MAP_WRITE, 0, 0, 4)
    sExe = String$(1024, 0)
    sExe = Left$(sExe, GetModuleFileName(0, StrPtr(sExe), Len(sExe)))
    sCommand = """" & sExe & """ host " & sName
    uStartup.cb = LenB(uStartup)
    lFlags = CREATE_SUSPENDED Or CREATE_NEW_CONSOLE
    If m_bInline Then
        '--- the input belongs to the debugger
        lFlags = CREATE_SUSPENDED
        uStartup.dwFlags = STARTF_USESTDHANDLES
        uStartup.hStdOutput = GetStdHandle(STD_OUTPUT_HANDLE)
        uStartup.hStdError = GetStdHandle(STD_ERROR_HANDLE)
    End If
    If CreateProcess(StrPtr(sExe), StrPtr(sCommand), 0, 0, Abs(m_bInline), lFlags, 0, 0, uStartup, uProcess) = 0 Then
        Exit Function
    End If
    m_hProcess = uProcess.hProcess
    pvAssignJob
    Call ResumeThread(uProcess.hThread)
    Call CloseHandle(uProcess.hThread)
    If pvWaitMessage(LNG_START_TIMEOUT) Then
        If ReceivePipeMessage(m_hPipe, uMessage) Then
            If ReadLong(uMessage) = ucsMsgHello And ReadLong(uMessage) = LNG_PROTOCOL_VERSION Then
                pvStartHost = (ReadLong(uMessage) = LNG_BYTECODE_FORMAT)
            End If
        End If
    End If
    If pvStartHost Then
        m_eState = ucsSesStopped
    End If
End Function

'--- the program ends together with the debugger. Before Windows 8 this can fail inside another job
Private Sub pvAssignJob()
    Dim aLimits(0 To 27) As Long

    m_hJob = CreateJobObject(0, 0)
    If m_hJob <> 0 Then
        aLimits(4) = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        Call SetInformationJobObject(m_hJob, JobObjectExtendedLimitInformation, VarPtr(aLimits(0)), 112)
        Call AssignProcessToJobObject(m_hJob, m_hProcess)
    End If
End Sub

Private Sub pvSetPauseFlag(ByVal bPause As Boolean)
    Dim bytValue        As Byte

    bytValue = Abs(bPause)
    Call CopyMemory(m_lpView, VarPtr(bytValue), 1)
End Sub

'--- waits until there is something to read, returns False on timeout or when the process is gone
Private Function pvWaitMessage(ByVal lTimeout As Long, Optional ByVal PauseByKey As Boolean) As Boolean
    Dim cyFrequency     As Currency
    Dim cyStart         As Currency
    Dim lAvailable      As Long
    Dim cyNow           As Currency
    Dim lSpins          As Long
    Dim bExited         As Boolean

    Call QueryPerformanceFrequency(cyFrequency)
    Call QueryPerformanceCounter(cyStart)
    Do
        If PeekNamedPipe(m_hPipe, 0, 0, 0, lAvailable, 0) <> 0 Then
            If lAvailable > 0 Then
                pvWaitMessage = True
                Exit Do
            End If
        End If
        If bExited Then
            Exit Do
        End If
        '--- looks once more after the exit for a last message
        bExited = (WaitForSingleObject(m_hProcess, Abs(lSpins > 100)) = WAIT_OBJECT_0)
        lSpins = lSpins + 1
        If lTimeout > 0 Then
            Call QueryPerformanceCounter(cyNow)
            If (cyNow - cyStart) / cyFrequency * 1000 > lTimeout Then
                Exit Do
            End If
        End If
        If PauseByKey And lSpins > 100 Then
            If HasConsoleKey() Then
                pvSetPauseFlag True
            End If
        End If
    Loop
End Function

'--- sends a command and waits for the answer, which replaces it
Private Function pvSendCommand(uMessage As UcsMessage, Optional ByVal Timeout As Long) As Boolean
    Dim bReady          As Boolean

    If m_eState <> ucsSesStopped Then
        Exit Function
    End If
    If SendPipeMessage(m_hPipe, uMessage) Then
        If Timeout > 0 Then
            bReady = pvWaitMessage(Timeout)
            If Not bReady Then
                pvSetPauseFlag True
            End If
        End If
        If Not bReady Then
            bReady = pvWaitMessage(0, PauseByKey:=Not m_bInline)
        End If
        If bReady Then
            bReady = ReceivePipeMessage(m_hPipe, uMessage)
        End If
    End If
    If Not bReady Then
        m_eState = ucsSesLost
        Exit Function
    End If
    pvSendCommand = True
    Select Case ReadLong(uMessage)
    Case ucsMsgStopped
        pvReadStop uMessage
    Case ucsMsgEnded
        m_eState = ucsSesEnded
        m_lExitCode = ReadLong(uMessage)
        m_lFrames = 0
        m_lFrameTotal = 0
    End Select
End Function

Private Sub pvReadStop(uMessage As UcsMessage)
    Dim eReason         As UcsStopEnum
    Dim lIdx            As Long

    eReason = ReadLong(uMessage)
    If eReason <> ucsStpNone Then
        m_eReason = eReason
    End If
    m_eError = ReadLong(uMessage)
    m_sErrorText = ReadText(uMessage)
    m_lFrameTotal = ReadLong(uMessage)
    m_lFrames = ReadLong(uMessage)
    ReDim m_aFrames(0 To m_lFrames) As UcsFrameType
    For lIdx = 0 To m_lFrames - 1
        m_aFrames(lIdx).Version = ReadLong(uMessage)
        m_aFrames(lIdx).Position = ReadLong(uMessage)
    Next
End Sub

Private Sub pvSendBreakpoints(Optional ByVal UntilLine As Long)
    Dim uList           As UcsMessage
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Sub
    End If
    ClearMessage uList
    For lIdx = 1 To m_lBreaks
        pvAddBreakpoint uList, lCount, m_aBreaks(lIdx)
    Next
    If UntilLine <> 0 Then
        pvAddBreakpoint uList, lCount, UntilLine
    End If
    StartMessage uMessage, ucsMsgSetBreakpoints
    AddLong uMessage, lCount
    AddMessage uMessage, uList
    If Not SendPipeMessage(m_hPipe, uMessage) Then
        m_eState = ucsSesLost
    End If
End Sub

Private Sub pvAddBreakpoint(uList As UcsMessage, lCount As Long, ByVal lLine As Long)
    Dim lIdx            As Long
    Dim lStatement      As Long

    For lIdx = 1 To m_lRoutines
        If Not m_aRoutines(lIdx).IsDeleted And Not m_aRoutines(lIdx).HasErrors And m_aRoutines(lIdx).Index <> 0 Then
            lStatement = pvFindLine(m_aRoutines(lIdx).Index, lLine)
            If lStatement <> 0 Then
                AddLong uList, m_aRoutines(lIdx).Index
                AddLong uList, lStatement
                lCount = lCount + 1
            End If
        End If
    Next
End Sub

Private Function pvFindLine(ByVal lVersion As Long, ByVal lLine As Long) As Long
    Dim lIdx            As Long

    If lLine <= 0 Then
        Exit Function
    End If
    With m_aVersions(lVersion)
        For lIdx = 1 To .Procedure.StatementCount
            If .Lines(lIdx) = lLine Then
                pvFindLine = lIdx
                Exit Function
            End If
        Next
    End With
End Function

'--- live editing

'--- returns the number of the start procedure in the compiled program
Private Function pvUpdateText(sText As String) As Long
    Dim aNew()          As String
    Dim aWeights()      As Long
    Dim aMap()          As Long
    Dim oCompiler       As cCompiler
    Dim uProgram        As UcsProgram
    Dim aGood()         As Boolean
    Dim lIdx            As Long

    SplitLines sText, aNew
    ReDim aMap(0 To UBound(m_aLines)) As Long
    pvGetWeights aWeights
    MapLines m_aLines, 1, UBound(m_aLines), aNew, 1, UBound(aNew), aWeights, aMap
    Set oCompiler = New cCompiler
    oCompiler.CompileText m_sFile, Join(aNew, vbCrLf), Debugging:=True
    oCompiler.frGetProgram uProgram
    oCompiler.frGetDiagnostics m_uDiags
    pvUpdateText = uProgram.StartProcedure
    pvClearPatch
    pvMatchRoutines uProgram, aNew, aWeights, aMap
    m_aLines = aNew
    pvMoveLines aMap
    pvReviveRoutines uProgram
    pvUpdateGlobals uProgram
    '--- all procedures get their numbers before the calls to them are changed
    ReDim aGood(0 To m_lRoutines) As Boolean
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).Fresh <> 0 Then
            aGood(lIdx) = pvAssignVersion(lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh))
        End If
    Next
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).Fresh <> 0 Then
            If uProgram.Procedures(m_aRoutines(lIdx).Fresh).HasErrors Then
                pvBreakRoutine lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh), aGood(lIdx)
            Else
                pvRenumberCalls uProgram.Procedures(m_aRoutines(lIdx).Fresh), uProgram
                pvReplaceRoutine lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh), aGood(lIdx)
            End If
        ElseIf m_aRoutines(lIdx).HasErrors And Not m_aRoutines(lIdx).IsDeleted Then
            pvBreakVersions lIdx
        End If
    Next
    pvSendPatch
End Function

'--- lines that matter more when it is not clear which one was kept
Private Sub pvGetWeights(aWeights() As Long)
    Dim lIdx            As Long

    ReDim aWeights(0 To UBound(m_aLines)) As Long
    For lIdx = 1 To m_lBreaks
        aWeights(m_aBreaks(lIdx)) = 1
    Next
    For lIdx = m_lFrames - 1 To 0 Step -1
        aWeights(FrameLine(lIdx)) = 2 + Abs(lIdx = 0)
    Next
End Sub

Private Sub pvClearPatch()
    Dim uEmpty          As UcsPatchType

    m_uPatch = uEmpty
    ClearMessage m_uPatch.Globals
    ClearMessage m_uPatch.Saves
    ClearMessage m_uPatch.Loads
    ClearMessage m_uPatch.Replaces
    ClearMessage m_uPatch.Broken
End Sub

Private Sub pvSendPatch()
    Dim uMessage        As UcsMessage

    StartMessage uMessage, ucsMsgPatch
    With m_uPatch
        AddLong uMessage, .GlobalCount
        AddMessage uMessage, .Globals
        AddLong uMessage, .SaveCount
        AddMessage uMessage, .Saves
        AddLong uMessage, .LoadCount
        AddMessage uMessage, .Loads
        AddLong uMessage, .ReplaceCount
        AddMessage uMessage, .Replaces
        AddLong uMessage, .BrokenCount
        AddMessage uMessage, .Broken
    End With
    pvSendCommand uMessage
    pvSendBreakpoints
End Sub

'--- finds the procedures of the old text in the new one, by name or by the line where a renamed one starts
Private Sub pvMatchRoutines(uProgram As UcsProgram, aNew() As String, aWeights() As Long, aMap() As Long)
    Dim aFound()        As Boolean
    Dim lRoutine        As Long
    Dim lFresh          As Long
    Dim lLine           As Long

    ReDim aFound(0 To uProgram.ProcedureCount) As Boolean
    For lRoutine = 1 To m_lRoutines
        m_aRoutines(lRoutine).Fresh = 0
        If Not m_aRoutines(lRoutine).IsDeleted Then
            For lFresh = 1 To uProgram.ProcedureCount
                If LCase$(uProgram.Procedures(lFresh).Name) = LCase$(m_aRoutines(lRoutine).Name) Then
                    m_aRoutines(lRoutine).Fresh = lFresh
                    aFound(lFresh) = True
                    Exit For
                End If
            Next
        End If
    Next
    For lRoutine = 1 To m_lRoutines
        If Not m_aRoutines(lRoutine).IsDeleted And m_aRoutines(lRoutine).Fresh = 0 Then
            lLine = aMap(m_aRoutines(lRoutine).StartLine)
            For lFresh = 1 To uProgram.ProcedureCount
                If Not aFound(lFresh) And lLine <> 0 And uProgram.Procedures(lFresh).StartLine = lLine Then
                    m_aRoutines(lRoutine).Fresh = lFresh
                    aFound(lFresh) = True
                    Exit For
                End If
            Next
            If m_aRoutines(lRoutine).Fresh = 0 Then
                '--- an error in its first line is not a reason to lose a procedure
                If pvHasErrorOnLine(lLine) Then
                    m_aRoutines(lRoutine).HasErrors = True
                    m_aRoutines(lRoutine).StartLine = lLine
                    m_aRoutines(lRoutine).EndLine = aMap(m_aRoutines(lRoutine).EndLine)
                Else
                    pvDeleteRoutine lRoutine
                End If
            End If
        End If
    Next
    '--- the latest one of the same name comes back
    For lRoutine = m_lRoutines To 1 Step -1
        If m_aRoutines(lRoutine).IsDeleted And m_aRoutines(lRoutine).Fresh = 0 Then
            For lFresh = 1 To uProgram.ProcedureCount
                If Not aFound(lFresh) And LCase$(uProgram.Procedures(lFresh).Name) = LCase$(m_aRoutines(lRoutine).Name) Then
                    m_aRoutines(lRoutine).Fresh = lFresh
                    aFound(lFresh) = True
                    Exit For
                End If
            Next
        End If
    Next
    For lFresh = 1 To uProgram.ProcedureCount
        If Not aFound(lFresh) And LenB(uProgram.Procedures(lFresh).Name) <> 0 Then
            If m_lRoutines = UBound(m_aRoutines) Then
                ReDim Preserve m_aRoutines(1 To 2 * m_lRoutines) As UcsRoutineType
            End If
            m_lRoutines = m_lRoutines + 1
            m_aRoutines(m_lRoutines).Fresh = lFresh
        End If
    Next
    For lRoutine = 1 To m_lRoutines
        If m_aRoutines(lRoutine).Fresh <> 0 Then
            pvUpdateRoutine m_aRoutines(lRoutine), uProgram.Procedures(m_aRoutines(lRoutine).Fresh), aNew, aWeights, aMap
        End If
    Next
End Sub

Private Sub pvUpdateRoutine(uRoutine As UcsRoutineType, uProcedure As UcsProcedure, aNew() As String, aWeights() As Long, aMap() As Long)
    If uRoutine.StartLine > 0 And uRoutine.EndLine >= uRoutine.StartLine And Not uRoutine.IsDeleted Then
        '--- a procedure that was moved keeps its lines
        If aMap(uRoutine.StartLine) <> uProcedure.StartLine Then
            MapLines m_aLines, uRoutine.StartLine, uRoutine.EndLine, aNew, uProcedure.StartLine, uProcedure.EndLine, aWeights, aMap
        End If
    End If
    uRoutine.Name = uProcedure.Name
    uRoutine.StartLine = uProcedure.StartLine
    uRoutine.EndLine = uProcedure.EndLine
End Sub

'--- keeps the text, unless this is the end of an attempt to bring the procedure back
Private Sub pvDeleteRoutine(ByVal lRoutine As Long)
    Dim lOffset         As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lLine           As Long

    With m_aRoutines(lRoutine)
        .IsDeleted = True
        If .IsReturning Then
            Exit Sub
        End If
        lOffset = .StartLine - 1
        lCount = .EndLine - lOffset
        If lOffset < 0 Or lCount < 0 Then
            lCount = 0
        End If
        ReDim .Text(0 To lCount) As String
        For lIdx = 1 To lCount
            .Text(lIdx) = m_aLines(lOffset + lIdx)
        Next
    End With
    For lIdx = 1 To m_lVersions
        If m_aVersions(lIdx).Routine = lRoutine Then
            m_aVersions(lIdx).TextLines = m_aVersions(lIdx).Lines
            For lJdx = 1 To m_aVersions(lIdx).Procedure.StatementCount
                lLine = Abs(m_aVersions(lIdx).Lines(lJdx)) - lOffset
                If lLine < 0 Or lLine > lCount Then
                    lLine = 0
                End If
                m_aVersions(lIdx).TextLines(lJdx) = lLine * Sgn(m_aVersions(lIdx).Lines(lJdx))
            Next
        End If
    Next
End Sub

'--- running calls of a deleted procedure go on in the one that took its name. While it has errors, such
'--- as the missing end when it is typed again, the lines of the old text are looked for after each edit
Private Sub pvReviveRoutines(uProgram As UcsProgram)
    Dim lRoutine        As Long
    Dim aWeights()      As Long
    Dim aMap()          As Long
    Dim lIdx            As Long
    Dim lJdx            As Long

    For lRoutine = 1 To m_lRoutines
        If (m_aRoutines(lRoutine).IsDeleted Or m_aRoutines(lRoutine).IsReturning) And m_aRoutines(lRoutine).Fresh <> 0 Then
            With m_aRoutines(lRoutine)
                .IsDeleted = False
                .IsReturning = uProgram.Procedures(.Fresh).HasErrors
                ReDim aWeights(0 To UBound(.Text)) As Long
                ReDim aMap(0 To UBound(.Text)) As Long
                aMap(0) = .StartLine
                MapLines .Text, 1, UBound(.Text), m_aLines, .StartLine, .EndLine, aWeights, aMap
                MarkDeletedLines aMap
                aMap(0) = -.StartLine
            End With
            For lIdx = 1 To m_lVersions
                If m_aVersions(lIdx).Routine = lRoutine And Not m_aVersions(lIdx).IsStub Then
                    For lJdx = 1 To m_aVersions(lIdx).Procedure.StatementCount
                        m_aVersions(lIdx).Lines(lJdx) = GetMappedLine(aMap, m_aVersions(lIdx).TextLines(lJdx))
                    Next
                End If
            Next
        End If
    Next
End Sub

Private Function pvHasErrorOnLine(ByVal lLine As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_uDiags.Count
        If m_uDiags.Items(lIdx).Line = lLine Then
            pvHasErrorOnLine = True
        End If
    Next
End Function

Private Sub pvMoveLines(aMap() As Long)
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lCount          As Long

    MarkDeletedLines aMap
    For lIdx = 1 To m_lVersions
        If pvHasLines(lIdx) Then
            For lJdx = 1 To m_aVersions(lIdx).Procedure.StatementCount
                m_aVersions(lIdx).Lines(lJdx) = GetMappedLine(aMap, m_aVersions(lIdx).Lines(lJdx))
            Next
        End If
    Next
    For lIdx = 1 To m_lBreaks
        If aMap(m_aBreaks(lIdx)) > 0 Then
            lCount = lCount + 1
            m_aBreaks(lCount) = aMap(m_aBreaks(lIdx))
        End If
    Next
    m_lBreaks = lCount
End Sub

'--- False for a deleted procedure and for the number that Evaluate uses
Private Function pvHasLines(ByVal lVersion As Long) As Boolean
    If m_aVersions(lVersion).Routine <> 0 Then
        pvHasLines = Not m_aRoutines(m_aVersions(lVersion).Routine).IsDeleted
    End If
End Function

Private Sub pvUpdateGlobals(uProgram As UcsProgram)
    Dim aKeep()         As Boolean
    Dim lFresh          As Long
    Dim lOld            As Long

    ReDim aKeep(0 To m_lGlobals + uProgram.GlobalCount) As Boolean
    For lFresh = 0 To uProgram.GlobalCount - 1
        lOld = pvFindGlobal(uProgram.Globals(lFresh).Name)
        If lOld >= 0 Then
            If uProgram.Globals(lFresh).DataType = m_aGlobals(lOld).DataType Or uProgram.Globals(lFresh).DataType = ucsTypNone Then
                aKeep(lOld) = True
            Else
                m_aGlobals(lOld).IsDeleted = True
            End If
        End If
        If uProgram.Globals(lFresh).DataType <> ucsTypNone And Not aKeep(IIf(lOld < 0, m_lGlobals, lOld)) Then
            If m_lGlobals > UBound(m_aGlobals) Then
                ReDim Preserve m_aGlobals(0 To 2 * m_lGlobals - 1) As UcsGlobalType
            End If
            m_aGlobals(m_lGlobals).Name = uProgram.Globals(lFresh).Name
            m_aGlobals(m_lGlobals).DataType = uProgram.Globals(lFresh).DataType
            aKeep(m_lGlobals) = True
            m_lGlobals = m_lGlobals + 1
            AddLong m_uPatch.Globals, uProgram.Globals(lFresh).DataType
            AddLong m_uPatch.Globals, lOld
            m_uPatch.GlobalCount = m_uPatch.GlobalCount + 1
        End If
    Next
    '--- with an error in the text a declaration may only seem to be missing
    If m_uDiags.Count = 0 Then
        For lOld = 0 To m_lGlobals - 1
            If Not aKeep(lOld) Then
                m_aGlobals(lOld).IsDeleted = True
            End If
        Next
    End If
End Sub

Private Function pvFindGlobal(sName As String) As Long
    Dim lIdx            As Long

    pvFindGlobal = -1
    For lIdx = 0 To m_lGlobals - 1
        If Not m_aGlobals(lIdx).IsDeleted And LCase$(m_aGlobals(lIdx).Name) = LCase$(sName) Then
            pvFindGlobal = lIdx
            Exit Function
        End If
    Next
End Function

Private Function pvAddVersion() As Long
    If m_lVersions = UBound(m_aVersions) Then
        ReDim Preserve m_aVersions(1 To 2 * m_lVersions) As UcsVersionType
    End If
    m_lVersions = m_lVersions + 1
    pvAddVersion = m_lVersions
End Function

'--- a procedure with other parameters or result gets a new number, because old code can still call the old one
Private Function pvAssignVersion(ByVal lRoutine As Long, uProcedure As UcsProcedure) As Boolean
    With m_aRoutines(lRoutine)
        If .Index <> 0 Then
            pvAssignVersion = pvIsSameSignature(m_aVersions(.Index).Procedure, uProcedure)
        End If
        If Not pvAssignVersion Then
            .Index = pvAddVersion()
        End If
    End With
End Function

Private Function pvIsSameSignature(uOld As UcsProcedure, uNew As UcsProcedure) As Boolean
    Dim lIdx            As Long

    If uOld.ParamCount <> uNew.ParamCount Or GetResultType(uOld) <> GetResultType(uNew) Then
        Exit Function
    End If
    For lIdx = 0 To uNew.ParamCount - 1
        If uOld.Locals(lIdx).DataType <> uNew.Locals(lIdx).DataType Or uOld.Locals(lIdx).IsByRef <> uNew.Locals(lIdx).IsByRef Then
            Exit Function
        End If
    Next
    pvIsSameSignature = True
End Function

'--- from the numbers of the compiled program to those of the session
Private Sub pvRenumberCalls(uProcedure As UcsProcedure, uProgram As UcsProgram)
    Dim lPos            As Long
    Dim lIdx            As Long

    With uProcedure
        Do While lPos < .CodeSize
            Select Case GetOpcodeOperand(.Code(lPos))
            Case ucsOpdNone
                lPos = lPos - 1
            Case ucsOpdGlobal
                .Code(lPos + 1) = pvFindGlobal(uProgram.Globals(.Code(lPos + 1)).Name)
            Case ucsOpdProc
                For lIdx = 1 To m_lRoutines
                    If Not m_aRoutines(lIdx).IsDeleted And m_aRoutines(lIdx).Name = uProgram.Procedures(.Code(lPos + 1)).Name Then
                        .Code(lPos + 1) = m_aRoutines(lIdx).Index
                        Exit For
                    End If
                Next
            End Select
            lPos = lPos + 2
        Loop
    End With
End Sub

Private Sub pvReplaceRoutine(ByVal lRoutine As Long, uProcedure As UcsProcedure, ByVal bSameNumber As Boolean)
    Dim lIndex          As Long
    Dim lSaved          As Long
    Dim lIdx            As Long

    With m_aRoutines(lRoutine)
        lIndex = .Index
        If .Source <> 0 Then
            If pvIsSameSignature(m_aVersions(.Source).Procedure, uProcedure) Then
                pvRenumberSlots .Source, uProcedure
            End If
        End If
        If bSameNumber Then
            If Not .HasErrors And pvIsSameCode(m_aVersions(lIndex).Procedure, uProcedure) Then
                pvSetVersion lIndex, lRoutine, uProcedure
                Exit Sub
            End If
            lSaved = pvAddVersion()
            m_aVersions(lSaved) = m_aVersions(lIndex)
            For lIdx = 1 To m_lVersions
                If m_aVersions(lIdx).NewIndex = lIndex Then
                    m_aVersions(lIdx).NewIndex = lSaved
                End If
            Next
            AddLong m_uPatch.Saves, lIndex
            AddLong m_uPatch.Saves, lSaved
            m_uPatch.SaveCount = m_uPatch.SaveCount + 1
        End If
        pvSetVersion lIndex, lRoutine, uProcedure
        .Source = lIndex
        .HasErrors = False
    End With
    For lIdx = 1 To m_lVersions
        If m_aVersions(lIdx).Routine = lRoutine And m_aVersions(lIdx).NewIndex = 0 And lIdx <> lIndex Then
            pvReplaceVersion lIdx, lIndex
        End If
    Next
    AddLong m_uPatch.Loads, lIndex
    AddProcedure m_uPatch.Loads, m_aVersions(lIndex).Procedure
    m_uPatch.LoadCount = m_uPatch.LoadCount + 1
End Sub

'--- calls of a procedure with errors stop, and so do the ones that are already running
Private Sub pvBreakRoutine(ByVal lRoutine As Long, uProcedure As UcsProcedure, ByVal bSameNumber As Boolean)
    Dim lIndex          As Long

    If Not bSameNumber Then
        lIndex = m_aRoutines(lRoutine).Index
        pvMakeStub uProcedure
        pvSetVersion lIndex, lRoutine, uProcedure
        m_aVersions(lIndex).IsStub = True
        AddLong m_uPatch.Loads, lIndex
        AddProcedure m_uPatch.Loads, uProcedure
        m_uPatch.LoadCount = m_uPatch.LoadCount + 1
    End If
    m_aRoutines(lRoutine).HasErrors = True
    pvBreakVersions lRoutine
End Sub

Private Sub pvBreakVersions(ByVal lRoutine As Long)
    Dim lIdx            As Long

    For lIdx = 1 To m_lVersions
        If m_aVersions(lIdx).Routine = lRoutine And m_aVersions(lIdx).NewIndex = 0 And Not m_aVersions(lIdx).IsBroken Then
            m_aVersions(lIdx).IsBroken = True
            AddLong m_uPatch.Broken, lIdx
            m_uPatch.BrokenCount = m_uPatch.BrokenCount + 1
        End If
    Next
End Sub

'--- only the parameters and one statement, which never runs
Private Sub pvMakeStub(uProcedure As UcsProcedure)
    With uProcedure
        ReDim .Code(0 To 1) As Long
        .Code(0) = ucsOpcStmt
        .Code(1) = ucsOpcRet
        .CodeSize = 2
        ReDim .Statements(1 To 1) As UcsStatement
        .Statements(1).Line = .StartLine
        .StatementCount = 1
        .ConstantCount = 0
        .LocalCount = .ParamCount
        If .ResultSlot >= 0 Then
            .LocalCount = .ParamCount + 1
        End If
        .MaxStack = 0
    End With
End Sub

Private Sub pvSetVersion(ByVal lVersion As Long, ByVal lRoutine As Long, uProcedure As UcsProcedure)
    Dim uVersion        As UcsVersionType
    Dim lIdx            As Long

    uVersion.Procedure = uProcedure
    uVersion.Routine = lRoutine
    ReDim uVersion.Lines(1 To uProcedure.StatementCount) As Long
    ReDim uVersion.Ordinals(1 To uProcedure.StatementCount) As Long
    For lIdx = 1 To uProcedure.StatementCount
        uVersion.Lines(lIdx) = uProcedure.Statements(lIdx).Line
        If lIdx > 1 Then
            If uVersion.Lines(lIdx) = uVersion.Lines(lIdx - 1) Then
                uVersion.Ordinals(lIdx) = uVersion.Ordinals(lIdx - 1) + 1
            End If
        End If
    Next
    m_aVersions(lVersion) = uVersion
End Sub

Private Function pvIsSameCode(uOld As UcsProcedure, uNew As UcsProcedure) As Boolean
    Dim lIdx            As Long

    If uOld.CodeSize <> uNew.CodeSize Or uOld.ConstantCount <> uNew.ConstantCount Or uOld.LocalCount <> uNew.LocalCount Then
        Exit Function
    End If
    For lIdx = 0 To uNew.CodeSize - 1
        If uOld.Code(lIdx) <> uNew.Code(lIdx) Then
            Exit Function
        End If
    Next
    For lIdx = 0 To uNew.ConstantCount - 1
        If VarType(uOld.Constants(lIdx)) <> VarType(uNew.Constants(lIdx)) Then
            Exit Function
        End If
        If uOld.Constants(lIdx) <> uNew.Constants(lIdx) Then
            Exit Function
        End If
    Next
    '--- the name of a variable is checked too, because a renamed one starts empty
    For lIdx = 0 To uNew.LocalCount - 1
        If uOld.Locals(lIdx).DataType <> uNew.Locals(lIdx).DataType Then
            Exit Function
        End If
        If lIdx <> uNew.ResultSlot And LCase$(uOld.Locals(lIdx).Name) <> LCase$(uNew.Locals(lIdx).Name) Then
            Exit Function
        End If
    Next
    pvIsSameCode = True
End Function

'--- statements

'--- where a statement of an old version continues. Exact is False if the statement itself is gone
Private Function pvMapStatement(ByVal lOld As Long, ByVal lStatement As Long, uNew As UcsProcedure, Optional Exact As Boolean) As Long
    Dim lLine           As Long
    Dim lOrdinal        As Long
    Dim lIdx            As Long

    Exact = False
    pvMapStatement = 1
    If m_aVersions(lOld).IsStub Then
        Exit Function
    End If
    lLine = m_aVersions(lOld).Lines(lStatement)
    lOrdinal = m_aVersions(lOld).Ordinals(lStatement)
    For lIdx = 1 To uNew.StatementCount
        If uNew.Statements(lIdx).Line = lLine Then
            If lOrdinal = 0 Then
                pvMapStatement = lIdx
                Exact = True
                Exit Function
            End If
            lOrdinal = lOrdinal - 1
        End If
    Next
    lLine = Abs(lLine)
    If uNew.StartLine <> 0 And (lLine < uNew.StartLine Or lLine > uNew.EndLine) Then
        lLine = uNew.StartLine
    End If
    '--- the first one after the line, but not in the next branch of an If
    For lIdx = 1 To uNew.StatementCount
        If uNew.Statements(lIdx).Line > lLine Then
            Exit For
        End If
    Next
    Do While lIdx < uNew.StatementCount
        If uNew.Statements(lIdx).Skip = 0 Or uNew.Statements(lIdx).SkipLine <= lLine Then
            Exit Do
        End If
        lIdx = uNew.Statements(lIdx).Skip
    Loop
    If lIdx > uNew.StatementCount Then
        lIdx = uNew.StatementCount
    End If
    pvMapStatement = lIdx
End Function
'--- slots

'--- the old slot with the value of a variable, -1 if there is none
Private Function pvFindOldSlot(ByVal lOld As Long, uNew As UcsProcedure, ByVal lSlot As Long) As Long
    Dim uSlot           As UcsVariable
    Dim lIdx            As Long
    Dim bExact          As Boolean

    pvFindOldSlot = -1
    uSlot = uNew.Locals(lSlot)
    With m_aVersions(lOld).Procedure
        If lSlot = uNew.ResultSlot Then
            pvFindOldSlot = .ResultSlot
            Exit Function
        End If
        For lIdx = 0 To .LocalCount - 1
            If lIdx <> .ResultSlot And .Locals(lIdx).DataType <> ucsTypNone And .Locals(lIdx).Role = uSlot.Role Then
                If uSlot.Role > 0 Then
                    If pvMapStatement(lOld, .Locals(lIdx).Statement, uNew, Exact:=bExact) = uSlot.Statement And bExact Then
                        pvFindOldSlot = lIdx
                        Exit Function
                    End If
                ElseIf uSlot.Role = 0 And LCase$(.Locals(lIdx).Name) = LCase$(uSlot.Name) Then
                    pvFindOldSlot = lIdx
                    Exit Function
                End If
            End If
        Next
        '--- a parameter that was renamed
        If lSlot < uNew.ParamCount And lSlot < .ParamCount Then
            For lIdx = 0 To uNew.LocalCount - 1
                If LCase$(uNew.Locals(lIdx).Name) = LCase$(.Locals(lSlot).Name) Then
                    Exit Function
                End If
            Next
            pvFindOldSlot = lSlot
        End If
    End With
End Function

'--- variables that existed before keep their slot, new ones follow after the last slot
Private Sub pvRenumberSlots(ByVal lOld As Long, uProcedure As UcsProcedure)
    Dim aSlots()        As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lOldSlot        As Long
    Dim aLocals()       As UcsVariable
    Dim lPos            As Long

    With m_aVersions(lOld).Procedure
        ReDim aSlots(0 To uProcedure.LocalCount) As Long
        lCount = .LocalCount
        For lIdx = 0 To uProcedure.LocalCount - 1
            aSlots(lIdx) = lIdx
            If lIdx >= uProcedure.ParamCount And lIdx <> uProcedure.ResultSlot Then
                lOldSlot = pvFindOldSlot(lOld, uProcedure, lIdx)
                If lOldSlot >= uProcedure.ParamCount Then
                    If .Locals(lOldSlot).DataType <> uProcedure.Locals(lIdx).DataType Then
                        lOldSlot = -1
                    End If
                End If
                If lOldSlot < uProcedure.ParamCount Then
                    lOldSlot = lCount
                    lCount = lCount + 1
                End If
                aSlots(lIdx) = lOldSlot
            End If
        Next
        ReDim aLocals(0 To lCount) As UcsVariable
        For lIdx = 0 To lCount - 1
            aLocals(lIdx).DataType = ucsTypNone
            If lIdx < .LocalCount Then
                '--- references to it can still be in use
                If .Locals(lIdx).Role = LNG_ROLE_BYREF Then
                    aLocals(lIdx) = .Locals(lIdx)
                End If
            End If
        Next
    End With
    For lIdx = 0 To uProcedure.LocalCount - 1
        aLocals(aSlots(lIdx)) = uProcedure.Locals(lIdx)
    Next
    Do While lPos < uProcedure.CodeSize
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdNone
            lPos = lPos - 1
        Case ucsOpdSlot
            uProcedure.Code(lPos + 1) = aSlots(uProcedure.Code(lPos + 1))
        End Select
        lPos = lPos + 2
    Loop
    uProcedure.Locals = aLocals
    uProcedure.LocalCount = lCount
End Sub

'--- running calls of an old version continue in the new one
Private Sub pvReplaceVersion(ByVal lOld As Long, ByVal lNew As Long)
    Dim aSlots()        As Long
    Dim lIdx            As Long
    Dim aStatements()   As Long

    ReDim aSlots(0 To 2 * m_aVersions(lNew).Procedure.LocalCount) As Long
    For lIdx = 0 To m_aVersions(lNew).Procedure.LocalCount - 1
        aSlots(lIdx) = pvMapSlot(lOld, lNew, lIdx)
    Next
    '--- slots added by pvMapSlot itself
    For lIdx = lIdx To m_aVersions(lNew).Procedure.LocalCount - 1
        aSlots(lIdx) = pvMapSlot(lOld, lNew, lIdx)
    Next
    ReDim aStatements(1 To m_aVersions(lOld).Procedure.StatementCount) As Long
    For lIdx = 1 To m_aVersions(lOld).Procedure.StatementCount
        aStatements(lIdx) = pvMapStatement(lOld, lIdx, m_aVersions(lNew).Procedure)
    Next
    m_aVersions(lOld).NewIndex = lNew
    m_aVersions(lOld).IsBroken = False
    AddLong m_uPatch.Replaces, lOld
    AddLong m_uPatch.Replaces, lNew
    pvAddMap m_uPatch.Replaces, aStatements, 1, m_aVersions(lOld).Procedure.StatementCount
    pvAddMap m_uPatch.Replaces, aSlots, 0, m_aVersions(lNew).Procedure.LocalCount
    m_uPatch.ReplaceCount = m_uPatch.ReplaceCount + 1
End Sub

'--- see mdVm.pvMoveSlots for the values
Private Function pvMapSlot(ByVal lOld As Long, ByVal lNew As Long, ByVal lSlot As Long) As Long
    Dim uSlot           As UcsVariable
    Dim lIdx            As Long

    pvMapSlot = -1
    uSlot = m_aVersions(lNew).Procedure.Locals(lSlot)
    If uSlot.DataType = ucsTypNone Then
        Exit Function
    End If
    If uSlot.Role = LNG_ROLE_BYREF Then
        '--- holds the value of the parameter with the number Statement
        If lSlot < m_aVersions(lOld).Procedure.LocalCount Then
            If m_aVersions(lOld).Procedure.Locals(lSlot).Role = LNG_ROLE_BYREF Then
                pvMapSlot = lSlot
                Exit Function
            End If
        End If
        pvMapSlot = pvFindOldSlot(lOld, m_aVersions(lNew).Procedure, uSlot.Statement)
        Exit Function
    End If
    pvMapSlot = pvFindOldSlot(lOld, m_aVersions(lNew).Procedure, lSlot)
    If Not uSlot.IsByRef Then
        Exit Function
    End If
    If pvMapSlot >= 0 Then
        If m_aVersions(lOld).Procedure.Locals(pvMapSlot).IsByRef And m_aVersions(lOld).Procedure.Locals(pvMapSlot).DataType = uSlot.DataType Then
            Exit Function
        End If
    End If
    '--- there is nothing to refer to, so the value gets a slot of its own
    With m_aVersions(lNew).Procedure
        For lIdx = 0 To .LocalCount - 1
            If .Locals(lIdx).Role = LNG_ROLE_BYREF And .Locals(lIdx).Statement = lSlot And .Locals(lIdx).DataType = uSlot.DataType Then
                pvMapSlot = -2 - lIdx
                Exit Function
            End If
        Next
        ReDim Preserve .Locals(0 To .LocalCount + 1) As UcsVariable
        .Locals(.LocalCount).DataType = uSlot.DataType
        .Locals(.LocalCount).IsByRef = False
        .Locals(.LocalCount).Name = vbNullString
        .Locals(.LocalCount).Role = LNG_ROLE_BYREF
        .Locals(.LocalCount).Statement = lSlot
        pvMapSlot = -2 - .LocalCount
        .LocalCount = .LocalCount + 1
    End With
End Function

Private Sub pvAddMap(uMessage As UcsMessage, aMap() As Long, ByVal lFirst As Long, ByVal lCount As Long)
    Dim lIdx            As Long

    AddLong uMessage, lCount
    For lIdx = lFirst To lFirst + lCount - 1
        AddLong uMessage, aMap(lIdx)
    Next
End Sub

'--- immediate commands

'--- a procedure with the variables of the frame as parameters
Private Function pvBuildEvaluate(ByVal lDepth As Long, sText As String, ByVal bStatement As Boolean, aSlots() As Long) As String
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sParams         As String

    With m_aVersions(m_aFrames(lDepth).Version).Procedure
        ReDim aSlots(0 To .LocalCount) As Long
        For lIdx = 0 To .LocalCount - 1
            '--- in a call of the function itself its name is not the result
            If LenB(.Locals(lIdx).Name) <> 0 And (lIdx <> .ResultSlot Or InStr(1, sText, .Name & "(", vbTextCompare) = 0) Then
                If lCount > 0 Then
                    sParams = sParams & ", "
                End If
                sParams = sParams & .Locals(lIdx).Name & " As " & GetTypeText(.Locals(lIdx).DataType)
                aSlots(lCount) = lIdx
                lCount = lCount + 1
            End If
        Next
    End With
    If bStatement Then
        pvBuildEvaluate = "Private Sub " & STR_EVALUATE & "(" & sParams & ")" & vbCrLf & sText & vbCrLf & "End Sub"
    Else
        pvBuildEvaluate = "Private Function " & STR_EVALUATE & "(" & sParams & ") As String" & vbCrLf & STR_EVALUATE & " = CStr((" & sText & "))" & vbCrLf & "End Function"
    End If
End Function

Private Function pvFindEvaluateError(oCompiler As cCompiler) As String
    Dim uDiags          As UcsDiagnostics
    Dim lIdx            As Long

    pvFindEvaluateError = "Cannot be calculated here"
    oCompiler.frGetDiagnostics uDiags
    For lIdx = uDiags.Count To 1 Step -1
        If uDiags.Items(lIdx).Line > UBound(m_aLines) Then
            pvFindEvaluateError = uDiags.Items(lIdx).Text
        End If
    Next
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Terminate()
    EndSession
End Sub
