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
    ucsSesRunning
End Enum

'=========================================================================
' Public events
'=========================================================================

'--- comes often while the program runs, so that the windows of the debugger can go on
Public Event Waiting()
'--- code of Evaluate with MayStop has stopped. Until the event returns it can be debugged as usual, see IsEvaluated
Public Event StoppedInside()

'=========================================================================
' API
'=========================================================================

Private Const WAIT_OBJECT_0                 As Long = 0
Private Const INVALID_HANDLE_VALUE          As Long = -1
'--- for CreateProcess
Private Const CREATE_SUSPENDED              As Long = &H4
Private Const CREATE_NEW_CONSOLE            As Long = &H10
Private Const CREATE_NO_WINDOW              As Long = &H8000000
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
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As LongPtr) As LongPtr
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal nBufferSize As Long, ByVal lpBytesRead As LongPtr, lpTotalBytesAvail As Long, ByVal lpBytesLeftThisMessage As LongPtr) As Long
Private Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Private Declare Function ResumeThread Lib "kernel32" (ByVal hThread As LongPtr) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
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

'--- process and pipe
Private Const LNG_START_TIMEOUT         As Long = 15000
Private Const LNG_END_TIMEOUT           As Long = 1000
Private Const LNG_MAX_SPINS             As Long = 100
Private Const LNG_PIPE_BUFFER           As Long = 65536
Private Const LNG_MAPPING_SIZE          As Long = 4096
Private Const LNG_PATH_SIZE             As Long = 1024
'--- expressions
Private Const LNG_ROLE_BYREF            As Long = -1
Private Const STR_IMMEDIATE             As String = "[Immediate]"
Private Const STR_VALUE                 As String = "Veb__Value"
Private Const STR_ERR_EVALUATE          As String = "Cannot be calculated here"
Private Const STR_STARTING              As String = "Starting"

'--- files
Private m_aFiles()                  As UcsFileType
Private m_lFiles                    As Long
Private m_lEdited                   As Long
Private m_aUnsaved()                As UcsUnsavedType
Private m_lUnsaved                  As Long
Private m_uDiags                    As UcsDiagnostics
Private m_sResourceFile             As String
Private m_sTitle                    As String
'--- program
Private m_aTypes()                  As UcsTypeInfo
Private m_aTypeStates()             As UcsTypeStateType
Private m_lTypes                    As Long
Private m_aVersions()               As UcsVersionType
Private m_lVersions                 As Long
Private m_bHasOldCode               As Boolean
Private m_aRoutines()               As UcsRoutineType
Private m_lRoutines                 As Long
Private m_aGlobals()                As UcsGlobalType
Private m_lGlobals                  As Long
Private m_cGlobals                  As Collection
'--- breakpoints and watches
Private m_aBreaks()                 As UcsBreakType
Private m_lBreaks                   As Long
Private m_aWatches()                As UcsWatchType
Private m_lWatches                  As Long
Private m_aChanges()                As UcsChangeType
Private m_lChanges                  As Long
Private m_lLastId                   As Long
'--- ignored errors
Private m_bIgnoreAll                As Boolean
Private m_aIgnored()                As Long
Private m_lIgnored                  As Long
'--- expressions
Private m_aEvaluateIndex()          As Long
Private m_lLevels                   As Long
Private m_lLevel                    As Long
Private m_uAnswer                   As UcsMessage
Private m_bEvaluated                As Boolean
Private m_bWasCompiled              As Boolean
'--- kept program
Private m_oStart                    As cCompiler
Private m_oCompiler                 As cCompiler
Private m_uKept                     As UcsProgram
Private m_uMaps                     As UcsMapsType
Private m_bMapped                   As Boolean
Private m_bEdited                   As Boolean
'--- edits
Private m_uPatch                    As UcsPatchType
Private m_uMethods                  As UcsMessage
Private m_lMethods                  As Long
Private m_cNotes                    As Collection
'--- state
Private m_eState                    As UcsSessionStateEnum
Private m_eReason                   As UcsStopEnum
Private m_eError                    As UcsErrorEnum
Private m_sErrorText                As String
Private m_bHasHandler               As Boolean
Private m_lExitCode                 As Long
Private m_bWasEnded                 As Boolean
Private m_aFrames()                 As UcsFrameType
Private m_lFrames                   As Long
Private m_lFrameTotal               As Long
'--- process and pipe
Private m_hProcess                  As LongPtr
Private m_hJob                      As LongPtr
Private m_hPipe                     As LongPtr
Private m_hMapping                  As LongPtr
Private m_lpView                    As LongPtr
Private m_eAnswer                   As UcsMessageEnum
'--- console
Private m_bInline                   As Boolean
Private m_bWindowed                 As Boolean
Private m_bPausesByKey              As Boolean
Private m_bEchoPrinted              As Boolean
Private m_sPrinted                  As String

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
    File                As Long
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
    File                As Long
    DataType            As UcsDataTypeEnum
    Order               As Long
    IsDeleted           As Boolean
End Type

Private Type UcsFrameType
    Version             As Long
    Position            As Long
End Type

Private Type UcsFileType
    Name                As String
    Lines()             As String
End Type

Private Type UcsUnsavedType
    Name                As String
    Text                As String
End Type

'--- code for the program and the slots of the variables it uses. The program gets the code only once
Private Type UcsEvaluatorType
    Index               As Long
    Procedure           As UcsProcedure
    Slots()             As Long
    DataType            As UcsDataTypeEnum
    IsSent              As Boolean
End Type

'--- the texts of Condition and Log are compiled when they are needed. Error is why that has failed
Private Type UcsBreakType
    File                As Long
    Line                As Long
    Id                  As Long
    Condition           As String
    Hits                As Long
    Log                 As String
    ConditionCode       As UcsEvaluatorType
    LogCode             As UcsEvaluatorType
    IsCompiled          As Boolean
    Error               As String
End Type

'--- Call is the number of the call whose variables are used, counted from the first one, or 0
Private Type UcsWatchType
    Id                  As Long
    Text                As String
    Call                As Long
    Address             As UcsEvaluatorType
    Value               As UcsEvaluatorType
    IsCompiled          As Boolean
    Current             As String
    Error               As String
End Type

Private Type UcsChangeType
    Text                As String
    IsGone              As Boolean
    OldText             As String
    NewText             As String
    Version             As Long
    Position            As Long
End Type

'--- IsOld for a UDT that was replaced by a type with other fields. Levels is explained at UcsFieldType, Places at pvKeepPlaces
Private Type UcsTypeStateType
    IsOld               As Boolean
    IsDirty             As Boolean
    IsAddressed         As Boolean
    Levels              As Long
    PlaceCount          As Long
    Places()            As Long
End Type

'--- the fields of a type of the program, 0 for one that was not needed yet
Private Type UcsFieldMapType
    Count               As Long
    Numbers()           As Long
End Type

'--- the numbers of the session for those of a program that was just compiled
Private Type UcsMapsType
    Fields()            As UcsFieldMapType
    Files()             As Long
    Types()             As Long
    Procedures()        As Long
    Globals()           As Long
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

'--- True if the program can go on after the error
Property Get HasErrorHandler() As Boolean
    HasErrorHandler = m_bHasHandler
End Property

Property Get ExitCode() As Long
    ExitCode = m_lExitCode
End Property

'--- the first one is where the program starts, the others are those it imports
Property Get FileCount() As Long
    FileCount = m_lFiles
End Property

Property Get FileName(ByVal lFile As Long) As String
    FileName = m_aFiles(lFile).Name
End Property

Property Get LineCount(Optional ByVal File As Long = 1) As Long
    LineCount = UBound(m_aFiles(File).Lines)
End Property

Property Get LineText(ByVal lLine As Long, Optional ByVal File As Long = 1) As String
    If lLine >= 1 And lLine <= UBound(m_aFiles(File).Lines) Then
        LineText = m_aFiles(File).Lines(lLine)
    End If
End Property

Property Get SourceText(Optional ByVal File As Long = 1) As String
    SourceText = Join(m_aFiles(File).Lines, vbCrLf)
End Property

'--- what Debug.Print writes goes to the console at once
Property Let EchoPrinted(ByVal bValue As Boolean)
    m_bEchoPrinted = bValue
End Property

'--- a key in the console of the debugger pauses the program. Not used when both have the same one
Property Let PausesByKey(ByVal bValue As Boolean)
    m_bPausesByKey = bValue
End Property

'--- what Debug.Print has written since the last call
Property Get PrintedText() As String
    PrintedText = m_sPrinted
    m_sPrinted = vbNullString
End Property

'--- can be more than the frames that are available
Property Get FrameTotal() As Long
    FrameTotal = m_lFrameTotal
End Property

Property Get FrameCount() As Long
    FrameCount = m_lFrames
End Property

Property Get FrameName(ByVal lDepth As Long) As String
    FrameName = STR_IMMEDIATE
    If Not pvIsImmediate(lDepth) Then
        FrameName = m_aRoutines(m_aVersions(m_aFrames(lDepth).Version).Routine).Name
    End If
End Property

'--- for code of the Immediate pane that of the call whose variables it uses
Property Get FrameFile(ByVal lDepth As Long) As Long
    FrameFile = m_aRoutines(m_aVersions(m_aFrames(pvSkipImmediate(lDepth)).Version).Routine).File
End Property

'--- True in StoppedInside, when the code of Evaluate has come to its end
Property Get IsEvaluated() As Boolean
    IsEvaluated = m_bEvaluated
End Property

'--- False if the last Evaluate did not run, because of an error in its text
Property Get WasCompiled() As Boolean
    WasCompiled = m_bWasCompiled
End Property

'--- 0 if the line is no longer in the text
Property Get FrameLine(ByVal lDepth As Long) As Long
    If pvIsImmediate(lDepth) Then
        Exit Property
    End If
    With m_aVersions(m_aFrames(lDepth).Version)
        If Not m_aRoutines(.Routine).IsDeleted Then
            FrameLine = .Lines(FindStatement(.Procedure, m_aFrames(lDepth).Position))
        End If
    End With
    If FrameLine < 0 Then
        FrameLine = 0
    End If
End Property

'--- a function of a type library has no text
Property Get FrameHasText(ByVal lDepth As Long) As Boolean
    If pvIsImmediate(lDepth) Then
        Exit Property
    End If
    With m_aVersions(m_aFrames(lDepth).Version)
        FrameHasText = m_aRoutines(.Routine).IsDeleted
        If Not FrameHasText Then
            FrameHasText = (.Lines(FindStatement(.Procedure, m_aFrames(lDepth).Position)) <> 0)
        End If
    End With
End Property

'--- variables that have changed since the last stop
Property Get ChangeCount() As Long
    ChangeCount = m_lChanges
End Property

Property Get WatchCount() As Long
    WatchCount = m_lWatches
End Property

Property Get IgnoresAllErrors() As Boolean
    IgnoresAllErrors = m_bIgnoreAll
End Property

'=========================================================================
' Methods
'=========================================================================

'--- the text of a file that is not saved, before the program is started
Friend Sub frAddText(sFile As String, sText As String)
    m_lUnsaved = m_lUnsaved + 1
    ReDim Preserve m_aUnsaved(1 To m_lUnsaved) As UcsUnsavedType
    m_aUnsaved(m_lUnsaved).Name = sFile
    m_aUnsaved(m_lUnsaved).Text = sText
End Sub

'--- a program for StartSession that does not have to be compiled again. It has the newer texts of its files too
Friend Sub frUseCompiler(oCompiler As cCompiler)
    Set m_oStart = oCompiler
End Sub

'--- the program stops at its first statement. Inline shares the console with the debugger, Windowed hides it
Public Function StartSession(sFile As String, sText As String, Optional ByVal Inline As Boolean, Optional ByVal Windowed As Boolean) As Boolean
    Dim uMessage        As UcsMessage
    Dim lStart          As Long
    Dim oStart          As cCompiler
    Dim lIdx            As Long
    Dim sNew            As String

    m_bInline = Inline
    m_bWindowed = Windowed
    m_lFiles = 1
    ReDim m_aFiles(1 To 1) As UcsFileType
    m_aFiles(1).Name = sFile
    ReDim m_aFiles(1).Lines(1 To 1) As String
    m_lTypes = 0
    ReDim m_aTypes(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 31) As UcsTypeInfo
    ReDim m_aTypeStates(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 31) As UcsTypeStateType
    ReDim m_aVersions(1 To 64) As UcsVersionType
    ReDim m_aRoutines(1 To 64) As UcsRoutineType
    ReDim m_aGlobals(0 To 63) As UcsGlobalType
    Set m_cGlobals = New Collection
    ReDim m_aFrames(0 To 0) As UcsFrameType
    ReDim m_aIgnored(0 To 0) As Long
    If Not pvStartHost() Then
        m_eState = ucsSesLost
        Exit Function
    End If
    If m_oStart Is Nothing Then
        lStart = pvFindStart(pvUpdateText(1, sText))
    Else
        '--- its number in the program can be another one after the newer texts
        lStart = pvFindStart(pvUpdateText(1, m_oStart.frGetText(1)))
        Set oStart = m_oStart
        Set m_oStart = Nothing
        For lIdx = 1 To m_lFiles
            If m_eState = ucsSesStopped Then
                If oStart.frGetNewText(lIdx, sNew) Then
                    pvApplyText lIdx, sNew
                End If
            End If
        Next
        Set m_cNotes = New Collection
    End If
    If lStart <> 0 And m_eState = ucsSesStopped Then
        StartMessage uMessage, ucsMsgStart
        AddLong uMessage, m_aRoutines(lStart).Index
        AddText uMessage, m_sTitle
        pvSendCommand uMessage
        StartSession = True
        Exit Function
    End If
    If m_eState = ucsSesStopped Then
        EndSession
    End If
End Function

'--- the routine with this number in the program that was just compiled, 0 if there is none
Private Function pvFindStart(ByVal lProcedure As Long) As Long
    Dim lIdx            As Long

    If lProcedure <> 0 Then
        For lIdx = 1 To m_lRoutines
            If m_aRoutines(lIdx).Fresh = lProcedure Then
                pvFindStart = lIdx
                Exit For
            End If
        Next
    End If
End Function

'--- starts the program of another session again, with its breakpoints, watches and the files as they are now
Public Function StartAgain(oOld As cDebugSession, sText As String, Optional ByVal Inline As Boolean) As Boolean
    Dim lOld            As Long
    Dim lFile           As Long
    Dim sResult         As String

    oOld.EndSession
    StartAgain = StartSession(oOld.FileName(1), sText, Inline:=Inline)
    For lOld = 2 To oOld.FileCount
        For lFile = 2 To m_lFiles
            If m_aFiles(lFile).Name = oOld.FileName(lOld) And SourceText(File:=lFile) <> oOld.SourceText(File:=lOld) Then
                ApplyText oOld.SourceText(File:=lOld), File:=lFile
            End If
        Next
    Next
    frCopySettings oOld
    '--- only variables that exist at the start can be watched again
    For lOld = 1 To oOld.WatchCount
        AddWatch 0, oOld.GetWatchText(lOld), sResult
    Next
End Function

Public Sub EndSession()
    Dim uMessage        As UcsMessage
    Dim uEmpty          As UcsProgram

    '--- the compiler keeps the program for frGetCompiler
    m_uKept = uEmpty
    m_bMapped = False
    If m_hPipe <> 0 Then
        If m_eState = ucsSesStopped Or m_eState = ucsSesEnded Then
            StartMessage uMessage, ucsMsgQuit
            SendPipeMessage m_hPipe, uMessage
            Call WaitForSingleObject(m_hProcess, LNG_END_TIMEOUT)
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
Public Sub ContinueProgram(ByVal eMode As UcsRunModeEnum, Optional ByVal UntilLine As Long, Optional ByVal UntilFile As Long = 1, Optional ByVal Timeout As Long)
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Sub
    End If
    If UntilLine <> 0 Then
        pvSendBreakpoints UntilLine:=UntilLine, UntilFile:=UntilFile
    End If
    pvSetPauseFlag False
    StartMessage uMessage, ucsMsgResume
    AddLong uMessage, eMode
    If pvSendCommand(uMessage, Timeout:=Timeout) And m_eAnswer = ucsMsgEvaluated Then
        m_uAnswer = uMessage
        m_bEvaluated = True
    End If
    If UntilLine <> 0 And m_eState = ucsSesStopped Then
        pvSendBreakpoints
    End If
End Sub

'--- the depth of a call that has a statement on the line: the one at Depth, or else the nearest one. -1 if there is none
Public Function FindCall(ByVal lLine As Long, Optional ByVal File As Long = 1, Optional ByVal Depth As Long) As Long
    FindCall = -1
    If m_eState <> ucsSesStopped Then
        Exit Function
    End If
    If Depth < m_lFrames And pvIsCallLine(Depth, File, lLine) Then
        FindCall = Depth
        Exit Function
    End If
    For Depth = 0 To m_lFrames - 1
        If pvIsCallLine(Depth, File, lLine) Then
            FindCall = Depth
            Exit Function
        End If
    Next
End Function

Private Function pvIsCallLine(ByVal lDepth As Long, ByVal lFile As Long, ByVal lLine As Long) As Boolean
    If Not pvIsImmediate(lDepth) Then
        If FrameFile(lDepth) = lFile Then
            pvIsCallLine = (pvFindLine(pvGetLastVersion(m_aFrames(lDepth).Version), lLine) <> 0)
        End If
    End If
End Function

'--- a call moves to it when its next statement runs
Private Function pvGetLastVersion(ByVal lVersion As Long) As Long
    pvGetLastVersion = lVersion
    Do While m_aVersions(pvGetLastVersion).NewIndex <> 0
        pvGetLastVersion = m_aVersions(pvGetLastVersion).NewIndex
    Loop
End Function

'--- in the call that FindCall gives. The ones that it has made end, False if they cannot, because code outside of the
'--- program or the Immediate pane is between them
Public Function SetNextLine(ByVal lLine As Long, Optional ByVal Depth As Long) As Boolean
    Dim lStatement      As Long
    Dim lTotal          As Long
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Function
    End If
    lStatement = pvFindLine(pvGetLastVersion(m_aFrames(Depth).Version), lLine)
    If lStatement = 0 Then
        Exit Function
    End If
    lTotal = m_lFrameTotal
    StartMessage uMessage, ucsMsgSetStatement
    AddLong uMessage, Depth
    AddLong uMessage, lStatement
    pvSendCommand uMessage
    If m_lFrameTotal = lTotal - Depth Then
        m_eReason = ucsStpStep
        SetNextLine = True
    End If
End Function

'--- a breakpoint on the statement where the program has stopped stops it once more
Public Sub ReenterStatement()
    Dim uMessage        As UcsMessage

    If m_eState = ucsSesStopped Then
        StartMessage uMessage, ucsMsgSetStatement
        AddLong uMessage, 0
        AddLong uMessage, 0
        pvSendCommand uMessage
    End If
End Sub

'--- after an error the program goes on in its handler and stops there. Without a handler it ends
Public Sub HandleError()
    If m_eState <> ucsSesStopped Or m_eReason <> ucsStpError Then
        Exit Sub
    End If
    If m_bHasHandler Then
        ContinueProgram ucsRunHandler
    Else
        EndSession
        pvSetEnded
    End If
End Sub

'--- while it runs. It stops at its next statement
Public Sub PauseProgram()
    pvSetPauseFlag True
End Sub

'--- ends it without running anything more of it, also from the Waiting event
Public Sub EndProgram()
    If m_eState = ucsSesRunning Then
        m_bWasEnded = True
        Call TerminateProcess(m_hProcess, 1)
    ElseIf m_eState = ucsSesStopped Then
        EndSession
        pvSetEnded
    End If
End Sub

Private Sub pvSetEnded()
    m_bWasEnded = False
    m_eState = ucsSesEnded
    m_lExitCode = 1
    m_lFrames = 0
    m_lFrameTotal = 0
End Sub

'--- the program does not stop at an ignored error that it handles
Public Function ToggleIgnoredError(ByVal lNumber As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To m_lIgnored - 1
        If m_aIgnored(lIdx) = lNumber Then
            m_aIgnored(lIdx) = m_aIgnored(m_lIgnored - 1)
            m_lIgnored = m_lIgnored - 1
            pvSendIgnored
            Exit Function
        End If
    Next
    m_lIgnored = m_lIgnored + 1
    ReDim Preserve m_aIgnored(0 To m_lIgnored) As Long
    m_aIgnored(m_lIgnored - 1) = lNumber
    pvSendIgnored
    ToggleIgnoredError = True
End Function

Public Sub IgnoreAllErrors(ByVal bIgnore As Boolean)
    m_bIgnoreAll = bIgnore
    pvSendIgnored
End Sub

'--- lines of text such as "13" or "all"
Public Function GetIgnoredErrors() As Collection
    Dim lIdx            As Long

    Set GetIgnoredErrors = New Collection
    If m_bIgnoreAll Then
        GetIgnoredErrors.Add "all"
    End If
    For lIdx = 0 To m_lIgnored - 1
        GetIgnoredErrors.Add m_aIgnored(lIdx) & "  " & GetErrorText(m_aIgnored(lIdx))
    Next
End Function

'--- stops when the variable gets another value. The text is its value now or the error
Public Function AddWatch(ByVal lDepth As Long, sText As String, Result As String) As Boolean
    Dim uWatch          As UcsWatchType

    m_lLastId = m_lLastId + 1
    uWatch.Id = m_lLastId
    uWatch.Text = sText
    uWatch.Call = m_lFrameTotal - pvSkipImmediate(lDepth)
    pvCompileWatch uWatch
    If uWatch.IsCompiled Then
        m_lWatches = m_lWatches + 1
        ReDim Preserve m_aWatches(1 To m_lWatches) As UcsWatchType
        m_aWatches(m_lWatches) = uWatch
        pvSendWatches
        Result = m_aWatches(m_lWatches).Current
        AddWatch = (LenB(m_aWatches(m_lWatches).Error) = 0)
        If Not AddWatch Then
            Result = m_aWatches(m_lWatches).Error
            m_lWatches = m_lWatches - 1
            pvSendWatches
        End If
    Else
        Result = uWatch.Error
    End If
End Function

Public Sub RemoveWatch(ByVal lIndex As Long)
    pvDeleteWatch lIndex
    pvSendWatches
End Sub

Public Function GetWatchText(ByVal lIndex As Long) As String
    GetWatchText = m_aWatches(lIndex).Text
End Function

'--- such as "lTotal changed from 3 to 4 in Main, line 12: lTotal = lTotal + 1"
Public Function GetChangeText(ByVal lIndex As Long) As String
    Dim lLine           As Long
    Dim lFile           As Long

    With m_aChanges(lIndex)
        If .IsGone Then
            GetChangeText = .Text & " is gone, its last value was " & .OldText
            Exit Function
        End If
        GetChangeText = .Text & " changed from " & .OldText & " to " & .NewText
        If .Version > 0 And .Version <= m_lVersions Then
            If m_aVersions(.Version).Routine <> 0 Then
                lLine = m_aVersions(.Version).Lines(FindStatement(m_aVersions(.Version).Procedure, .Position))
                lFile = m_aRoutines(m_aVersions(.Version).Routine).File
                GetChangeText = GetChangeText & " in " & m_aRoutines(m_aVersions(.Version).Routine).Name
                If lFile > 1 Then
                    GetChangeText = GetChangeText & ", " & m_aFiles(lFile).Name
                End If
                If lLine > 0 Then
                    GetChangeText = GetChangeText & ", line " & lLine & ": " & Trim$(LineText(lLine, File:=lFile))
                End If
            End If
        End If
    End With
End Function

Public Function HasBreakpoint(ByVal lLine As Long, Optional ByVal File As Long = 1) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx).Line = lLine And m_aBreaks(lIdx).File = File Then
            HasBreakpoint = True
            Exit Function
        End If
    Next
End Function

'--- returns False if there is no statement on the line, unless Force is used
Public Function ToggleBreakpoint(ByVal lLine As Long, Optional ByVal File As Long = 1, Optional ByVal Force As Boolean) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx).Line = lLine And m_aBreaks(lIdx).File = File Then
            m_aBreaks(lIdx) = m_aBreaks(m_lBreaks)
            m_lBreaks = m_lBreaks - 1
            pvSendBreakpoints
            ToggleBreakpoint = True
            Exit Function
        End If
    Next
    If Not HasStatement(lLine, File:=File) And Not Force Then
        Exit Function
    End If
    m_lBreaks = m_lBreaks + 1
    ReDim Preserve m_aBreaks(1 To m_lBreaks) As UcsBreakType
    pvInitBreakpoint m_aBreaks(m_lBreaks), File, lLine
    pvSendBreakpoints
    ToggleBreakpoint = True
End Function

'--- breakpoints with their rules and the ignored errors, for a program that starts again
Friend Sub frCopySettings(oOld As cDebugSession)
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim uBreak          As UcsBreakType
    Dim lFile           As Long

    oOld.frGetIgnored m_bIgnoreAll, m_aIgnored, m_lIgnored
    pvSendIgnored
    lCount = oOld.frGetBreakCount()
    For lIdx = 1 To lCount
        oOld.frGetBreak lIdx, uBreak.Line, uBreak.File, uBreak.Condition, uBreak.Hits, uBreak.Log
        For lFile = 1 To m_lFiles
            If m_aFiles(lFile).Name = oOld.FileName(uBreak.File) Then
                m_lBreaks = m_lBreaks + 1
                ReDim Preserve m_aBreaks(1 To m_lBreaks) As UcsBreakType
                pvInitBreakpoint m_aBreaks(m_lBreaks), lFile, uBreak.Line
                m_aBreaks(m_lBreaks).Condition = uBreak.Condition
                m_aBreaks(m_lBreaks).Hits = uBreak.Hits
                m_aBreaks(m_lBreaks).Log = uBreak.Log
            End If
        Next
    Next
    pvSendBreakpoints
End Sub

Friend Sub frGetIgnored(bAll As Boolean, aNumbers() As Long, lCount As Long)
    bAll = m_bIgnoreAll
    aNumbers = m_aIgnored
    lCount = m_lIgnored
End Sub

Friend Function frGetBreakCount() As Long
    frGetBreakCount = m_lBreaks
End Function

Friend Sub frGetBreak(ByVal lIndex As Long, lLine As Long, lFile As Long, sCondition As String, lHits As Long, sLog As String)
    With m_aBreaks(lIndex)
        lLine = .Line
        lFile = .File
        sCondition = .Condition
        lHits = .Hits
        sLog = .Log
    End With
End Sub

'--- a breakpoint that is there gets other rules. Hits is the number of the first hit that stops, and with Log the
'--- program writes this text instead, which can have {expressions}. Returns the error
Public Function SetBreakpoint(ByVal lLine As Long, Optional ByVal File As Long = 1, Optional Condition As String, Optional ByVal Hits As Long, Optional Log As String) As String
    Dim lIdx            As Long
    Dim uOld            As UcsBreakType

    If Not HasStatement(lLine, File:=File) Then
        SetBreakpoint = "No statement on this line"
        Exit Function
    End If
    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx).Line = lLine And m_aBreaks(lIdx).File = File Then
            uOld = m_aBreaks(lIdx)
            Exit For
        End If
    Next
    If lIdx > m_lBreaks Then
        m_lBreaks = lIdx
        ReDim Preserve m_aBreaks(1 To lIdx) As UcsBreakType
    End If
    pvInitBreakpoint m_aBreaks(lIdx), File, lLine
    m_aBreaks(lIdx).Condition = Condition
    m_aBreaks(lIdx).Hits = Hits
    m_aBreaks(lIdx).Log = Log
    pvSendBreakpoints
    SetBreakpoint = m_aBreaks(lIdx).Error
    If LenB(SetBreakpoint) <> 0 Then
        If uOld.Id <> 0 Then
            m_aBreaks(lIdx) = uOld
        Else
            m_lBreaks = m_lBreaks - 1
        End If
        pvSendBreakpoints
    End If
End Function

'--- the rules of a breakpoint as text, with the error of a condition that no longer fits
Public Function GetBreakpointRules(ByVal lLine As Long, Optional ByVal File As Long = 1) As String
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        With m_aBreaks(lIdx)
            If .Line = lLine And .File = File Then
                If .Hits > 0 Then
                    GetBreakpointRules = GetBreakpointRules & " hits " & .Hits
                End If
                If LenB(.Condition) <> 0 Then
                    GetBreakpointRules = GetBreakpointRules & " if " & .Condition
                End If
                If LenB(.Log) <> 0 Then
                    GetBreakpointRules = GetBreakpointRules & " log " & .Log
                End If
                If LenB(.Error) <> 0 Then
                    GetBreakpointRules = GetBreakpointRules & " (" & .Error & ")"
                End If
            End If
        End With
    Next
    GetBreakpointRules = LTrim$(GetBreakpointRules)
End Function

Public Function HasStatement(ByVal lLine As Long, Optional ByVal File As Long = 1) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lRoutines
        If Not m_aRoutines(lIdx).IsDeleted And m_aRoutines(lIdx).File = File Then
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
    Dim lCount          As Long
    Dim aValues()       As String

    Set GetLocals = New Collection
    lDepth = pvSkipImmediate(lDepth)
    StartMessage uMessage, ucsMsgGetLocals
    AddLong uMessage, lDepth
    If Not pvSendCommand(uMessage) Then
        Exit Function
    End If
    With m_aVersions(m_aFrames(lDepth).Version).Procedure
        lCount = ReadLong(uMessage)
        ReDim aValues(0 To lCount) As String
        For lIdx = 0 To lCount - 1
            aValues(lIdx) = ReadText(uMessage)
        Next
        For lIdx = 0 To lCount - 1
            If LenB(.Locals(lIdx).Name) <> 0 And Left$(.Locals(lIdx).Name, 1) <> " " Then
                GetLocals.Add .Locals(lIdx).Name & " As " & FormatTypeName(m_aTypes, .Locals(lIdx).DataType) & " = " & aValues(pvFindVersionSlot(m_aFrames(lDepth).Version, .Locals(lIdx).Name))
            End If
        Next
    End With
End Function

Public Function GetGlobals() As Collection
    Dim uMessage        As UcsMessage
    Dim aValues()       As String
    Dim aSorted()       As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lCount          As Long

    Set GetGlobals = New Collection
    StartMessage uMessage, ucsMsgGetGlobals
    If Not pvSendCommand(uMessage) Then
        Exit Function
    End If
    lCount = ReadLong(uMessage)
    ReDim aValues(0 To lCount) As String
    ReDim aSorted(0 To lCount) As Long
    '--- a variable with a changed type is last in the program but stays at its place in the list
    For lIdx = 0 To lCount - 1
        aValues(lIdx) = ReadText(uMessage)
        For lJdx = lIdx To 1 Step -1
            If m_aGlobals(aSorted(lJdx - 1)).Order <= m_aGlobals(lIdx).Order Then
                Exit For
            End If
            aSorted(lJdx) = aSorted(lJdx - 1)
        Next
        aSorted(lJdx) = lIdx
    Next
    For lIdx = 0 To lCount - 1
        With m_aGlobals(aSorted(lIdx))
            If Not .IsDeleted And Not IsLibraryFile(m_aFiles(.File).Name) Then
                GetGlobals.Add pvGetUnitPrefix(.File) & .Name & " As " & FormatTypeName(m_aTypes, .DataType) & " = " & aValues(aSorted(lIdx))
            End If
        End With
    Next
End Function

'--- the variables of a call with their addresses, those without a name are left out
Friend Sub frGetVariables(ByVal lDepth As Long, uList As UcsInspectList)
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long
    Dim lCount          As Long

    StartMessage uMessage, ucsMsgGetVariables
    AddLong uMessage, pvSkipImmediate(lDepth)
    pvReceiveItems uMessage, uList
    For lIdx = 1 To uList.Count
        If LenB(uList.Items(lIdx).Name) <> 0 Then
            lCount = lCount + 1
            uList.Items(lCount) = uList.Items(lIdx)
        End If
    Next
    uList.Count = lCount
    uList.Total = lCount
End Sub

'--- those of the program, without the variables of the library
Friend Sub frGetModuleVariables(uList As UcsInspectList)
    Dim uMessage        As UcsMessage
    Dim uAll            As UcsInspectList
    Dim aSorted()       As Long
    Dim lIdx            As Long
    Dim lJdx            As Long

    StartMessage uMessage, ucsMsgGetVariables
    AddLong uMessage, -1
    pvReceiveItems uMessage, uAll
    ReDim aSorted(0 To uAll.Count) As Long
    ReDim uList.Items(1 To uAll.Count + 1) As UcsInspectItem
    uList.Count = 0
    For lIdx = 0 To uAll.Count - 1
        For lJdx = lIdx To 1 Step -1
            If m_aGlobals(aSorted(lJdx - 1)).Order <= m_aGlobals(lIdx).Order Then
                Exit For
            End If
            aSorted(lJdx) = aSorted(lJdx - 1)
        Next
        aSorted(lJdx) = lIdx
    Next
    For lIdx = 0 To uAll.Count - 1
        With m_aGlobals(aSorted(lIdx))
            If Not .IsDeleted And LenB(.Name) <> 0 And Not IsLibraryFile(m_aFiles(.File).Name) Then
                uList.Count = uList.Count + 1
                uList.Items(uList.Count) = uAll.Items(aSorted(lIdx) + 1)
                uList.Items(uList.Count).Name = pvGetUnitPrefix(.File) & .Name
            End If
        End With
    Next
    uList.Total = uList.Count
End Sub

'--- a page of what is inside a variable, First is counted from 0
Friend Sub frListItems(uParent As UcsInspectItem, uList As UcsInspectList, Optional ByVal First As Long)
    Dim uMessage        As UcsMessage

    StartMessage uMessage, ucsMsgListItems
    AddLong uMessage, uParent.DataType
    AddPointer uMessage, uParent.Address
    AddLong uMessage, Abs(uParent.IsInPlace)
    AddLong uMessage, First
    pvReceiveItems uMessage, uList
End Sub

Private Sub pvReceiveItems(uMessage As UcsMessage, uList As UcsInspectList)
    Dim lIdx            As Long

    uList.Count = 0
    uList.Total = 0
    ReDim uList.Items(1 To 1) As UcsInspectItem
    If Not pvSendCommand(uMessage) Then
        Exit Sub
    End If
    uList.Total = ReadLong(uMessage)
    uList.Count = ReadLong(uMessage)
    ReDim uList.Items(1 To uList.Count + 1) As UcsInspectItem
    For lIdx = 1 To uList.Count
        With uList.Items(lIdx)
            .Name = ReadText(uMessage)
            .TypeName = ReadText(uMessage)
            .Text = ReadText(uMessage)
            .HasItems = (ReadLong(uMessage) <> 0)
            .DataType = ReadLong(uMessage)
            .Address = ReadPointer(uMessage)
            .IsInPlace = (ReadLong(uMessage) <> 0)
        End With
    Next
End Sub

'--- what a name in a file of the program means, for GetQueryPlaces. An empty text is the one that the program has. False
'--- for another text
Friend Function frAskNotes(ByVal eQuery As UcsQueryEnum, ByVal lFile As Long, ByVal lLine As Long, ByVal lColumn As Long, sText As String) As Boolean
    If LenB(sText) <> 0 And sText <> SourceText(File:=lFile) Then
        Exit Function
    End If
    If m_bEdited And eQuery = ucsQryUses Then
        '--- all lines have to be those of now
        Set m_oCompiler = Nothing
    End If
    pvKeepProgram
    If m_bEdited Then
        frAskNotes = m_oCompiler.frAskChanged(eQuery, m_aFiles(lFile).Name, SourceText(File:=lFile), lLine, lColumn, False, True)
    Else
        m_oCompiler.frAskNotes eQuery, m_aFiles(lFile).Name, lLine, lColumn
        frAskNotes = HasQueryFile()
    End If
End Function

'--- the compiler with the program as it is now
Friend Function frKeepCompiler() As cCompiler
    pvKeepProgram
    Set frKeepCompiler = m_oCompiler
End Function

'--- Nothing if it was used for something else in the meantime. Also after the program has ended
Friend Function frGetCompiler() As cCompiler
    If Not m_oCompiler Is Nothing Then
        If m_oCompiler.frHasState Then
            Set frGetCompiler = m_oCompiler
        End If
    End If
End Function

'--- what fits in an expression or a statement for a frame, or what a name there means, for GetQueryNames and GetQueryPlaces
Friend Sub frAskStatement(ByVal eQuery As UcsQueryEnum, ByVal lDepth As Long, sText As String, ByVal lColumn As Long)
    Dim uEvaluator      As UcsEvaluatorType
    Dim sError          As String

    lDepth = pvSkipImmediate(lDepth)
    '--- compiling the program would end the query
    pvKeepProgram
    StartQuery eQuery, m_aFiles(m_aRoutines(m_aVersions(m_aFrames(lDepth).Version).Routine).File).Name, 2, lColumn
    pvCompileEvaluator m_aFrames(lDepth).Version, sText, uEvaluator, sError, IsStatement:=True, Statement:=pvGetFrameStatement(lDepth)
    g_eQuery = ucsQryNone
End Sub

'--- the address and type of a variable. False without WithCalls when it is a part of what a property returns, because an
'--- object that nothing else refers to is gone after that
Friend Function frFindVariable(ByVal lDepth As Long, sText As String, uItem As UcsInspectItem, Optional ByVal OnlyReads As Boolean, Optional ByVal WithCalls As Boolean) As Boolean
    Dim uEvaluator      As UcsEvaluatorType
    Dim sResult         As String
    Dim sError          As String

    lDepth = pvSkipImmediate(lDepth)
    If pvCompileEvaluator(m_aFrames(lDepth).Version, "VarPtr(" & sText & ")", uEvaluator, sError, Statement:=pvGetFrameStatement(lDepth), OnlyReads:=OnlyReads) And uEvaluator.DataType <> ucsTypNone Then
        If m_oCompiler.frHasCalls And Not WithCalls Then
            Exit Function
        ElseIf pvRunEvaluator(lDepth, uEvaluator, ucsTypNone, sResult, KeepHeld:=True) Then
            uItem.DataType = uEvaluator.DataType
            uItem.Address = sResult
            frFindVariable = True
        End If
    End If
End Function

'--- an expression or a statement, with the variables of a frame. On failure the result is the error. With MayStop the
'--- procedures that it calls can stop, see StoppedInside
Public Function Evaluate(ByVal lDepth As Long, sText As String, Result As String, Optional ByVal IsStatement As Boolean, Optional ByVal MayStop As Boolean) As Boolean
    Dim uEvaluator      As UcsEvaluatorType
    Dim sError          As String

    m_bWasCompiled = False
    lDepth = pvSkipImmediate(lDepth)
    If Not pvCompileEvaluator(m_aFrames(lDepth).Version, sText, uEvaluator, Result, IsStatement:=IsStatement, Statement:=pvGetFrameStatement(lDepth)) Then
        '--- a UDT or an array has no text of its own, but its variable can be shown
        If Not IsStatement Then
            pvCompileEvaluator m_aFrames(lDepth).Version, "VarPtr(" & sText & ")", uEvaluator, sError, Statement:=pvGetFrameStatement(lDepth)
        End If
        If uEvaluator.DataType = ucsTypNone Then
            Exit Function
        End If
    Else
        uEvaluator.DataType = ucsTypNone
    End If
    Evaluate = pvRunEvaluator(lDepth, uEvaluator, uEvaluator.DataType, Result, MayStop:=MayStop)
    m_bWasCompiled = True
End Function

'--- the value of an expression, which is kept until the program goes on, so it can be opened as a variable. A UDT is looked
'--- at where it is. With OnlyReads properties are called, but no functions
Friend Function frHoldValue(ByVal lDepth As Long, sText As String, uItem As UcsInspectItem, sError As String, Optional ByVal OnlyReads As Boolean) As Boolean
    Dim uEvaluator      As UcsEvaluatorType
    Dim sResult         As String
    Dim lPos            As Long

    lDepth = pvSkipImmediate(lDepth)
    If pvCompileEvaluator(m_aFrames(lDepth).Version, sText, uEvaluator, sError, HoldsValue:=True, Statement:=pvGetFrameStatement(lDepth), OnlyReads:=OnlyReads) Then
        If pvRunEvaluator(lDepth, uEvaluator, ucsTypNone, sResult, KeepHeld:=True) Then
            lPos = InStr(sResult, vbTab)
            If lPos > 0 Then
                uItem.DataType = ucsTypVar
                uItem.Address = Left$(sResult, lPos - 1)
                uItem.TypeName = Mid$(sResult, lPos + 1)
                frHoldValue = True
            End If
        Else
            sError = sResult
        End If
    ElseIf frFindVariable(lDepth, sText, uItem, OnlyReads:=OnlyReads, WithCalls:=True) Then
        frHoldValue = True
    ElseIf Not OnlyReads Then
        frHoldValue = Evaluate(lDepth, sText, sError)
        uItem.DataType = ucsTypNone
        uItem.Text = sError
    End If
End Function

'--- False when a name that starts with a dot means something else on this line than where the call is now
Friend Function frIsSameWith(ByVal lDepth As Long, ByVal lFile As Long, ByVal lLine As Long) As Boolean
    Dim lStatement      As Long
    Dim lIdx            As Long

    lDepth = pvSkipImmediate(lDepth)
    If FrameFile(lDepth) <> lFile Then
        Exit Function
    End If
    lStatement = pvGetFrameStatement(lDepth)
    With m_aVersions(m_aFrames(lDepth).Version)
        For lIdx = 1 To .Procedure.StatementCount
            If .Lines(lIdx) > lLine Then
                Exit For
            ElseIf .Lines(lIdx) > 0 Then
                frIsSameWith = (.Procedure.Statements(lIdx).WithSlot = .Procedure.Statements(lStatement).WithSlot And .Procedure.Statements(lIdx).WithName = .Procedure.Statements(lStatement).WithName)
            End If
        Next
    End With
End Function

Private Function pvGetFrameStatement(ByVal lDepth As Long) As Long
    pvGetFrameStatement = FindStatement(m_aVersions(m_aFrames(lDepth).Version).Procedure, m_aFrames(lDepth).Position)
End Function

'--- True for the code of the Immediate pane between the calls that it has made and the program below it
Private Function pvIsImmediate(ByVal lDepth As Long) As Boolean
    pvIsImmediate = (m_aVersions(m_aFrames(lDepth).Version).Routine = 0)
End Function

'--- such code has no variables of its own, only those of the call below it
Private Function pvSkipImmediate(ByVal lDepth As Long) As Long
    pvSkipImmediate = lDepth
    Do While pvSkipImmediate >= 0 And pvSkipImmediate < m_lFrames - 1
        If Not pvIsImmediate(pvSkipImmediate) Then
            Exit Do
        End If
        pvSkipImmediate = pvSkipImmediate + 1
    Loop
End Function

'--- with a type the result of the code is the address of a variable, and the text its value. With KeepHeld the items that
'--- were listed before can still be opened
Private Function pvRunEvaluator(ByVal lDepth As Long, uEvaluator As UcsEvaluatorType, ByVal eType As UcsDataTypeEnum, sResult As String, Optional ByVal MayStop As Boolean, Optional ByVal KeepHeld As Boolean) As Boolean
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long
    Dim eReason         As UcsStopEnum
    Dim eError          As UcsErrorEnum
    Dim sErrorText      As String
    Dim bHasHandler     As Boolean
    Dim bInside         As Boolean

    If m_lLevel >= m_lLevels Then
        m_lLevels = m_lLevel + 1
        ReDim Preserve m_aEvaluateIndex(0 To m_lLevel) As Long
    End If
    If m_aEvaluateIndex(m_lLevel) = 0 Then
        m_aEvaluateIndex(m_lLevel) = pvAddVersion()
    End If
    eReason = m_eReason
    eError = m_eError
    sErrorText = m_sErrorText
    bHasHandler = m_bHasHandler
    StartMessage uMessage, ucsMsgEvaluate
    AddLong uMessage, Abs(KeepHeld)
    AddLong uMessage, lDepth
    AddLong uMessage, m_aEvaluateIndex(m_lLevel)
    pvAddTypes uMessage
    AddProcedure uMessage, uEvaluator.Procedure
    pvAddMap uMessage, uEvaluator.Slots, 0, uEvaluator.Procedure.ParamCount
    AddLong uMessage, eType
    AddLong uMessage, Abs(MayStop)
    pvSetPauseFlag False
    bInside = pvSendCommand(uMessage)
    If bInside And m_eState = ucsSesStopped And m_eAnswer = ucsMsgStopped Then
        pvDebugInside uMessage
        bInside = (m_eState = ucsSesStopped)
        If bInside Then
            m_eReason = eReason
            m_eError = eError
            m_sErrorText = sErrorText
            m_bHasHandler = bHasHandler
        End If
    End If
    If Not bInside Then
        sResult = "The program has ended"
        Exit Function
    ElseIf m_eState = ucsSesEnded Then
        pvRunEvaluator = True
        Exit Function
    End If
    Select Case ReadLong(uMessage)
    Case ucsStpEnded
        lIdx = ReadLong(uMessage)
        sResult = ReadText(uMessage)
        sResult = ReadText(uMessage)
        pvRunEvaluator = True
    Case ucsStpError
        lIdx = ReadLong(uMessage)
        sResult = ReadText(uMessage)
    Case ucsStpBroken
        sResult = "A called procedure has errors"
    Case Else
        sResult = "Interrupted"
    End Select
End Function

'--- a procedure that Evaluate has called has stopped. Returns when all of the code has run, with the answer to Evaluate
Private Sub pvDebugInside(uAnswer As UcsMessage)
    Dim uMessage        As UcsMessage

    m_lLevel = m_lLevel + 1
    m_bEvaluated = False
    RaiseEvent StoppedInside
    Do While m_eState = ucsSesStopped And Not m_bEvaluated
        '--- nobody debugs it
        ContinueProgram ucsRunFree
    Loop
    m_bEvaluated = False
    m_lLevel = m_lLevel - 1
    uAnswer = m_uAnswer
    If m_eState = ucsSesStopped Then
        '--- the calls of the program below it, which can have been edited
        StartMessage uMessage, ucsMsgGetStop
        pvSendCommand uMessage
    End If
End Sub

'--- brings a new text into the program. Errors are in frGetDiagnostics, the program keeps running without them
Public Sub ApplyText(sText As String, Optional ByVal File As Long = 1)
    pvApplyText File, sText
End Sub

Private Sub pvApplyText(ByVal lFile As Long, sText As String)
    Dim aNew()          As String

    SplitLines sText, aNew
    If Not pvUpdateProcedures(lFile, aNew) Then
        If Not pvUpdateDeclarations(lFile, aNew) Then
            pvUpdateText lFile, sText
        End If
    End If
End Sub

'--- what the user has to know about the last edits, once
Public Function GetNotes() As Collection
    Set GetNotes = m_cNotes
    Set m_cNotes = New Collection
End Function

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
    Dim lType           As Long
    Dim lVersion        As Long

    m_eState = ucsSesRunning
    Call QueryPerformanceCounter(cyNow)
    sName = "VeryBasic-" & Hex$(GetCurrentProcessId()) & "-" & Replace(Replace(CStr(cyNow), ".", vbNullString), ",", vbNullString)
    m_hPipe = CreateNamedPipe(StrPtr(STR_PIPE_PREFIX & sName), PIPE_ACCESS_DUPLEX Or FILE_FLAG_FIRST_PIPE_INSTANCE, 0, 1, LNG_PIPE_BUFFER, LNG_PIPE_BUFFER, 0, 0)
    m_hMapping = CreateFileMapping(INVALID_HANDLE_VALUE, 0, PAGE_READWRITE, 0, LNG_MAPPING_SIZE, StrPtr(sName))
    If m_hPipe = INVALID_HANDLE_VALUE Or m_hMapping = 0 Then
        m_hPipe = 0
        Exit Function
    End If
    m_lpView = MapViewOfFile(m_hMapping, FILE_MAP_WRITE, 0, 0, 4)
    sExe = String$(LNG_PATH_SIZE, 0)
    sExe = Left$(sExe, GetModuleFileName(0, StrPtr(sExe), Len(sExe)))
    sCommand = """" & sExe & """ host " & sName & " """ & g_sProgramFile & """ " & g_sCommand
    uStartup.cb = LenB(uStartup)
    lFlags = CREATE_SUSPENDED Or IIf(m_bWindowed, CREATE_NO_WINDOW, CREATE_NEW_CONSOLE)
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
            lType = ReadLong(uMessage)
            lVersion = ReadLong(uMessage)
            If lType = ucsMsgHello And lVersion = LNG_PROTOCOL_VERSION Then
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
    Const LNG_LIMIT_FLAGS As Long = 4
#If Win64 Then
    Dim aLimits(0 To 35) As Long
#Else
    Dim aLimits(0 To 27) As Long
#End If

    m_hJob = CreateJobObject(0, 0)
    If m_hJob <> 0 Then
        aLimits(LNG_LIMIT_FLAGS) = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        Call SetInformationJobObject(m_hJob, JobObjectExtendedLimitInformation, VarPtr(aLimits(0)), 4 * (UBound(aLimits) + 1))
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
        bExited = (WaitForSingleObject(m_hProcess, Abs(lSpins > LNG_MAX_SPINS)) = WAIT_OBJECT_0)
        lSpins = lSpins + 1
        If lTimeout > 0 Then
            Call QueryPerformanceCounter(cyNow)
            If (cyNow - cyStart) / cyFrequency * 1000 > lTimeout Then
                Exit Do
            End If
        End If
        If lSpins > LNG_MAX_SPINS Then
            If PauseByKey Then
                If HasConsoleKey() Then
                    pvSetPauseFlag True
                End If
            End If
            RaiseEvent Waiting
        End If
    Loop
End Function

'--- sends a command and waits for the answer, which replaces it
Private Function pvSendCommand(uMessage As UcsMessage, Optional ByVal Timeout As Long) As Boolean
    Dim bReady          As Boolean

    If m_eState <> ucsSesStopped Then
        Exit Function
    End If
    m_eState = ucsSesRunning
    If SendPipeMessage(m_hPipe, uMessage) Then
        If Timeout > 0 Then
            bReady = pvWaitMessage(Timeout)
            If Not bReady Then
                pvSetPauseFlag True
            End If
        End If
        If Not bReady Then
            bReady = pvWaitMessage(0, PauseByKey:=m_bPausesByKey And Not m_bInline)
        End If
        If bReady Then
            bReady = pvReceiveAnswer(uMessage)
        End If
    End If
    If Not bReady Then
        m_eState = ucsSesLost
        If m_bWasEnded Then
            pvSetEnded
        End If
        Exit Function
    End If
    m_eState = ucsSesStopped
    pvSendCommand = True
    m_eAnswer = ReadLong(uMessage)
    Select Case m_eAnswer
    Case ucsMsgStopped
        pvReadStop uMessage
    Case ucsMsgEnded
        m_eState = ucsSesEnded
        m_lExitCode = ReadLong(uMessage)
        m_lFrames = 0
        m_lFrameTotal = 0
    End Select
End Function

'--- takes what Debug.Print writes in the meantime. The program waits until it is shown
Private Function pvReceiveAnswer(uMessage As UcsMessage) As Boolean
    Dim sText           As String

    Do
        If Not ReceivePipeMessage(m_hPipe, uMessage) Then
            Exit Function
        End If
        If ReadLong(uMessage) <> ucsMsgPrinted Then
            uMessage.Position = 0
            pvReceiveAnswer = True
            Exit Function
        End If
        sText = ReadText(uMessage)
        If m_bEchoPrinted Then
            WriteOutput sText
        Else
            m_sPrinted = m_sPrinted & sText
        End If
        StartMessage uMessage, ucsMsgPrinted
        If Not SendPipeMessage(m_hPipe, uMessage) Then
            Exit Function
        End If
    Loop While pvWaitMessage(0, PauseByKey:=m_bPausesByKey And Not m_bInline)
End Function

Private Sub pvReadStop(uMessage As UcsMessage)
    Dim eReason         As UcsStopEnum
    Dim lIdx            As Long
    Dim lLost           As Long

    eReason = ReadLong(uMessage)
    If eReason <> ucsStpNone Then
        m_eReason = eReason
    End If
    m_eError = ReadLong(uMessage)
    m_sErrorText = ReadText(uMessage)
    m_bHasHandler = (ReadLong(uMessage) <> 0)
    m_lFrameTotal = ReadLong(uMessage)
    m_lFrames = ReadLong(uMessage)
    ReDim m_aFrames(0 To m_lFrames) As UcsFrameType
    For lIdx = 0 To m_lFrames - 1
        m_aFrames(lIdx).Version = ReadLong(uMessage)
        m_aFrames(lIdx).Position = ReadLong(uMessage)
        If lIdx > 0 Then
            If pvIsImmediate(lIdx - 1) Then
                '--- it has not called this code, it waits before its next statement
                m_aFrames(lIdx).Position = m_aFrames(lIdx).Position + 1
            End If
        End If
    Next
    pvReadChanges uMessage
    lLost = ReadLong(uMessage)
    If lLost > 0 Then
        m_cNotes.Add lLost & IIf(lLost = 1, " value does", " values do") & " not fit in the new type, so the variable is empty now"
    End If
End Sub

'--- variables that are gone are no longer watched
Private Sub pvReadChanges(uMessage As UcsMessage)
    Dim lIdx            As Long
    Dim lId             As Long
    Dim lWatch          As Long

    m_lChanges = ReadLong(uMessage)
    ReDim m_aChanges(0 To m_lChanges) As UcsChangeType
    For lIdx = 1 To m_lChanges
        With m_aChanges(lIdx)
            lId = ReadLong(uMessage)
            .IsGone = (ReadLong(uMessage) <> 0)
            .OldText = ReadText(uMessage)
            .NewText = ReadText(uMessage)
            .Version = ReadLong(uMessage)
            .Position = ReadLong(uMessage)
            For lWatch = 1 To m_lWatches
                If m_aWatches(lWatch).Id = lId Then
                    .Text = m_aWatches(lWatch).Text
                    If .IsGone Then
                        pvDeleteWatch lWatch
                    End If
                    Exit For
                End If
            Next
        End With
    Next
End Sub

Private Sub pvDeleteWatch(ByVal lIndex As Long)
    Dim lIdx            As Long

    For lIdx = lIndex To m_lWatches - 1
        m_aWatches(lIdx) = m_aWatches(lIdx + 1)
    Next
    m_lWatches = m_lWatches - 1
End Sub

Private Sub pvSendIgnored()
    Dim uMessage        As UcsMessage

    If m_eState = ucsSesStopped Then
        StartMessage uMessage, ucsMsgSetIgnored
        AddLong uMessage, Abs(m_bIgnoreAll)
        pvAddMap uMessage, m_aIgnored, 0, m_lIgnored
        If Not SendPipeMessage(m_hPipe, uMessage) Then
            m_eState = ucsSesLost
        End If
    End If
End Sub

'--- all of them, with the variables where they are now
Private Sub pvSendWatches()
    Dim uMessage        As UcsMessage
    Dim lIdx            As Long
    Dim lCount          As Long

    If m_eState <> ucsSesStopped Then
        Exit Sub
    End If
    StartMessage uMessage, ucsMsgSetWatches
    pvAddTypes uMessage
    For lIdx = 1 To m_lWatches
        lCount = lCount - m_aWatches(lIdx).IsCompiled
    Next
    AddLong uMessage, lCount
    For lIdx = 1 To m_lWatches
        With m_aWatches(lIdx)
            If .IsCompiled Then
                AddLong uMessage, .Id
                AddLong uMessage, .Call
                AddLong uMessage, .Address.DataType
                pvAddEvaluator uMessage, .Address
                pvAddEvaluator uMessage, .Value
            End If
        End With
    Next
    If pvSendCommand(uMessage) Then
        lCount = ReadLong(uMessage)
        For lIdx = 1 To m_lWatches
            With m_aWatches(lIdx)
                If .IsCompiled Then
                    .Error = ReadText(uMessage)
                    .Current = ReadText(uMessage)
                    If LenB(.Error) <> 0 Then
                        .Error = .Current
                    End If
                End If
            End With
        Next
    End If
End Sub

'--- a variable is compared by its memory, other expressions are calculated after every statement
Private Sub pvCompileWatch(uWatch As UcsWatchType)
    Dim lDepth          As Long
    Dim lVersion        As Long
    Dim uEmpty          As UcsEvaluatorType

    uWatch.IsCompiled = False
    uWatch.Error = "Its call is not in the list"
    uWatch.Address = uEmpty
    uWatch.Address.DataType = ucsTypNone
    uWatch.Value = uEmpty
    lDepth = 0
    If uWatch.Call > 0 Then
        lDepth = m_lFrameTotal - uWatch.Call
    End If
    If lDepth < 0 Or lDepth >= m_lFrames Then
        Exit Sub
    End If
    lVersion = m_aFrames(lDepth).Version
    uWatch.IsCompiled = pvCompileEvaluator(lVersion, "VarPtr(" & uWatch.Text & ")", uWatch.Address, uWatch.Error)
    If uWatch.Address.DataType = ucsTypNone Then
        uWatch.Address = uEmpty
        uWatch.Address.DataType = ucsTypNone
        uWatch.IsCompiled = pvCompileEvaluator(lVersion, uWatch.Text, uWatch.Value, uWatch.Error)
        If uWatch.IsCompiled Then
            uWatch.Value.Index = pvAddVersion()
            If Not pvUsesVariables(uWatch.Value) Then
                uWatch.Call = 0
            End If
        End If
    ElseIf uWatch.IsCompiled Then
        uWatch.Address.Index = pvAddVersion()
        If Not pvUsesVariables(uWatch.Address) Then
            uWatch.Call = 0
        End If
    End If
End Sub

'--- False if the code needs no variables of the call. Then they are left out
Private Function pvUsesVariables(uEvaluator As UcsEvaluatorType) As Boolean
    Dim lPos            As Long
    Dim lIdx            As Long

    With uEvaluator.Procedure
        Do While lPos < .CodeSize
            Select Case GetOpcodeOperand(.Code(lPos))
            Case ucsOpdNone
                lPos = lPos - 1
            Case ucsOpdSlot
                If .Code(lPos + 1) < .ParamCount Then
                    pvUsesVariables = True
                    Exit Function
                End If
            End Select
            lPos = lPos + 2
        Loop
        For lIdx = 0 To .ParamCount - 1
            uEvaluator.Slots(lIdx) = -1
        Next
    End With
End Function

Private Sub pvAddEvaluator(uMessage As UcsMessage, uEvaluator As UcsEvaluatorType)
    AddLong uMessage, uEvaluator.Index
    If uEvaluator.Index <> 0 Then
        AddLong uMessage, Abs(Not uEvaluator.IsSent)
        If Not uEvaluator.IsSent Then
            AddProcedure uMessage, uEvaluator.Procedure
            uEvaluator.IsSent = True
        End If
        pvAddMap uMessage, uEvaluator.Slots, 0, uEvaluator.Procedure.ParamCount
    End If
End Sub

Private Function pvGetLogExpression(sText As String) As String
    Dim lPos            As Long
    Dim lStart          As Long
    Dim lEnd            As Long

    lPos = 1
    pvGetLogExpression = """"""
    Do
        lStart = InStr(lPos, sText, "{")
        lEnd = 0
        If lStart > 0 Then
            lEnd = InStr(lStart, sText, "}")
        End If
        If lEnd = 0 Then
            lStart = Len(sText) + 1
        End If
        If lStart > lPos Then
            pvGetLogExpression = pvGetLogExpression & " & """ & Replace(Mid$(sText, lPos, lStart - lPos), """", """""") & """"
        End If
        If lEnd > 0 Then
            pvGetLogExpression = pvGetLogExpression & " & CStr(" & Mid$(sText, lStart + 1, lEnd - lStart - 1) & ")"
        End If
        lPos = lEnd + 1
    Loop While lEnd > 0
End Function

Private Sub pvInitBreakpoint(uBreak As UcsBreakType, ByVal lFile As Long, ByVal lLine As Long)
    Dim uEmpty          As UcsBreakType

    m_lLastId = m_lLastId + 1
    uBreak = uEmpty
    uBreak.Id = m_lLastId
    uBreak.File = lFile
    uBreak.Line = lLine
End Sub

'--- a condition that has an error always stops, and GetBreakpointRules shows the error
Private Sub pvCompileBreakpoint(uBreak As UcsBreakType, ByVal lVersion As Long)
    Dim uEmpty          As UcsEvaluatorType
    Dim sError          As String

    uBreak.IsCompiled = True
    uBreak.Error = vbNullString
    uBreak.ConditionCode = uEmpty
    uBreak.LogCode = uEmpty
    If LenB(uBreak.Condition) <> 0 Then
        If pvCompileEvaluator(lVersion, uBreak.Condition, uBreak.ConditionCode, uBreak.Error) Then
            uBreak.ConditionCode.Index = pvAddVersion()
        End If
    End If
    If LenB(uBreak.Log) <> 0 Then
        If pvCompileEvaluator(lVersion, pvGetLogExpression(uBreak.Log), uBreak.LogCode, sError) Then
            uBreak.LogCode.Index = pvAddVersion()
        Else
            uBreak.Error = sError
        End If
    End If
End Sub

Private Sub pvSendBreakpoints(Optional ByVal UntilLine As Long, Optional ByVal UntilFile As Long)
    Dim uList           As UcsMessage
    Dim uUntil          As UcsBreakType
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim uMessage        As UcsMessage

    If m_eState <> ucsSesStopped Then
        Exit Sub
    End If
    ClearMessage uList
    '--- the first one for a line is used, and this one has no rules
    If UntilLine <> 0 Then
        pvInitBreakpoint uUntil, UntilFile, UntilLine
        pvAddBreakpoint uList, lCount, uUntil
    End If
    For lIdx = 1 To m_lBreaks
        pvAddBreakpoint uList, lCount, m_aBreaks(lIdx)
    Next
    StartMessage uMessage, ucsMsgSetBreakpoints
    pvAddTypes uMessage
    AddLong uMessage, lCount
    AddMessage uMessage, uList
    If Not SendPipeMessage(m_hPipe, uMessage) Then
        m_eState = ucsSesLost
    End If
End Sub

Private Sub pvAddBreakpoint(uList As UcsMessage, lCount As Long, uBreak As UcsBreakType)
    Dim lIdx            As Long
    Dim lStatement      As Long

    For lIdx = 1 To m_lRoutines
        If Not m_aRoutines(lIdx).IsDeleted And Not m_aRoutines(lIdx).HasErrors And m_aRoutines(lIdx).Index <> 0 And m_aRoutines(lIdx).File = uBreak.File Then
            lStatement = pvFindLine(m_aRoutines(lIdx).Index, uBreak.Line)
            If lStatement <> 0 Then
                If Not uBreak.IsCompiled Then
                    pvCompileBreakpoint uBreak, m_aRoutines(lIdx).Index
                End If
                AddLong uList, m_aRoutines(lIdx).Index
                AddLong uList, lStatement
                AddLong uList, uBreak.Id
                AddLong uList, uBreak.Hits
                pvAddEvaluator uList, uBreak.ConditionCode
                pvAddEvaluator uList, uBreak.LogCode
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

'--- compiles and replaces only the procedures that have changed. False if there is something else. WithOlder also takes those that
'--- are not as in the kept program since an earlier edit, or because they use a variable that has changed
Private Function pvUpdateProcedures(ByVal lFile As Long, aNew() As String, Optional ByVal WithOlder As Boolean) As Boolean
    Dim aEdited()       As UcsEditedType
    Dim lEdited         As Long
    Dim lIdx            As Long
    Dim lUnit           As Long
    Dim aChanges()      As UcsEditedType
    Dim lChanges        As Long
    Dim aProcedures()   As UcsProcedure
    Dim uDiags          As UcsDiagnostics
    Dim bCompiled       As Boolean
    Dim aRoutines()     As Long
    Dim aWeights()      As Long
    Dim aMap()          As Long

    If m_oCompiler Is Nothing Then
        Exit Function
    ElseIf Not m_oCompiler.frHasState Then
        Exit Function
    End If
    ReDim aEdited(1 To 16) As UcsEditedType
    If Not AddChanges(lFile, m_aFiles(lFile).Lines, aNew, aEdited, lEdited) Then
        Exit Function
    End If
    pvKeepProgram
    For lIdx = 1 To UBound(m_uKept.Files)
        If m_uMaps.Files(lIdx) = lFile Then
            lUnit = lIdx
        End If
    Next
    If lUnit = 0 Then
        Exit Function
    End If
    bCompiled = m_oCompiler.frCompileChanges(lUnit, aNew, aEdited, lEdited, aChanges, lChanges, aProcedures, uDiags)
    pvMapAdded
    If Not bCompiled Then
        Exit Function
    End If
    ReDim aRoutines(0 To lChanges) As Long
    For lIdx = 1 To lChanges
        If (WithOlder Or pvIsEdited(aEdited, lEdited, aChanges(lIdx).NewFirst)) And LenB(aProcedures(lIdx).Name) <> 0 Then
            aProcedures(lIdx).File = lFile
            pvRenumberLocals aProcedures(lIdx), m_uMaps
            aRoutines(lIdx) = pvFindEditedRoutine(aProcedures(lIdx))
            If aRoutines(lIdx) = 0 Then
                Exit Function
            End If
        End If
    Next
    '--- from here on nothing can fail
    m_lEdited = lFile
    pvGetWeights aWeights
    MapChanges m_aFiles(lFile).Lines, aNew, aEdited, lEdited, aWeights, aMap
    pvClearPatch
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).File = lFile And Not m_aRoutines(lIdx).IsDeleted Then
            m_aRoutines(lIdx).StartLine = aMap(m_aRoutines(lIdx).StartLine)
            m_aRoutines(lIdx).EndLine = aMap(m_aRoutines(lIdx).EndLine)
        End If
    Next
    m_aFiles(lFile).Lines = aNew
    pvMoveLines aMap
    pvReplaceDiagnostics lFile, uDiags
    For lIdx = 1 To lChanges
        If aRoutines(lIdx) = 0 Then
            '--- it is the same as before this edit
        ElseIf aProcedures(lIdx).HasErrors Then
            pvBreakRoutine aRoutines(lIdx), aProcedures(lIdx), True
        Else
            pvRenumberCode aProcedures(lIdx), m_uKept, m_uMaps
            pvReplaceRoutine aRoutines(lIdx), aProcedures(lIdx), True
        End If
    Next
    m_bEdited = True
    pvSendPatch
    pvUpdateProcedures = True
End Function

'--- variables of a module or private ones of a class that are new, gone or have another type, with the procedures that use them
Private Function pvUpdateDeclarations(ByVal lFile As Long, aNew() As String) As Boolean
    Dim aResult()       As String
    Dim aMap()          As Long
    Dim aItems()        As UcsDeclarationType
    Dim lItems          As Long
    Dim lIdx            As Long
    Dim lUnit           As Long
    Dim aAffected()     As Boolean
    Dim aClasses()      As Long
    Dim lClasses        As Long
    Dim lGlobals        As Long
    Dim lOld            As Long
    Dim lOrder          As Long

    If m_oCompiler Is Nothing Then
        Exit Function
    ElseIf Not m_oCompiler.frHasState Then
        Exit Function
    ElseIf Not MapDeclarations(m_aFiles(lFile).Lines, aNew, aResult, aMap, aItems, lItems) Then
        Exit Function
    End If
    pvKeepProgram
    For lIdx = 1 To UBound(m_uKept.Files)
        If m_uMaps.Files(lIdx) = lFile Then
            lUnit = lIdx
        End If
    Next
    If lUnit = 0 Then
        Exit Function
    End If
    lGlobals = m_uKept.GlobalCount
    If Not m_oCompiler.frTakeDeclarations(lUnit, aNew, aAffected, aClasses, lClasses) Then
        Exit Function
    End If
    '--- the same file with other lines between its procedures
    m_lEdited = lFile
    pvClearPatch
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).File = lFile And Not m_aRoutines(lIdx).IsDeleted Then
            m_aRoutines(lIdx).StartLine = aMap(m_aRoutines(lIdx).StartLine)
            m_aRoutines(lIdx).EndLine = aMap(m_aRoutines(lIdx).EndLine)
        End If
    Next
    m_aFiles(lFile).Lines = aResult
    pvMoveLines aMap
    pvMapAdded
    For lIdx = lGlobals To m_uKept.GlobalCount - 1
        '--- with another type it gets the value of the old one
        lOld = pvFindGlobal(m_uKept.Globals(lIdx).Name, m_uMaps.Files(m_uKept.Globals(lIdx).File))
        m_uKept.Globals(lIdx).DataType = pvMapType(m_uKept, m_uMaps, m_uKept.Globals(lIdx).DataType)
        If pvHasGlobalType(lOld, m_uKept.Globals(lIdx).DataType) Then
            '--- it was missing while the text had an error
            m_uMaps.Globals(lIdx) = lOld
        Else
            lOrder = pvFindOrder(lFile, aResult, m_uKept.Globals(lIdx).Name, lOld)
            If lOld >= 0 Then
                pvDeleteGlobal lOld
            End If
            m_uMaps.Globals(lIdx) = m_lGlobals
            pvAddGlobal m_uKept.Globals(lIdx).Name, m_uMaps.Files(m_uKept.Globals(lIdx).File), m_uKept.Globals(lIdx).DataType, lOld
            m_aGlobals(m_lGlobals - 1).Order = lOrder
        End If
    Next
    For lIdx = 0 To lGlobals - 1
        If m_uKept.Globals(lIdx).DataType = ucsTypNone Then
            m_uMaps.Globals(lIdx) = -1
        End If
    Next
    For lIdx = 1 To lClasses
        m_oCompiler.frGetType aClasses(lIdx), m_uKept.Types(aClasses(lIdx))
        m_uMaps.Fields(aClasses(lIdx)).Count = 0
        pvUpdateClass m_uKept, m_uMaps, aClasses(lIdx)
        m_aTypeStates(m_uMaps.Types(aClasses(lIdx))).IsDirty = True
    Next
    m_bHasOldCode = True
    m_bEdited = True
    pvSendPatch
    For lIdx = 1 To UBound(aAffected)
        If aAffected(lIdx) And lIdx <> lUnit Then
            If Not pvUpdateProcedures(m_uMaps.Files(lIdx), m_aFiles(m_uMaps.Files(lIdx)).Lines, WithOlder:=True) Then
                Exit Function
            End If
        End If
    Next
    If pvUpdateProcedures(lFile, aNew, WithOlder:=True) Then
        pvDropGlobals
        pvUpdateDeclarations = True
    End If
End Function

Private Function pvHasGlobalType(ByVal lGlobal As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    If lGlobal >= 0 Then
        pvHasGlobalType = (m_aGlobals(lGlobal).DataType = eType)
    End If
End Function

'--- a new variable is listed after the one before it in the file, and those that come after it move
Private Function pvFindOrder(ByVal lFile As Long, aLines() As String, sName As String, ByVal lOld As Long) As Long
    Dim aNames()        As String
    Dim lNames          As Long
    Dim lName           As Long
    Dim lIdx            As Long
    Dim lOther          As Long

    If lOld >= 0 Then
        pvFindOrder = m_aGlobals(lOld).Order
        Exit Function
    End If
    ListVariables aLines, aNames, lNames
    For lName = 1 To lNames
        If StrComp(aNames(lName), sName, vbTextCompare) = 0 Then
            Exit For
        End If
    Next
    pvFindOrder = -1
    For lIdx = lName - 1 To 1 Step -1
        lOther = pvFindGlobal(aNames(lIdx), lFile)
        If lOther >= 0 Then
            pvFindOrder = m_aGlobals(lOther).Order + 1
            Exit For
        End If
    Next
    If pvFindOrder < 0 Then
        '--- the first one, before the others of this file and of the next ones
        pvFindOrder = m_lGlobals
        For lOther = 0 To m_lGlobals - 1
            If m_aGlobals(lOther).File >= lFile And m_aGlobals(lOther).Order < pvFindOrder Then
                pvFindOrder = m_aGlobals(lOther).Order
            End If
        Next
    End If
    For lOther = 0 To m_lGlobals - 1
        If m_aGlobals(lOther).Order >= pvFindOrder Then
            m_aGlobals(lOther).Order = m_aGlobals(lOther).Order + 1
        End If
    Next
End Function

'--- variables that are not in the kept program any more. With an error in the text a declaration may only seem to be missing
Private Sub pvDropGlobals()
    Dim aKeep()         As Boolean
    Dim lIdx            As Long

    If m_uDiags.Count = 0 Then
        ReDim aKeep(0 To m_lGlobals) As Boolean
        For lIdx = 0 To m_uKept.GlobalCount - 1
            If m_uMaps.Globals(lIdx) >= 0 Then
                aKeep(m_uMaps.Globals(lIdx)) = True
            End If
        Next
        For lIdx = 0 To m_lGlobals - 1
            If Not aKeep(lIdx) And Not m_aGlobals(lIdx).IsDeleted Then
                pvDeleteGlobal lIdx
            End If
        Next
    End If
End Sub

Private Function pvIsEdited(aEdited() As UcsEditedType, ByVal lEdited As Long, ByVal lLine As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To lEdited
        If aEdited(lIdx).NewFirst = lLine Then
            pvIsEdited = True
        End If
    Next
End Function

'--- 0 if its code cannot be replaced under the same number, or if it is coming back after it was deleted
Private Function pvFindEditedRoutine(uProcedure As UcsProcedure) As Long
    Dim lIdx            As Long

    For lIdx = 1 To m_lRoutines
        With m_aRoutines(lIdx)
            If .File = uProcedure.File And Not .IsDeleted And .Index <> 0 Then
                If StrComp(.Name, uProcedure.Name, vbTextCompare) = 0 Then
                    If Not .IsReturning And pvIsSameSignature(m_aVersions(.Index).Procedure, uProcedure) Then
                        pvFindEditedRoutine = lIdx
                    End If
                    Exit For
                End If
            End If
        End With
    Next
End Function

Private Sub pvReplaceDiagnostics(ByVal lFile As Long, uDiags As UcsDiagnostics)
    Dim uOld            As UcsDiagnostics
    Dim uEmpty          As UcsDiagnostics
    Dim lIdx            As Long

    uOld = m_uDiags
    m_uDiags = uEmpty
    For lIdx = 1 To uOld.Count
        If uOld.Items(lIdx).File <> lFile Then
            pvAddDiagnostic uOld.Items(lIdx), uOld.Items(lIdx).File
        End If
    Next
    For lIdx = 1 To uDiags.Count
        pvAddDiagnostic uDiags.Items(lIdx), lFile
    Next
    SortDiagnostics m_uDiags
End Sub

Private Sub pvAddDiagnostic(uItem As UcsDiagnostic, ByVal lFile As Long)
    AddDiagnostic m_uDiags, uItem.Number, uItem.Line, uItem.Column, File:=lFile
    m_uDiags.Items(m_uDiags.Count).Text = uItem.Text
End Sub

'--- returns the number of the start procedure in the compiled program
Private Function pvUpdateText(ByVal lFile As Long, sText As String) As Long
    Dim aNew()          As String
    Dim aWeights()      As Long
    Dim aMap()          As Long
    Dim oCompiler       As cCompiler
    Dim lIdx            As Long
    Dim uProgram        As UcsProgram
    Dim uMaps           As UcsMapsType
    Dim aGood()         As Boolean

    m_lEdited = lFile
    SplitLines sText, aNew
    ReDim aMap(0 To UBound(m_aFiles(lFile).Lines)) As Long
    pvGetWeights aWeights
    MapLines m_aFiles(lFile).Lines, 1, UBound(m_aFiles(lFile).Lines), aNew, 1, UBound(aNew), aWeights, aMap
    If m_oStart Is Nothing Then
        Set oCompiler = New cCompiler
        For lIdx = 1 To m_lFiles
            oCompiler.frAddText m_aFiles(lIdx).Name, IIf(lIdx = lFile, Join(aNew, vbCrLf), SourceText(File:=lIdx))
        Next
        '--- the first text of a file is used
        For lIdx = 1 To m_lUnsaved
            oCompiler.frAddText m_aUnsaved(lIdx).Name, m_aUnsaved(lIdx).Text
        Next
        oCompiler.CompileFile m_aFiles(1).Name, Debugging:=True, KeepState:=True
    Else
        Set oCompiler = m_oStart
    End If
    Set m_oCompiler = oCompiler
    m_bMapped = False
    m_bEdited = False
    oCompiler.frGetProgram uProgram
    oCompiler.frGetDiagnostics m_uDiags
    pvUpdateText = uProgram.StartProcedure
    ReportProgress STR_STARTING, Share:=0
    pvClearPatch
    m_sResourceFile = uProgram.ResourceFile
    m_sTitle = oCompiler.frGetSetting("Title")
    pvMapFiles oCompiler, uProgram, uMaps
    ReportProgress STR_STARTING, Share:=0.2
    For lIdx = 1 To m_uDiags.Count
        m_uDiags.Items(lIdx).File = uMaps.Files(m_uDiags.Items(lIdx).File)
    Next
    pvMapTypes uProgram, uMaps, True
    ReportProgress STR_STARTING, Share:=0.3
    For lIdx = 1 To uProgram.ProcedureCount
        pvRenumberLocals uProgram.Procedures(lIdx), uMaps
    Next
    pvMatchRoutines uProgram, aNew, aWeights, aMap
    m_aFiles(lFile).Lines = aNew
    pvMoveLines aMap
    pvReviveRoutines uProgram
    pvUpdateGlobals uProgram
    m_bHasOldCode = (m_lVersions > 0)
    pvMapGlobals uProgram, uMaps
    '--- all procedures get their numbers before the calls to them are changed
    ReDim aGood(0 To m_lRoutines) As Boolean
    ReDim uMaps.Procedures(0 To uProgram.ProcedureCount) As Long
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).Fresh <> 0 Then
            aGood(lIdx) = pvAssignVersion(lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh))
            uMaps.Procedures(m_aRoutines(lIdx).Fresh) = m_aRoutines(lIdx).Index
        End If
    Next
    pvUpdateMethods uProgram, uMaps
    For lIdx = 1 To m_lRoutines
        If m_aRoutines(lIdx).Fresh <> 0 Then
            If uProgram.Procedures(m_aRoutines(lIdx).Fresh).HasErrors Then
                pvBreakRoutine lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh), aGood(lIdx)
            Else
                pvRenumberCode uProgram.Procedures(m_aRoutines(lIdx).Fresh), uProgram, uMaps
                pvReplaceRoutine lIdx, uProgram.Procedures(m_aRoutines(lIdx).Fresh), aGood(lIdx)
            End If
        ElseIf m_aRoutines(lIdx).HasErrors And Not m_aRoutines(lIdx).IsDeleted Then
            pvBreakVersions lIdx
        End If
        ReportProgress STR_STARTING, Share:=0.4 + 0.25 * lIdx / m_lRoutines
    Next
    '--- also for a procedure that is changed alone later
    m_bHasOldCode = True
    pvSendPatch
End Function

'--- numbers

'--- files that are new in the program are added
Private Sub pvMapFiles(oCompiler As cCompiler, uProgram As UcsProgram, uMaps As UcsMapsType)
    Dim lIdx            As Long
    Dim lFile           As Long
    Dim aFiles()        As Long

    ReDim uMaps.Files(0 To UBound(uProgram.Files)) As Long
    For lFile = 1 To m_lFiles
        InternName m_aFiles(lFile).Name
    Next
    For lIdx = 1 To UBound(uProgram.Files)
        InternName uProgram.Files(lIdx)
    Next
    ReDim aFiles(0 To GetNameCount()) As Long
    For lFile = m_lFiles To 1 Step -1
        aFiles(InternName(m_aFiles(lFile).Name)) = lFile
    Next
    For lIdx = 1 To UBound(uProgram.Files)
        lFile = aFiles(InternName(uProgram.Files(lIdx)))
        If lFile = 0 Then
            m_lFiles = m_lFiles + 1
            If m_lFiles > UBound(m_aFiles) Then
                ReDim Preserve m_aFiles(1 To 2 * m_lFiles) As UcsFileType
            End If
            lFile = m_lFiles
            aFiles(InternName(uProgram.Files(lIdx))) = lFile
            m_aFiles(lFile).Name = uProgram.Files(lIdx)
            SplitLines oCompiler.frGetText(lIdx), m_aFiles(lFile).Lines
        End If
        uMaps.Files(lIdx) = lFile
    Next
    For lIdx = 1 To uProgram.ProcedureCount
        uProgram.Procedures(lIdx).File = uMaps.Files(uProgram.Procedures(lIdx).File)
    Next
    For lIdx = 0 To uProgram.GlobalCount - 1
        uProgram.Globals(lIdx).File = uMaps.Files(uProgram.Globals(lIdx).File)
    Next
    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount - 1
        uProgram.Types(lIdx).File = uMaps.Files(uProgram.Types(lIdx).File)
    Next
End Sub

'--- how a variable of another file is written, if it has the usual prefix
Private Function pvGetUnitPrefix(ByVal lFile As Long) As String
    If lFile > 1 Then
        pvGetUnitPrefix = Mid$(m_aFiles(lFile).Name, InStrRev(m_aFiles(lFile).Name, "\") + 1)
        If InStrRev(pvGetUnitPrefix, ".") > 1 Then
            pvGetUnitPrefix = Left$(pvGetUnitPrefix, InStrRev(pvGetUnitPrefix, ".") - 1)
        End If
        pvGetUnitPrefix = pvGetUnitPrefix & "."
    End If
End Function

'--- bUpdate changes the classes too, otherwise they are only found
Private Sub pvMapTypes(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal bUpdate As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    ReDim uMaps.Types(LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount) As Long
    ReDim uMaps.Fields(LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount) As UcsFieldMapType
    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount - 1
        pvMapType uProgram, uMaps, eType
    Next
    For lIdx = 0 To uProgram.GlobalCount - 1
        uProgram.Globals(lIdx).DataType = pvMapType(uProgram, uMaps, uProgram.Globals(lIdx).DataType)
    Next
    If bUpdate Then
        For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount - 1
            If uProgram.Types(eType).Kind = ucsKndClass Then
                pvUpdateClass uProgram, uMaps, eType
            End If
        Next
    End If
End Sub

Private Function pvMapType(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    Dim uType           As UcsTypeInfo
    Dim eFound          As UcsDataTypeEnum

    pvMapType = eType
    If eType < LNG_TYPE_FIRST Then
        Exit Function
    ElseIf uMaps.Types(eType) <> 0 Then
        pvMapType = uMaps.Types(eType)
        Exit Function
    End If
    uType = uProgram.Types(eType)
    If uType.Kind = ucsKndArray Or uType.Kind = ucsKndSink Then
        uType.ElementType = pvMapType(uProgram, uMaps, uType.ElementType)
    End If
    eFound = pvFindType(uType)
    If uType.Kind = ucsKndRecord Then
        pvMapRecord uProgram, uMaps, uType, eFound
    End If
    If eFound = ucsTypNone Then
        If uType.Kind = ucsKndClass Or uType.Kind = ucsKndSink Then
            '--- the fields come later, because they can have any type
            uType.FieldCount = 0
            uType.MethodCount = 0
            uType.Size = 0
        End If
        eFound = pvAddType(uType)
    End If
    m_aTypeStates(eFound).IsAddressed = m_aTypeStates(eFound).IsAddressed Or uType.IsAddressed
    uMaps.Types(eType) = eFound
    pvMapType = eFound
End Function

Private Function pvAddType(uType As UcsTypeInfo) As UcsDataTypeEnum
    pvAddType = LNG_TYPE_FIRST + m_lTypes
    If pvAddType > UBound(m_aTypes) Then
        ReDim Preserve m_aTypes(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 2 * m_lTypes) As UcsTypeInfo
        ReDim Preserve m_aTypeStates(LNG_TYPE_FIRST To LNG_TYPE_FIRST + 2 * m_lTypes) As UcsTypeStateType
    End If
    m_lTypes = m_lTypes + 1
    m_aTypes(pvAddType) = uType
    m_aTypeStates(pvAddType).IsOld = False
    m_aTypeStates(pvAddType).IsAddressed = False
    m_aTypeStates(pvAddType).IsDirty = True
    m_aTypeStates(pvAddType).Levels = 0
    m_aTypeStates(pvAddType).PlaceCount = 0
End Function

'--- a UDT or a class is found by its name, others by what they are
Private Function pvFindType(uType As UcsTypeInfo) As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    pvFindType = ucsTypNone
    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_lTypes - 1
        If m_aTypes(eType).Kind = uType.Kind And Not m_aTypeStates(eType).IsOld Then
            Select Case uType.Kind
            Case ucsKndArray
                If m_aTypes(eType).ElementType = uType.ElementType And m_aTypes(eType).DimCount = uType.DimCount Then
                    For lIdx = 0 To 2 * uType.DimCount - 1
                        If m_aTypes(eType).Bounds(lIdx) <> uType.Bounds(lIdx) Then
                            Exit For
                        End If
                    Next
                    If lIdx = 2 * uType.DimCount Then
                        pvFindType = eType
                    End If
                End If
            Case ucsKndFixedString
                If m_aTypes(eType).Length = uType.Length Then
                    pvFindType = eType
                End If
            Case ucsKndExternal
                If m_aTypes(eType).Name = uType.Name Then
                    pvFindType = eType
                End If
            Case Else
                If m_aTypes(eType).File = uType.File And (uType.Kind <> ucsKndSink Or m_aTypes(eType).ElementType = uType.ElementType) Then
                    If pvIsSameName(m_aTypes(eType).Path, uType.Path) Then
                        pvFindType = eType
                    End If
                End If
            End Select
            If pvFindType <> ucsTypNone Then
                Exit Function
            End If
        End If
    Next
End Function

'--- a UDT with other fields becomes a new type, and the values are moved to it. While the text has errors the
'--- fields that seem to be missing are kept
Private Sub pvMapRecord(uProgram As UcsProgram, uMaps As UcsMapsType, uType As UcsTypeInfo, eFound As UcsDataTypeEnum)
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim eNew            As UcsDataTypeEnum
    Dim lField          As Long

    For lIdx = 1 To uType.FieldCount
        uType.Fields(lIdx).DataType = pvMapType(uProgram, uMaps, uType.Fields(lIdx).DataType)
        If uType.Fields(lIdx).DataType <> ucsTypNone Then
            lCount = lCount + 1
            uType.Fields(lCount) = uType.Fields(lIdx)
        End If
    Next
    uType.FieldCount = lCount
    If eFound <> ucsTypNone And m_uDiags.Count > 0 Then
        For lIdx = 1 To m_aTypes(eFound).FieldCount
            If Not pvIsOldType(m_aTypes(eFound).Fields(lIdx).DataType) Then
                If pvFindField(uType, m_aTypes(eFound).Fields(lIdx).Name) = 0 Then
                    uType.FieldCount = uType.FieldCount + 1
                    ReDim Preserve uType.Fields(1 To uType.FieldCount) As UcsFieldType
                    uType.Fields(uType.FieldCount) = m_aTypes(eFound).Fields(lIdx)
                End If
            End If
        Next
    End If
    If eFound <> ucsTypNone Then
        If uType.FieldCount = m_aTypes(eFound).FieldCount Then
            For lIdx = 1 To uType.FieldCount
                lField = lIdx
                If m_uDiags.Count > 0 Then
                    lField = pvFindField(m_aTypes(eFound), uType.Fields(lIdx).Name)
                End If
                If lField = 0 Then
                    Exit For
                ElseIf uType.Fields(lIdx).DataType <> m_aTypes(eFound).Fields(lField).DataType Or StrComp(uType.Fields(lIdx).Name, m_aTypes(eFound).Fields(lField).Name, vbTextCompare) <> 0 Then
                    Exit For
                End If
            Next
            If lIdx > uType.FieldCount Then
                Exit Sub
            End If
        End If
    End If
    eNew = pvAddType(uType)
    CalcLayout m_aTypes, eNew
    If eFound <> ucsTypNone Then
        m_aTypeStates(eFound).IsOld = True
        If m_aTypeStates(eFound).IsAddressed Then
            m_cNotes.Add "The program uses the address of '" & uType.Name & "' values. An address taken before this edit is no longer valid"
        End If
    End If
    eFound = eNew
End Sub

Private Function pvIsOldType(ByVal eType As UcsDataTypeEnum) As Boolean
    If GetTypeKind(m_aTypes, eType) = ucsKndArray Then
        pvIsOldType = pvIsOldType(m_aTypes(eType).ElementType)
    ElseIf eType >= LNG_TYPE_FIRST Then
        pvIsOldType = m_aTypeStates(eType).IsOld
    End If
End Function

'--- True for a UDT that was replaced by the other one, or for arrays of them
Private Function pvIsSuccessor(ByVal eOld As UcsDataTypeEnum, ByVal eNew As UcsDataTypeEnum) As Boolean
    If eOld = eNew Then
        pvIsSuccessor = True
    ElseIf GetTypeKind(m_aTypes, eOld) = ucsKndRecord And GetTypeKind(m_aTypes, eNew) = ucsKndRecord Then
        pvIsSuccessor = (m_aTypes(eOld).File = m_aTypes(eNew).File And StrComp(m_aTypes(eOld).Path, m_aTypes(eNew).Path, vbTextCompare) = 0)
    ElseIf GetTypeKind(m_aTypes, eOld) = ucsKndArray And GetTypeKind(m_aTypes, eNew) = ucsKndArray Then
        pvIsSuccessor = pvIsSuccessor(m_aTypes(eOld).ElementType, m_aTypes(eNew).ElementType)
    End If
End Function

'--- the last one, because a deleted field can have the same name as a new one
Private Function pvFindField(uType As UcsTypeInfo, sName As String) As Long
    Dim lIdx            As Long

    For lIdx = uType.FieldCount To 1 Step -1
        If pvIsSameName(uType.Fields(lIdx).Name, sName) Then
            pvFindField = lIdx
            If Not uType.Fields(lIdx).IsDeleted Then
                Exit For
            End If
        End If
    Next
End Function

'--- the fields of a class keep their places. New and retyped ones follow in a separate block, so that objects that
'--- exist already can get it
Private Sub pvUpdateClass(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal eType As UcsDataTypeEnum)
    Dim eClass          As UcsDataTypeEnum
    Dim bFirst          As Boolean
    Dim aKeep()         As Boolean
    Dim lIdx            As Long
    Dim uField          As UcsFieldType
    Dim lField          As Long
    Dim lOffset         As Long

    eClass = uMaps.Types(eType)
    With m_aTypes(eClass)
        bFirst = (m_aTypeStates(eClass).Levels = 0 And .FieldCount = 0)
        ReDim Preserve .Fields(1 To .FieldCount + uProgram.Types(eType).FieldCount + 1) As UcsFieldType
        ReDim aKeep(1 To UBound(.Fields)) As Boolean
        For lIdx = 1 To uProgram.Types(eType).FieldCount
            uField = uProgram.Types(eType).Fields(lIdx)
            uField.DataType = pvMapType(uProgram, uMaps, uField.DataType)
            lField = 0
            If Not bFirst Then
                lField = pvFindClassField(m_aTypes(eClass), uField)
            End If
            If uField.DataType = ucsTypNone Then
                '--- an error, the old field stays as it is
                lField = pvFindField(m_aTypes(eClass), uField.Name)
            ElseIf lField = 0 Then
                If Not bFirst Then
                    uField.Level = m_aTypeStates(eClass).Levels + 1
                    uField.Source = pvFindField(m_aTypes(eClass), uField.Name)
                    uField.Offset = lOffset
                End If
                lOffset = uField.Offset + 4
                If GetTypeKind(m_aTypes, uField.DataType) <> ucsKndArray Then
                    lOffset = uField.Offset + ((GetTypeSize(m_aTypes, uField.DataType) + 3) \ 4) * 4
                End If
                .FieldCount = .FieldCount + 1
                lField = .FieldCount
                .Fields(lField) = uField
            End If
            If lField <> 0 Then
                aKeep(lField) = True
                .Fields(lField).IsPublic = uField.IsPublic
                .Fields(lField).IsDeleted = False
            End If
        Next
        For lIdx = 1 To .FieldCount
            If Not aKeep(lIdx) And (m_uDiags.Count = 0 Or pvIsReplaced(m_aTypes(eClass), lIdx)) Then
                .Fields(lIdx).IsDeleted = True
            End If
        Next
        If bFirst Then
            .Size = lOffset
        ElseIf lOffset > 0 Then
            m_aTypeStates(eClass).Levels = m_aTypeStates(eClass).Levels + 1
        End If
    End With
End Sub

'--- a field with the same name and type, also one that was deleted earlier
Private Function pvFindClassField(uType As UcsTypeInfo, uField As UcsFieldType) As Long
    Dim lIdx            As Long

    For lIdx = uType.FieldCount To 1 Step -1
        If uType.Fields(lIdx).DataType = uField.DataType Then
            If pvIsSameName(uType.Fields(lIdx).Name, uField.Name) Then
                pvFindClassField = lIdx
                Exit For
            End If
        End If
    Next
End Function

Private Function pvIsReplaced(uType As UcsTypeInfo, ByVal lField As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = lField + 1 To uType.FieldCount
        If uType.Fields(lIdx).Source = lField Then
            pvIsReplaced = True
            Exit For
        End If
    Next
End Function

'--- the procedures of the classes, after all of them have their numbers
Private Sub pvUpdateMethods(uProgram As UcsProgram, uMaps As UcsMapsType)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lField          As Long
    Dim eKind           As UcsMemberEnum

    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + uProgram.TypeCount - 1
        If uProgram.Types(eType).Kind = ucsKndClass Or uProgram.Types(eType).Kind = ucsKndSink Then
            With m_aTypes(uMaps.Types(eType))
                .MethodCount = uProgram.Types(eType).MethodCount
                .Methods = uProgram.Types(eType).Methods
                For lIdx = 1 To .MethodCount
                    .Methods(lIdx).Procedure = uMaps.Procedures(.Methods(lIdx).Procedure)
                    .Methods(lIdx).Foreign = uMaps.Procedures(.Methods(lIdx).Foreign)
                    If LenB(.InterfaceId) = 0 Then
                        .Methods(lIdx).Target = uMaps.Procedures(.Methods(lIdx).Target)
                    End If
                Next
                .InterfaceCount = uProgram.Types(eType).InterfaceCount
                .Interfaces = uProgram.Types(eType).Interfaces
                For lIdx = 1 To .InterfaceCount
                    .Interfaces(lIdx) = uMaps.Types(.Interfaces(lIdx))
                Next
                .BaseField = 0
                .ObjectField = 0
                If uProgram.Types(eType).Kind = ucsKndSink Then
                    If uProgram.Types(eType).BaseField <> 0 Then
                        .BaseField = uMaps.Types(uProgram.Types(eType).BaseField)
                    End If
                ElseIf uProgram.Types(eType).BaseField <> 0 Then
                    .BaseField = pvFindField(m_aTypes(uMaps.Types(eType)), uProgram.Types(eType).Fields(uProgram.Types(eType).BaseField).Name)
                End If
                If uProgram.Types(eType).ObjectField <> 0 Then
                    .ObjectField = pvFindField(m_aTypes(uMaps.Types(eType)), uProgram.Types(eType).Fields(uProgram.Types(eType).ObjectField).Name)
                End If
                If uProgram.Types(eType).SlotCount > 0 Then
                    .SlotBase = uProgram.Types(eType).SlotBase
                    .SlotCount = uProgram.Types(eType).SlotCount
                    .Slots = uProgram.Types(eType).Slots
                    For lIdx = 0 To .SlotCount - 1
                        If .Slots(lIdx) < 0 Then
                            ReadFieldSlot .Slots(lIdx), lField, eKind
                            .Slots(lIdx) = GetFieldSlot(pvFindField(m_aTypes(uMaps.Types(eType)), uProgram.Types(eType).Fields(lField).Name), eKind)
                        End If
                    Next
                Else
                    .SlotCount = 0
                End If
                pvKeepPlaces m_aTypes(uMaps.Types(eType)), m_aTypeStates(uMaps.Types(eType)), uProgram, eType
                .Initialize = uMaps.Procedures(uProgram.Types(eType).Initialize)
                .Terminate = uMaps.Procedures(uProgram.Types(eType).Terminate)
            End With
            m_aTypeStates(uMaps.Types(eType)).IsDirty = True
        ElseIf uProgram.Types(eType).FirstMethod <> 0 And uMaps.Types(eType) <> ucsTypNone Then
            '--- a class can start to implement an interface that the program already knows
            If m_aTypes(uMaps.Types(eType)).FirstMethod = 0 Then
                m_aTypes(uMaps.Types(eType)).FirstMethod = uProgram.Types(eType).FirstMethod
                m_aTypes(uMaps.Types(eType)).MethodCount = uProgram.Types(eType).MethodCount
                m_aTypes(uMaps.Types(eType)).Methods = uProgram.Types(eType).Methods
                m_aTypeStates(uMaps.Types(eType)).IsDirty = True
            End If
        End If
    Next
End Sub

'--- the types that the program does not have yet, and the procedures that pvAddMethods has found
Private Sub pvAddTypes(uMessage As UcsMessage)
    Dim eType           As UcsDataTypeEnum
    Dim lCount          As Long

    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_lTypes - 1
        lCount = lCount - m_aTypeStates(eType).IsDirty
    Next
    AddLong uMessage, lCount
    For eType = LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_lTypes - 1
        If m_aTypeStates(eType).IsDirty Then
            AddLong uMessage, eType
            AddTypeInfo uMessage, m_aTypes(eType)
            m_aTypeStates(eType).IsDirty = False
        End If
    Next
    AddLong uMessage, m_lMethods
    If m_lMethods > 0 Then
        AddMessage uMessage, m_uMethods
        m_lMethods = 0
    End If
End Sub

'--- what is at each place of the table of a class: the number of a procedure, a negative one for a variable, 0 for nothing
Private Sub pvGetPlaces(uType As UcsTypeInfo, aPlaces() As Long)
    Dim lIdx            As Long

    ReDim aPlaces(0 To uType.SlotCount) As Long
    For lIdx = 0 To uType.SlotCount - 1
        aPlaces(lIdx) = uType.Slots(lIdx)
        If aPlaces(lIdx) > 0 Then
            aPlaces(lIdx) = uType.Methods(aPlaces(lIdx)).Procedure
        End If
    Next
End Sub

'--- machine code of the program can have the addresses of methods from before an edit. They stay at their places, also when a
'--- method is missing for a while, and new ones come after them
Private Sub pvKeepPlaces(uType As UcsTypeInfo, uState As UcsTypeStateType, uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum)
    Dim aNew()          As Long
    Dim aSlots()        As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim aMoved()        As Long

    pvGetPlaces uType, aNew
    lCount = uState.PlaceCount
    If lCount = 0 Then
        uState.Places = aNew
        uState.PlaceCount = uType.SlotCount
        Exit Sub
    ElseIf lCount = uType.SlotCount Then
        For lIdx = 0 To lCount - 1
            If uState.Places(lIdx) <> aNew(lIdx) Then
                Exit For
            End If
        Next
        If lIdx = lCount Then
            Exit Sub
        End If
    End If
    ReDim Preserve uState.Places(0 To lCount + uType.SlotCount) As Long
    ReDim aSlots(0 To lCount + uType.SlotCount) As Long
    ReDim aMoved(0 To uType.MethodCount) As Long
    For lIdx = 0 To lCount - 1
        aSlots(lIdx) = uState.Places(lIdx)
        If aSlots(lIdx) > 0 Then
            aSlots(lIdx) = 0
            For lJdx = 1 To uType.MethodCount
                If uType.Methods(lJdx).Procedure = uState.Places(lIdx) Then
                    aSlots(lIdx) = lJdx
                    aMoved(lJdx) = lIdx
                    Exit For
                End If
            Next
        End If
    Next
    For lIdx = 0 To uType.SlotCount - 1
        For lJdx = 0 To uState.PlaceCount - 1
            If uState.Places(lJdx) = aNew(lIdx) Then
                Exit For
            End If
        Next
        If lJdx = uState.PlaceCount And aNew(lIdx) <> 0 Then
            uState.Places(lCount) = aNew(lIdx)
            aSlots(lCount) = uType.Slots(lIdx)
            If aNew(lIdx) > 0 Then
                aMoved(uType.Slots(lIdx)) = lCount
            End If
            lCount = lCount + 1
        End If
    Next
    For lIdx = 0 To uType.SlotCount - 1
        If aNew(lIdx) > 0 Then
            lJdx = uProgram.Types(eType).Methods(uType.Slots(lIdx)).Foreign
            If lJdx > 0 Then
                pvMoveForeign uProgram.Procedures(lJdx), aMoved(uType.Slots(lIdx)) - lIdx
            End If
        End If
    Next
    uState.PlaceCount = lCount
    uType.Slots = aSlots
    uType.SlotCount = lCount
End Sub

'--- the procedure that calls a method through the table has the place in the text of the call, see mdNative.AddNativeCall
Private Sub pvMoveForeign(uProcedure As UcsProcedure, ByVal lPlaces As Long)
    Dim lIdx            As Long
    Dim aParts()        As String

    For lIdx = 0 To uProcedure.ConstantCount - 1
        If VarType(uProcedure.Constants(lIdx)) = vbString Then
            aParts = Split(uProcedure.Constants(lIdx), "|")
            If UBound(aParts) = 3 Then
                aParts(3) = CLng(aParts(3)) + lPlaces * 4
                uProcedure.Constants(lIdx) = Join(aParts, "|")
            End If
        End If
    Next
End Sub

Private Sub pvMapGlobals(uProgram As UcsProgram, uMaps As UcsMapsType)
    Dim lIdx            As Long

    ReDim uMaps.Globals(0 To uProgram.GlobalCount) As Long
    For lIdx = 0 To uProgram.GlobalCount - 1
        uMaps.Globals(lIdx) = pvFindGlobal(uProgram.Globals(lIdx).Name, uProgram.Globals(lIdx).File)
    Next
End Sub

Private Sub pvMapProcedures(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim lRoutine        As Long
    Dim lCount          As Long

    ReDim Preserve uMaps.Procedures(0 To uProgram.ProcedureCount) As Long
    For lIdx = lFirst To uProgram.ProcedureCount
        '--- they are in almost the same order
        For lCount = 1 To m_lRoutines
            lRoutine = lRoutine Mod m_lRoutines + 1
            If Not m_aRoutines(lRoutine).IsDeleted And m_aRoutines(lRoutine).Name = uProgram.Procedures(lIdx).Name And m_aRoutines(lRoutine).File = uProgram.Procedures(lIdx).File Then
                uMaps.Procedures(lIdx) = m_aRoutines(lRoutine).Index
                Exit For
            End If
        Next
    Next
End Sub

'--- an evaluator can be the first to use a method of an interface without IDispatch
Private Sub pvAddMethods(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim lIndex          As Long

    For lIdx = lFirst To uProgram.ProcedureCount
        If uMaps.Procedures(lIdx) = 0 And uProgram.Procedures(lIdx).IsLibrary And uProgram.Procedures(lIdx).StartLine = 0 Then
            pvRenumberLocals uProgram.Procedures(lIdx), uMaps
            pvRenumberCode uProgram.Procedures(lIdx), uProgram, uMaps
            pvAddRoutine
            lIndex = pvAddVersion()
            m_aRoutines(m_lRoutines).Name = uProgram.Procedures(lIdx).Name
            m_aRoutines(m_lRoutines).File = uProgram.Procedures(lIdx).File
            m_aRoutines(m_lRoutines).Index = lIndex
            m_aRoutines(m_lRoutines).Source = lIndex
            pvSetVersion lIndex, m_lRoutines, uProgram.Procedures(lIdx)
            uMaps.Procedures(lIdx) = lIndex
            If m_lMethods = 0 Then
                ClearMessage m_uMethods
            End If
            AddLong m_uMethods, lIndex
            AddProcedure m_uMethods, m_aVersions(lIndex).Procedure
            m_lMethods = m_lMethods + 1
        End If
    Next
End Sub

Private Sub pvRenumberLocals(uProcedure As UcsProcedure, uMaps As UcsMapsType)
    Dim lIdx            As Long

    For lIdx = 0 To uProcedure.LocalCount - 1
        If uProcedure.Locals(lIdx).DataType >= LNG_TYPE_FIRST Then
            uProcedure.Locals(lIdx).DataType = uMaps.Types(uProcedure.Locals(lIdx).DataType)
        End If
    Next
End Sub

'--- from the numbers of the compiled program to those of the session
Private Sub pvRenumberCode(uProcedure As UcsProcedure, uProgram As UcsProgram, uMaps As UcsMapsType)
    Dim lPos            As Long
    Dim lValue          As Long

    With uProcedure
        Do While lPos < .CodeSize
            lValue = .Code(lPos + 1)
            Select Case GetOpcodeOperand(.Code(lPos))
            Case ucsOpdNone
                lPos = lPos - 1
            Case ucsOpdGlobal
                .Code(lPos + 1) = uMaps.Globals(lValue)
            Case ucsOpdProc
                .Code(lPos + 1) = uMaps.Procedures(lValue)
            Case ucsOpdType
                If lValue >= LNG_TYPE_FIRST Then
                    .Code(lPos + 1) = uMaps.Types(lValue)
                End If
            Case ucsOpdField
                .Code(lPos + 1) = pvMapField(uProgram, uMaps, lValue \ LNG_TYPE_FACTOR, lValue Mod LNG_TYPE_FACTOR)
            End Select
            lPos = lPos + 2
        Loop
    End With
End Sub

'--- a field is searched by its name only once, the code can use it thousands of times
Private Function pvMapField(uProgram As UcsProgram, uMaps As UcsMapsType, ByVal eType As UcsDataTypeEnum, ByVal lField As Long) As Long
    If uMaps.Fields(eType).Count = 0 Then
        uMaps.Fields(eType).Count = uProgram.Types(eType).FieldCount
        ReDim uMaps.Fields(eType).Numbers(0 To uProgram.Types(eType).FieldCount) As Long
    End If
    If uMaps.Fields(eType).Numbers(lField) = 0 And Not m_bHasOldCode And lField <= m_aTypes(uMaps.Types(eType)).FieldCount Then
        '--- all fields have their first numbers
        If pvIsSameName(m_aTypes(uMaps.Types(eType)).Fields(lField).Name, uProgram.Types(eType).Fields(lField).Name) Then
            uMaps.Fields(eType).Numbers(lField) = lField
        End If
    End If
    If uMaps.Fields(eType).Numbers(lField) = 0 Then
        uMaps.Fields(eType).Numbers(lField) = pvFindField(m_aTypes(uMaps.Types(eType)), uProgram.Types(eType).Fields(lField).Name)
    End If
    pvMapField = uMaps.Types(eType) * LNG_TYPE_FACTOR + uMaps.Fields(eType).Numbers(lField)
End Function

'--- the program that is kept is compiled again only if the compiler was used for something else
Private Sub pvKeepProgram()
    Dim lIdx            As Long
    Dim uEmpty          As UcsMapsType

    If Not m_oCompiler Is Nothing Then
        If Not m_oCompiler.frHasState Then
            Set m_oCompiler = Nothing
        End If
    End If
    If m_oCompiler Is Nothing Then
        Set m_oCompiler = New cCompiler
        For lIdx = 1 To m_lFiles
            m_oCompiler.frAddText m_aFiles(lIdx).Name, SourceText(File:=lIdx)
        Next
        m_oCompiler.CompileFile m_aFiles(1).Name, Debugging:=True, KeepState:=True
        m_bMapped = False
        m_bEdited = False
    End If
    If Not m_bMapped Then
        m_oCompiler.frGetProgram m_uKept
        m_uMaps = uEmpty
        pvMapFiles m_oCompiler, m_uKept, m_uMaps
        pvMapTypes m_uKept, m_uMaps, False
        pvMapGlobals m_uKept, m_uMaps
        pvMapProcedures m_uKept, m_uMaps, 1
        pvAddMethods m_uKept, m_uMaps, 1
        '--- their code is not needed any more
        ReDim m_uKept.Procedures(1 To m_uKept.ProcedureCount + 1) As UcsProcedure
        m_bMapped = True
    End If
End Sub

'--- numbers for what the last expression has added to the kept program
Private Sub pvMapAdded()
    Dim lTypes          As Long
    Dim lGlobals        As Long
    Dim lProcedures     As Long
    Dim lIdx            As Long

    lTypes = m_uKept.TypeCount
    lGlobals = m_uKept.GlobalCount
    lProcedures = m_uKept.ProcedureCount
    m_oCompiler.frGetAdded m_uKept
    If m_uKept.TypeCount > lTypes Then
        ReDim Preserve m_uMaps.Types(LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_uKept.TypeCount) As Long
        ReDim Preserve m_uMaps.Fields(LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_uKept.TypeCount) As UcsFieldMapType
        For lIdx = LNG_TYPE_FIRST + lTypes To LNG_TYPE_FIRST + m_uKept.TypeCount - 1
            m_uKept.Types(lIdx).File = m_uMaps.Files(m_uKept.Types(lIdx).File)
        Next
        For lIdx = LNG_TYPE_FIRST + lTypes To LNG_TYPE_FIRST + m_uKept.TypeCount - 1
            pvMapType m_uKept, m_uMaps, lIdx
        Next
    End If
    For lIdx = LNG_TYPE_FIRST To LNG_TYPE_FIRST + m_uKept.TypeCount - 1
        If m_uKept.Types(lIdx).IsAddressed And m_uMaps.Types(lIdx) <> ucsTypNone Then
            m_aTypeStates(m_uMaps.Types(lIdx)).IsAddressed = True
        End If
    Next
    If m_uKept.GlobalCount > lGlobals Then
        ReDim Preserve m_uMaps.Globals(0 To m_uKept.GlobalCount) As Long
        For lIdx = lGlobals To m_uKept.GlobalCount - 1
            m_uMaps.Globals(lIdx) = pvFindGlobal(m_uKept.Globals(lIdx).Name, m_uMaps.Files(m_uKept.Globals(lIdx).File))
        Next
    End If
    If m_uKept.ProcedureCount > lProcedures Then
        For lIdx = lProcedures + 1 To m_uKept.ProcedureCount
            m_uKept.Procedures(lIdx).File = m_uMaps.Files(m_uKept.Procedures(lIdx).File)
        Next
        pvMapProcedures m_uKept, m_uMaps, lProcedures + 1
        pvAddMethods m_uKept, m_uMaps, lProcedures + 1
    End If
End Sub

'--- compiles an expression or a statement with the variables of a version of a procedure
Private Function pvCompileEvaluator(ByVal lVersion As Long, sText As String, uEvaluator As UcsEvaluatorType, sError As String, Optional ByVal IsStatement As Boolean, Optional ByVal HoldsValue As Boolean, Optional ByVal Statement As Long, Optional ByVal OnlyReads As Boolean) As Boolean
    Dim sSource         As String
    Dim lUnit           As Long
    Dim eClass          As UcsDataTypeEnum
    Dim bCompiled       As Boolean
    Dim lIdx            As Long

    pvKeepProgram
    sSource = "Private Function " & STR_EVALUATE & "() As String" & vbCrLf & STR_EVALUATE & " = CStr((" & sText & "))" & vbCrLf & "End Function"
    If IsStatement Then
        sSource = "Private Sub " & STR_EVALUATE & "()" & vbCrLf & sText & vbCrLf & "End Sub"
    ElseIf HoldsValue Then
        '--- Array takes an object as it is, not its default member
        sSource = "Private Function " & STR_EVALUATE & "() As Variant" & vbCrLf & "Dim " & STR_VALUE & " As Variant" & vbCrLf & STR_VALUE & " = Array(" & sText & ")" & vbCrLf & _
            STR_EVALUATE & " = Array(" & STR_VALUE & "(0), TypeName(" & STR_VALUE & "(0)))" & vbCrLf & "End Function"
    End If
    eClass = ucsTypNone
    With m_aRoutines(m_aVersions(lVersion).Routine)
        For lIdx = 1 To UBound(m_uKept.Files)
            If m_uMaps.Files(lIdx) = .File Then
                lUnit = lIdx
            End If
        Next
        If Not .IsDeleted And pvHasMe(lVersion) Then
            eClass = m_aVersions(lVersion).Procedure.Locals(0).DataType
        End If
    End With
    uEvaluator.DataType = ucsTypNone
    If lUnit = 0 Then
        sError = STR_ERR_EVALUATE
        Exit Function
    End If
    pvSetScope m_oCompiler, lVersion, sText, Statement
    bCompiled = m_oCompiler.frCompileEvaluator(lUnit, eClass, sSource, uEvaluator.Procedure, sError, OnlyReads:=OnlyReads)
    pvMapAdded
    If Not bCompiled Then
        Exit Function
    End If
    sError = vbNullString
    With uEvaluator
        .Procedure.File = m_uMaps.Files(.Procedure.File)
        pvRenumberLocals .Procedure, m_uMaps
        pvRenumberCode .Procedure, m_uKept, m_uMaps
        .DataType = m_oCompiler.frGetAddressType()
        If .DataType >= LNG_TYPE_FIRST Then
            .DataType = m_uMaps.Types(.DataType)
        End If
        ReDim .Slots(0 To .Procedure.ParamCount) As Long
        For lIdx = 0 To .Procedure.ParamCount - 1
            If .Procedure.Locals(lIdx).Name = STR_WITH Then
                .Slots(lIdx) = m_aVersions(lVersion).Procedure.Statements(Statement).WithSlot
            Else
                .Slots(lIdx) = pvFindVersionSlot(lVersion, .Procedure.Locals(lIdx).Name)
            End If
        Next
    End With
    pvCompileEvaluator = True
End Function

Private Function pvHasMe(ByVal lVersion As Long) As Boolean
    With m_aVersions(lVersion).Procedure
        If .ParamCount > 0 Then
            pvHasMe = (.Locals(0).Name = STR_ME)
        End If
    End With
End Function

'--- the variables of the frame. Those of a UDT that was replaced can be used after the call has moved to new code
'--- with a statement also the With around it, for names that start with a dot
Private Sub pvSetScope(oCompiler As cCompiler, ByVal lVersion As Long, sText As String, ByVal lStatement As Long)
    Dim aLocals()       As UcsVariable
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sWithName       As String
    Dim aNames()        As String

    With m_aVersions(lVersion).Procedure
        ReDim aLocals(0 To .LocalCount + 1) As UcsVariable
        For lIdx = 0 To .LocalCount - 1
            '--- in a call of the function itself its name is not the result
            If LenB(.Locals(lIdx).Name) <> 0 And Left$(.Locals(lIdx).Name, 1) <> " " And .Locals(lIdx).Name <> STR_ME And (lIdx <> .ResultSlot Or InStr(1, sText, .Locals(lIdx).Name & "(", vbTextCompare) = 0) Then
                If Not pvIsOldType(.Locals(lIdx).DataType) Then
                    aLocals(lCount) = .Locals(lIdx)
                    lCount = lCount + 1
                End If
            End If
        Next
        If lStatement > 0 Then
            sWithName = .Statements(lStatement).WithName
            lIdx = .Statements(lStatement).WithSlot
            If lIdx >= 0 Then
                If Not pvIsOldType(.Locals(lIdx).DataType) Then
                    aLocals(lCount) = .Locals(lIdx)
                    aLocals(lCount).Name = STR_WITH
                    lCount = lCount + 1
                End If
            End If
        End If
    End With
    ReDim aNames(0 To m_lFiles) As String
    For lIdx = 1 To m_lFiles
        aNames(lIdx) = m_aFiles(lIdx).Name
    Next
    oCompiler.frSetScope m_aTypes, aNames, aLocals, lCount, sWithName
End Sub

'--- a parameter that has moved has its address in a variable with a space before the name, see cCompiler.pvPlaceParameters
Private Function pvFindVersionSlot(ByVal lVersion As Long, sName As String) As Long
    Dim lIdx            As Long

    pvFindVersionSlot = -1
    With m_aVersions(lVersion).Procedure
        For lIdx = 0 To .LocalCount - 1
            If StrComp(.Locals(lIdx).Name, " " & sName, vbTextCompare) = 0 Then
                pvFindVersionSlot = lIdx
                Exit Function
            ElseIf pvFindVersionSlot < 0 Then
                If StrComp(.Locals(lIdx).Name, sName, vbTextCompare) = 0 Then
                    pvFindVersionSlot = lIdx
                End If
            End If
        Next
    End With
    If pvFindVersionSlot < 0 Then
        pvFindVersionSlot = 0
    End If
End Function

'--- matching procedures and variables
'--- lines that matter more when it is not clear which one was kept
Private Sub pvGetWeights(aWeights() As Long)
    Dim lIdx            As Long

    ReDim aWeights(0 To UBound(m_aFiles(m_lEdited).Lines)) As Long
    For lIdx = 1 To m_lBreaks
        If m_aBreaks(lIdx).File = m_lEdited Then
            aWeights(m_aBreaks(lIdx).Line) = 1
        End If
    Next
    For lIdx = m_lFrames - 1 To 0 Step -1
        If FrameFile(lIdx) = m_lEdited Then
            aWeights(FrameLine(lIdx)) = 2 + Abs(lIdx = 0)
        End If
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
    Dim lIdx            As Long

    StartMessage uMessage, ucsMsgPatch
    AddText uMessage, m_sResourceFile
    pvAddTypes uMessage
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
    If pvSendCommand(uMessage) Then
        pvSendBreakpoints
        For lIdx = 1 To m_lWatches
            pvCompileWatch m_aWatches(lIdx)
        Next
        If m_lWatches > 0 Then
            pvSendWatches
        End If
    End If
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
            lFresh = pvFindProcedure(uProgram, m_aRoutines(lRoutine), lFresh)
            If lFresh <> 0 Then
                m_aRoutines(lRoutine).Fresh = lFresh
                aFound(lFresh) = True
            End If
        End If
    Next
    For lRoutine = 1 To m_lRoutines
        If Not m_aRoutines(lRoutine).IsDeleted And m_aRoutines(lRoutine).Fresh = 0 And Not pvIsMethod(lRoutine) Then
            lLine = m_aRoutines(lRoutine).StartLine
            If m_aRoutines(lRoutine).File = m_lEdited Then
                lLine = aMap(lLine)
            End If
            For lFresh = 1 To uProgram.ProcedureCount
                If Not aFound(lFresh) And lLine <> 0 And uProgram.Procedures(lFresh).StartLine = lLine And uProgram.Procedures(lFresh).File = m_aRoutines(lRoutine).File Then
                    m_aRoutines(lRoutine).Fresh = lFresh
                    aFound(lFresh) = True
                    Exit For
                End If
            Next
            If m_aRoutines(lRoutine).Fresh = 0 Then
                '--- an error in its first line is not a reason to lose a procedure
                If pvHasErrorOnLine(lLine, m_aRoutines(lRoutine).File) Then
                    m_aRoutines(lRoutine).HasErrors = True
                    m_aRoutines(lRoutine).StartLine = lLine
                    If m_aRoutines(lRoutine).File = m_lEdited Then
                        m_aRoutines(lRoutine).EndLine = aMap(m_aRoutines(lRoutine).EndLine)
                    End If
                Else
                    pvDeleteRoutine lRoutine
                End If
            End If
        End If
    Next
    '--- the latest one of the same name comes back
    For lRoutine = m_lRoutines To 1 Step -1
        If m_aRoutines(lRoutine).IsDeleted And m_aRoutines(lRoutine).Fresh = 0 Then
            lFresh = pvFindProcedure(uProgram, m_aRoutines(lRoutine), 0)
            If lFresh <> 0 Then
                If Not aFound(lFresh) Then
                    m_aRoutines(lRoutine).Fresh = lFresh
                    aFound(lFresh) = True
                End If
            End If
        End If
    Next
    For lFresh = 1 To uProgram.ProcedureCount
        If Not aFound(lFresh) And LenB(uProgram.Procedures(lFresh).Name) <> 0 Then
            pvAddRoutine
            m_aRoutines(m_lRoutines).Fresh = lFresh
        End If
    Next
    For lRoutine = 1 To m_lRoutines
        If m_aRoutines(lRoutine).Fresh <> 0 Then
            pvUpdateRoutine m_aRoutines(lRoutine), uProgram.Procedures(m_aRoutines(lRoutine).Fresh), aNew, aWeights, aMap
        End If
    Next
End Sub

Private Sub pvAddRoutine()
    If m_lRoutines = UBound(m_aRoutines) Then
        ReDim Preserve m_aRoutines(1 To 2 * m_lRoutines) As UcsRoutineType
    End If
    m_lRoutines = m_lRoutines + 1
End Sub

'--- one that is not in the text, see pvAddMethods. Old versions of other procedures can still call it
Private Function pvIsMethod(ByVal lRoutine As Long) As Boolean
    With m_aRoutines(lRoutine)
        If .StartLine = 0 And .Index <> 0 Then
            pvIsMethod = m_aVersions(.Index).Procedure.IsLibrary
        End If
    End With
End Function

'--- the search starts after lStart, because most of them are in the same order
Private Function pvFindProcedure(uProgram As UcsProgram, uRoutine As UcsRoutineType, ByVal lStart As Long) As Long
    Dim lCount          As Long

    For lCount = 1 To uProgram.ProcedureCount
        lStart = lStart Mod uProgram.ProcedureCount + 1
        If uProgram.Procedures(lStart).File = uRoutine.File Then
            If pvIsSameName(uProgram.Procedures(lStart).Name, uRoutine.Name) Then
                pvFindProcedure = lStart
                Exit For
            End If
        End If
    Next
End Function

Private Sub pvUpdateRoutine(uRoutine As UcsRoutineType, uProcedure As UcsProcedure, aNew() As String, aWeights() As Long, aMap() As Long)
    If uRoutine.File = m_lEdited And uRoutine.StartLine > 0 And uRoutine.EndLine >= uRoutine.StartLine And Not uRoutine.IsDeleted Then
        '--- a procedure keeps its lines when it is moved or when the same lines were added after it
        If aMap(uRoutine.StartLine) <> uProcedure.StartLine Or aMap(uRoutine.EndLine) <> uProcedure.EndLine Then
            MapLines m_aFiles(m_lEdited).Lines, uRoutine.StartLine, uRoutine.EndLine, aNew, uProcedure.StartLine, uProcedure.EndLine, aWeights, aMap
        End If
    End If
    uRoutine.Name = uProcedure.Name
    uRoutine.File = uProcedure.File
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
            .Text(lIdx) = m_aFiles(.File).Lines(lOffset + lIdx)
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
                MapLines .Text, 1, UBound(.Text), m_aFiles(.File).Lines, .StartLine, .EndLine, aWeights, aMap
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

Private Function pvHasErrorOnLine(ByVal lLine As Long, ByVal lFile As Long) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_uDiags.Count
        If m_uDiags.Items(lIdx).Line = lLine And m_uDiags.Items(lIdx).File = lFile Then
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
        If m_aBreaks(lIdx).File <> m_lEdited Then
            lCount = lCount + 1
            m_aBreaks(lCount) = m_aBreaks(lIdx)
        ElseIf aMap(m_aBreaks(lIdx).Line) > 0 Then
            lCount = lCount + 1
            m_aBreaks(lCount) = m_aBreaks(lIdx)
            m_aBreaks(lCount).Line = aMap(m_aBreaks(lIdx).Line)
        End If
    Next
    m_lBreaks = lCount
    For lIdx = 1 To m_lBreaks
        m_aBreaks(lIdx).IsCompiled = False
    Next
End Sub

'--- False for a deleted procedure, for one of another file and for the number that Evaluate uses
Private Function pvHasLines(ByVal lVersion As Long) As Boolean
    If m_aVersions(lVersion).Routine <> 0 Then
        With m_aRoutines(m_aVersions(lVersion).Routine)
            pvHasLines = (Not .IsDeleted And .File = m_lEdited)
        End With
    End If
End Function

Private Sub pvUpdateGlobals(uProgram As UcsProgram)
    Dim aKeep()         As Boolean
    Dim lFresh          As Long
    Dim lOld            As Long

    ReDim aKeep(0 To m_lGlobals + uProgram.GlobalCount) As Boolean
    For lFresh = 0 To uProgram.GlobalCount - 1
        lOld = pvFindGlobal(uProgram.Globals(lFresh).Name, uProgram.Globals(lFresh).File)
        If lOld >= 0 Then
            If uProgram.Globals(lFresh).DataType = m_aGlobals(lOld).DataType Or uProgram.Globals(lFresh).DataType = ucsTypNone Then
                aKeep(lOld) = True
            Else
                pvDeleteGlobal lOld
            End If
        End If
        If uProgram.Globals(lFresh).DataType <> ucsTypNone And Not aKeep(IIf(lOld < 0, m_lGlobals, lOld)) Then
            aKeep(m_lGlobals) = True
            pvAddGlobal uProgram.Globals(lFresh).Name, uProgram.Globals(lFresh).File, uProgram.Globals(lFresh).DataType, lOld
        End If
        lOld = pvFindGlobal(uProgram.Globals(lFresh).Name, uProgram.Globals(lFresh).File)
        If lOld >= 0 Then
            m_aGlobals(lOld).Order = lFresh
        End If
    Next
    '--- with an error in the text a declaration may only seem to be missing
    If m_uDiags.Count = 0 Then
        For lOld = 0 To m_lGlobals - 1
            If Not aKeep(lOld) And Not m_aGlobals(lOld).IsDeleted Then
                pvDeleteGlobal lOld
            End If
        Next
    End If
End Sub

Private Sub pvAddGlobal(sName As String, ByVal lFile As Long, ByVal eType As UcsDataTypeEnum, ByVal lOld As Long)
    If m_lGlobals > UBound(m_aGlobals) Then
        ReDim Preserve m_aGlobals(0 To 2 * m_lGlobals - 1) As UcsGlobalType
    End If
    m_aGlobals(m_lGlobals).Name = sName
    m_aGlobals(m_lGlobals).File = lFile
    m_aGlobals(m_lGlobals).DataType = eType
    m_cGlobals.Add m_lGlobals, pvGetGlobalKey(m_lGlobals)
    m_lGlobals = m_lGlobals + 1
    AddLong m_uPatch.Globals, eType
    AddLong m_uPatch.Globals, lOld
    m_uPatch.GlobalCount = m_uPatch.GlobalCount + 1
End Sub

'--- m_cGlobals has only those that are still there, so each of its keys is a name that a file has once
Private Sub pvDeleteGlobal(ByVal lGlobal As Long)
    m_aGlobals(lGlobal).IsDeleted = True
    m_cGlobals.Remove pvGetGlobalKey(lGlobal)
End Sub

Private Function pvGetGlobalKey(ByVal lGlobal As Long) As String
    pvGetGlobalKey = m_aGlobals(lGlobal).File & "|" & m_aGlobals(lGlobal).Name
End Function

'--- most names have another length, which is much faster to see
Private Function pvIsSameName(sFirst As String, sSecond As String) As Boolean
    If LenB(sFirst) = LenB(sSecond) Then
        pvIsSameName = (StrComp(sFirst, sSecond, vbTextCompare) = 0)
    End If
End Function

Private Function pvFindGlobal(sName As String, ByVal lFile As Long) As Long
    Dim vGlobal         As Variant

    pvFindGlobal = -1
    If SearchCollection(m_cGlobals, lFile & "|" & sName, vGlobal) Then
        pvFindGlobal = vGlobal
    End If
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

    If uOld.ParamCount <> uNew.ParamCount Or uOld.IsCDecl <> uNew.IsCDecl Or GetResultType(uOld) <> GetResultType(uNew) Then
        Exit Function
    End If
    For lIdx = 0 To uNew.ParamCount - 1
        If uOld.Locals(lIdx).DataType <> uNew.Locals(lIdx).DataType Or uOld.Locals(lIdx).IsByRef <> uNew.Locals(lIdx).IsByRef Then
            Exit Function
        End If
    Next
    pvIsSameSignature = True
End Function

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
    If m_bHasOldCode Then
        For lIdx = 1 To m_lVersions
            If m_aVersions(lIdx).Routine = lRoutine And m_aVersions(lIdx).NewIndex = 0 And lIdx <> lIndex Then
                pvReplaceVersion lIdx, lIndex
            End If
        Next
    End If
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
        If Not IsSameConstant(uOld.Constants(lIdx), uNew.Constants(lIdx)) Then
            Exit Function
        End If
    Next
    '--- the name of a variable is checked too, because a renamed one starts empty
    For lIdx = 0 To uNew.LocalCount - 1
        If uOld.Locals(lIdx).DataType <> uNew.Locals(lIdx).DataType Then
            Exit Function
        End If
        If lIdx <> uNew.ResultSlot Then
            If LCase$(uOld.Locals(lIdx).Name) <> LCase$(uNew.Locals(lIdx).Name) Then
                Exit Function
            End If
        End If
        If lIdx < uNew.ParamCount Then
            If uOld.Locals(lIdx).IsOptional <> uNew.Locals(lIdx).IsOptional Or uOld.Locals(lIdx).IsParamArray <> uNew.Locals(lIdx).IsParamArray Or Not IsSameConstant(uOld.Locals(lIdx).Value, uNew.Locals(lIdx).Value) Then
                Exit Function
            End If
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
        With m_aVersions(lOld).Procedure.Locals(pvMapSlot)
            If .IsByRef And pvIsSuccessor(.DataType, uSlot.DataType) Then
                Exit Function
            End If
        End With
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

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_cNotes = New Collection
    m_bPausesByKey = True
End Sub

Private Sub Class_Terminate()
    EndSession
End Sub
