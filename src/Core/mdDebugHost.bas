Attribute VB_Name = "mdDebugHost"
'=========================================================================
'
' VeryBasic
'
' Debug agent. Runs the program in its own process and obeys the debugger
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- for CreateFile
Private Const OPEN_EXISTING                 As Long = 3
Private Const GENERIC_READ                  As Long = &H80000000
Private Const GENERIC_WRITE                 As Long = &H40000000
Private Const INVALID_HANDLE_VALUE          As Long = -1
'--- for MapViewOfFile
Private Const FILE_MAP_WRITE                As Long = 2

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CreateFile Lib "kernel32" Alias "CreateFileW" (ByVal lpFileName As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As Long) As LongPtr
Private Declare Function OpenFileMapping Lib "kernel32" Alias "OpenFileMappingW" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_PIPE_PREFIX            As String = "\\.\pipe\"

Private Const LNG_MAX_FRAMES            As Long = 200

'=========================================================================
' Functions
'=========================================================================

'--- sName is the name of the pipe and of the shared memory with the pause request
Public Function RunDebugHost(sName As String) As Boolean
    Dim hPipe           As LongPtr
    Dim hMapping        As LongPtr
    Dim lpView          As LongPtr
    Dim uMessage        As UcsMessage

    hPipe = CreateFile(StrPtr(STR_PIPE_PREFIX & sName), GENERIC_READ Or GENERIC_WRITE, 0, 0, OPEN_EXISTING, 0, 0)
    hMapping = OpenFileMapping(FILE_MAP_WRITE, 0, StrPtr(sName))
    If hPipe = INVALID_HANDLE_VALUE Or hMapping = 0 Then
        Exit Function
    End If
    lpView = MapViewOfFile(hMapping, FILE_MAP_WRITE, 0, 0, 4)
    If lpView = 0 Then
        Exit Function
    End If
    InitVm Flags:=lpView \ 4
    StartMessage uMessage, ucsMsgHello
    AddLong uMessage, LNG_PROTOCOL_VERSION
    AddLong uMessage, LNG_BYTECODE_FORMAT
    RunDebugHost = SendPipeMessage(hPipe, uMessage)
    Do While ReceivePipeMessage(hPipe, uMessage)
        If Not pvHandleMessage(uMessage) Then
            Exit Do
        End If
        If uMessage.Size > 0 Then
            If Not SendPipeMessage(hPipe, uMessage) Then
                Exit Do
            End If
        End If
    Loop
    TerminateVm
    Call UnmapViewOfFile(lpView)
    Call CloseHandle(hMapping)
    Call CloseHandle(hPipe)
End Function

'--- the message is replaced with the answer, which is empty for some of them
Private Function pvHandleMessage(uMessage As UcsMessage) As Boolean
    Dim lIdx            As Long
    Dim lDepth          As Long

    pvHandleMessage = True
    Select Case ReadLong(uMessage)
    Case ucsMsgPatch
        pvApplyPatch uMessage
        pvAnswerStop uMessage, ucsStpNone
    Case ucsMsgStart
        StartVm ReadLong(uMessage)
        pvAnswerStop uMessage, ResumeVm(ucsRunInto)
    Case ucsMsgResume
        pvAnswerStop uMessage, ResumeVm(ReadLong(uMessage))
    Case ucsMsgSetBreakpoints
        ClearBreakpoints
        For lIdx = ReadLong(uMessage) To 1 Step -1
            lDepth = ReadLong(uMessage)
            AddBreakpoint lDepth, ReadLong(uMessage)
        Next
        ClearMessage uMessage
    Case ucsMsgSetStatement
        SetNextStatement ReadLong(uMessage)
        pvAnswerStop uMessage, ucsStpNone
    Case ucsMsgGetLocals
        lDepth = ReadLong(uMessage)
        StartMessage uMessage, ucsMsgValues
        AddLong uMessage, GetLocalCount(lDepth)
        For lIdx = 0 To GetLocalCount(lDepth) - 1
            AddText uMessage, GetLocalText(lDepth, lIdx)
        Next
    Case ucsMsgGetGlobals
        lDepth = GetGlobalCount()
        StartMessage uMessage, ucsMsgValues
        AddLong uMessage, lDepth
        For lIdx = 0 To lDepth - 1
            AddText uMessage, GetGlobalText(lIdx)
        Next
    Case ucsMsgEvaluate
        pvEvaluate uMessage
    Case Else
        pvHandleMessage = False
    End Select
End Function

Private Sub pvAnswerStop(uMessage As UcsMessage, ByVal eStop As UcsStopEnum)
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim lProcedure      As Long
    Dim lPosition       As Long

    If eStop = ucsStpEnded Then
        StartMessage uMessage, ucsMsgEnded
        AddLong uMessage, GetExitCode()
        Exit Sub
    End If
    StartMessage uMessage, ucsMsgStopped
    AddLong uMessage, eStop
    AddLong uMessage, GetVmError()
    AddText uMessage, GetVmErrorText()
    AddLong uMessage, GetFrameCount()
    lCount = GetFrameCount()
    If lCount > LNG_MAX_FRAMES Then
        lCount = LNG_MAX_FRAMES
    End If
    AddLong uMessage, lCount
    For lIdx = 0 To lCount - 1
        GetFrame lIdx, lProcedure, lPosition
        AddLong uMessage, lProcedure
        AddLong uMessage, lPosition
    Next
End Sub

Private Sub pvApplyPatch(uMessage As UcsMessage)
    Dim lIdx            As Long
    Dim lFrom           As Long
    Dim uProcedure      As UcsProcedure
    Dim lTo             As Long
    Dim aStatementMap() As Long
    Dim aSlotMap()      As Long

    ClearBreakpoints
    For lIdx = ReadLong(uMessage) To 1 Step -1
        AddGlobal ReadLong(uMessage)
        lFrom = ReadLong(uMessage)
        If lFrom >= 0 Then
            ConvertGlobal lFrom, GetGlobalCount() - 1
        End If
    Next
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lFrom = ReadLong(uMessage)
        SaveProcedure lFrom, ReadLong(uMessage)
    Next
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lTo = ReadLong(uMessage)
        ReadProcedure uMessage, uProcedure
        LoadProcedure lTo, uProcedure
    Next
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lFrom = ReadLong(uMessage)
        lTo = ReadLong(uMessage)
        pvReadMap uMessage, aStatementMap, 1
        pvReadMap uMessage, aSlotMap, 0
        ReplaceProcedure lFrom, lTo, aStatementMap, aSlotMap
    Next
    For lIdx = ReadLong(uMessage) To 1 Step -1
        BreakProcedure ReadLong(uMessage)
    Next
    UpdateCurrentFrame
End Sub

Private Sub pvReadMap(uMessage As UcsMessage, aMap() As Long, ByVal lFirst As Long)
    Dim lCount          As Long
    Dim lIdx            As Long

    lCount = ReadLong(uMessage)
    ReDim aMap(lFirst To lFirst + lCount) As Long
    For lIdx = lFirst To lFirst + lCount - 1
        aMap(lIdx) = ReadLong(uMessage)
    Next
End Sub

Private Sub pvEvaluate(uMessage As UcsMessage)
    Dim lDepth          As Long
    Dim lProcedure      As Long
    Dim uProcedure      As UcsProcedure
    Dim aSlots()        As Long
    Dim eStop           As UcsStopEnum
    Dim sResult         As String

    lDepth = ReadLong(uMessage)
    lProcedure = ReadLong(uMessage)
    ReadProcedure uMessage, uProcedure
    pvReadMap uMessage, aSlots, 0
    LoadProcedure lProcedure, uProcedure
    eStop = EvaluateInFrame(lDepth, lProcedure, aSlots, sResult)
    StartMessage uMessage, ucsMsgEvaluated
    AddLong uMessage, eStop
    AddLong uMessage, GetVmError()
    AddText uMessage, GetVmErrorText()
    AddText uMessage, sResult
End Sub
