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
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)
Private Declare Function MapViewOfFile Lib "kernel32" (ByVal hFileMappingObject As LongPtr, ByVal dwDesiredAccess As Long, ByVal dwFileOffsetHigh As Long, ByVal dwFileOffsetLow As Long, ByVal dwNumberOfBytesToMap As LongPtr) As LongPtr
Private Declare Function OpenFileMapping Lib "kernel32" Alias "OpenFileMappingW" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal lpName As LongPtr) As LongPtr
Private Declare Function UnmapViewOfFile Lib "kernel32" (ByVal lpBaseAddress As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_PIPE_PREFIX            As String = "\\.\pipe\"
Private Const LNG_MAX_FRAMES            As Long = 200

Private m_hPipe                     As LongPtr
Private m_eRunMode                  As UcsRunModeEnum
Private m_bResumed                  As Boolean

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
#If Win64 Then
    g_bX64 = True
#End If
    InitVm Flags:=lpView \ 4
    StartMessage uMessage, ucsMsgHello
    AddLong uMessage, LNG_PROTOCOL_VERSION
    AddLong uMessage, LNG_BYTECODE_FORMAT
    m_hPipe = hPipe
    RunDebugHost = SendPipeMessage(hPipe, uMessage)
    pvHandleMessages False
    TerminateVm
    Call UnmapViewOfFile(lpView)
    Call CloseHandle(hMapping)
    Call CloseHandle(hPipe)
End Function

'--- until the debugger ends, or in a nested call until it lets the program run
Private Sub pvHandleMessages(ByVal bNested As Boolean)
    Dim uMessage        As UcsMessage

    m_bResumed = False
    Do While ReceivePipeMessage(m_hPipe, uMessage)
        If Not pvHandleMessage(uMessage, bNested) Or m_bResumed Then
            Exit Do
        End If
        If uMessage.Size > 0 Then
            If Not SendPipeMessage(m_hPipe, uMessage) Then
                Exit Do
            End If
        End If
    Loop
End Sub

'--- the program has stopped in a call that comes from outside. Returns how it continues
Public Function WaitForDebugger(ByVal eStop As UcsStopEnum) As UcsRunModeEnum
    Dim uMessage        As UcsMessage

    pvAnswerStop uMessage, eStop
    SendPipeMessage m_hPipe, uMessage
    pvHandleMessages True
    If Not m_bResumed Then
        Call ExitProcess(0)
    End If
    m_bResumed = False
    WaitForDebugger = m_eRunMode
End Function

'--- an End in such a call
Public Sub EndDebugHost()
    Dim uMessage        As UcsMessage

    If m_hPipe <> 0 Then
        pvAnswerStop uMessage, ucsStpEnded
        SendPipeMessage m_hPipe, uMessage
        pvHandleMessages False
    End If
End Sub

'--- returns False without a debugger
Public Function SendPrintedText(sText As String) As Boolean
    Dim uMessage        As UcsMessage

    If m_hPipe <> 0 Then
        StartMessage uMessage, ucsMsgPrinted
        AddText uMessage, sText
        If SendPipeMessage(m_hPipe, uMessage) Then
            SendPrintedText = ReceivePipeMessage(m_hPipe, uMessage)
        End If
    End If
End Function

'--- the message is replaced with the answer, which is empty for some of them
Private Function pvHandleMessage(uMessage As UcsMessage, ByVal bNested As Boolean) As Boolean
    Dim lIdx            As Long
    Dim sTitle          As String
    Dim lDepth          As Long
    Dim aNumbers()      As Long

    pvHandleMessage = True
    Select Case ReadLong(uMessage)
    Case ucsMsgPatch
        pvApplyPatch uMessage
        pvAnswerStop uMessage, ucsStpNone
    Case ucsMsgStart
        ReleaseHeldItems
        lIdx = ReadLong(uMessage)
        sTitle = ReadText(uMessage)
        If LenB(sTitle) <> 0 Then
            '--- MsgBox shows it when it has no other one
            App.Title = sTitle
        End If
        StartVm lIdx
        pvAnswerStop uMessage, ResumeVm(ucsRunInto)
    Case ucsMsgResume
        ReleaseHeldItems
        If bNested Then
            m_eRunMode = ReadLong(uMessage)
            m_bResumed = True
        Else
            pvAnswerStop uMessage, ResumeVm(ReadLong(uMessage))
        End If
    Case ucsMsgSetBreakpoints
        pvSetBreakpoints uMessage
        ClearMessage uMessage
    Case ucsMsgSetWatches
        pvSetWatches uMessage
    Case ucsMsgSetIgnored
        lDepth = ReadLong(uMessage)
        pvReadMap uMessage, aNumbers, 0
        SetIgnoredErrors lDepth <> 0, aNumbers, UBound(aNumbers)
        ClearMessage uMessage
    Case ucsMsgSetStatement
        lDepth = ReadLong(uMessage)
        If lDepth > 0 Then
            ReleaseHeldItems
        End If
        SetNextStatement lDepth, ReadLong(uMessage)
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
    Case ucsMsgGetVariables
        pvAnswerVariables uMessage
    Case ucsMsgListItems
        pvAnswerItems uMessage
    Case ucsMsgGetStop
        '--- after code that was debugged in the meantime, with edits
        UpdateCurrentFrame
        pvAnswerStop uMessage, ucsStpNone
    Case ucsMsgEvaluate
        pvEvaluate uMessage
    Case Else
        pvHandleMessage = False
    End Select
End Function

'--- of a call, or those of the modules when the depth is -1. A type without a value is for one that was deleted
Private Sub pvAnswerVariables(uMessage As UcsMessage)
    Dim lDepth          As Long
    Dim uList           As UcsInspectList
    Dim lIdx            As Long
    Dim uItem           As UcsInspectItem
    Dim uEmpty          As UcsInspectItem

    lDepth = ReadLong(uMessage)
    If lDepth < 0 Then
        uList.Total = GetGlobalCount()
    Else
        uList.Total = GetLocalCount(lDepth)
    End If
    uList.Count = uList.Total
    ReDim uList.Items(0 To uList.Total) As UcsInspectItem
    For lIdx = 0 To uList.Total - 1
        uItem = uEmpty
        If lDepth < 0 Then
            GetGlobalItem lIdx, uItem
        Else
            GetLocalItem lDepth, lIdx, uItem
        End If
        If uItem.Address <> 0 Then
            DescribeItem uItem
        End If
        uList.Items(lIdx + 1) = uItem
    Next
    pvAddItems uMessage, uList
End Sub

Private Sub pvAnswerItems(uMessage As UcsMessage)
    Dim uParent         As UcsInspectItem
    Dim lFirst          As Long
    Dim uList           As UcsInspectList

    uParent.DataType = ReadLong(uMessage)
    uParent.Address = ReadPointer(uMessage)
    uParent.IsInPlace = (ReadLong(uMessage) <> 0)
    lFirst = ReadLong(uMessage)
    If lFirst < 0 Then
        '--- the variable itself
        DescribeItem uParent
        ReDim uList.Items(1 To 1) As UcsInspectItem
        uList.Items(1) = uParent
        uList.Count = 1
        uList.Total = 1
    Else
        ListItems uParent, lFirst, uList
    End If
    pvAddItems uMessage, uList
End Sub

Private Sub pvAddItems(uMessage As UcsMessage, uList As UcsInspectList)
    Dim lIdx            As Long

    StartMessage uMessage, ucsMsgItems
    AddLong uMessage, uList.Total
    AddLong uMessage, uList.Count
    For lIdx = 1 To uList.Count
        With uList.Items(lIdx)
            AddText uMessage, .Name
            AddText uMessage, .TypeName
            AddText uMessage, .Text
            AddLong uMessage, Abs(.HasItems)
            AddLong uMessage, .DataType
            AddPointer uMessage, .Address
            AddLong uMessage, Abs(.IsInPlace)
        End With
    Next
End Sub

Private Sub pvSetBreakpoints(uMessage As UcsMessage)
    Dim lIdx            As Long
    Dim lProcedure      As Long
    Dim lStatement      As Long
    Dim lId             As Long
    Dim lHits           As Long
    Dim uCondition      As UcsEvaluatorType
    Dim uLog            As UcsEvaluatorType

    ClearBreakpoints
    pvReadTypes uMessage
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lProcedure = ReadLong(uMessage)
        lStatement = ReadLong(uMessage)
        lId = ReadLong(uMessage)
        lHits = ReadLong(uMessage)
        pvReadEvaluator uMessage, uCondition
        pvReadEvaluator uMessage, uLog
        AddBreakpoint lProcedure, lStatement, lId, lHits, uCondition, uLog
    Next
End Sub

'--- the answer has the value of each variable or an error
Private Sub pvSetWatches(uMessage As UcsMessage)
    Dim uAnswer         As UcsMessage
    Dim lIdx            As Long
    Dim lId             As Long
    Dim lFrame          As Long
    Dim eType           As UcsDataTypeEnum
    Dim uAddress        As UcsEvaluatorType
    Dim uValue          As UcsEvaluatorType
    Dim sText           As String

    ClearWatches
    pvReadTypes uMessage
    lIdx = ReadLong(uMessage)
    StartMessage uAnswer, ucsMsgValues
    AddLong uAnswer, lIdx * 2
    For lIdx = lIdx To 1 Step -1
        lId = ReadLong(uMessage)
        lFrame = ReadLong(uMessage)
        eType = ReadLong(uMessage)
        pvReadEvaluator uMessage, uAddress
        pvReadEvaluator uMessage, uValue
        If AddWatch(lId, lFrame, eType, uAddress, uValue, sText) Then
            AddText uAnswer, vbNullString
        Else
            AddText uAnswer, "Error"
        End If
        AddText uAnswer, sText
    Next
    UpdateWatchFlag
    uMessage = uAnswer
End Sub

'--- the code comes only the first time
Private Sub pvReadEvaluator(uMessage As UcsMessage, uEvaluator As UcsEvaluatorType)
    Dim uProcedure      As UcsProcedure

    uEvaluator.Procedure = ReadLong(uMessage)
    If uEvaluator.Procedure <> 0 Then
        If ReadLong(uMessage) <> 0 Then
            ReadProcedure uMessage, uProcedure
            LoadProcedure uEvaluator.Procedure, uProcedure
        End If
        pvReadMap uMessage, uEvaluator.Slots, 0
    End If
End Sub

Private Sub pvAnswerStop(uMessage As UcsMessage, ByVal eStop As UcsStopEnum)
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim lProcedure      As Long
    Dim lPosition       As Long
    Dim uChange         As UcsChangeType

    If eStop = ucsStpEnded Then
        StartMessage uMessage, ucsMsgEnded
        AddLong uMessage, GetExitCode()
        Exit Sub
    End If
    StartMessage uMessage, ucsMsgStopped
    AddLong uMessage, eStop
    AddLong uMessage, GetVmError()
    AddText uMessage, GetVmErrorText()
    AddLong uMessage, Abs(HasErrorHandler())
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
    AddLong uMessage, GetChangeCount()
    For lIdx = 1 To GetChangeCount()
        GetChange lIdx, uChange
        AddLong uMessage, uChange.Id
        AddLong uMessage, Abs(uChange.IsGone)
        AddText uMessage, uChange.OldText
        AddText uMessage, uChange.NewText
        AddLong uMessage, uChange.Procedure
        AddLong uMessage, uChange.Position
    Next
    ClearChanges
    AddLong uMessage, TakeLostCount()
End Sub

Private Sub pvApplyPatch(uMessage As UcsMessage)
    Dim lIdx            As Long
    Dim lFrom           As Long
    Dim uProcedure      As UcsProcedure
    Dim lTo             As Long
    Dim aStatementMap() As Long
    Dim aSlotMap()      As Long

    ClearBreakpoints
    SetResourceFile ReadText(uMessage)
    pvReadTypes uMessage
    For lIdx = ReadLong(uMessage) To 1 Step -1
        AddGlobal ReadLong(uMessage)
        lFrom = ReadLong(uMessage)
        If lFrom >= 0 Then
            ConvertGlobal lFrom, GetGlobalCount() - 1
        End If
    Next
    ForwardFrames
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lFrom = ReadLong(uMessage)
        SaveProcedure lFrom, ReadLong(uMessage)
    Next
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lTo = ReadLong(uMessage)
        ReadProcedure uMessage, uProcedure
        LoadProcedure lTo, uProcedure
    Next
    '--- the changed procedures are new ones
    LinkForeign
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

Private Sub pvReadTypes(uMessage As UcsMessage)
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim uType           As UcsTypeInfo
    Dim lProcedure      As Long
    Dim uProcedure      As UcsProcedure

    lCount = ReadLong(uMessage)
    For lIdx = 1 To lCount
        eType = ReadLong(uMessage)
        ReadTypeInfo uMessage, uType
        SetType eType, uType
    Next
    If lCount > 0 Then
        ExtendInstances
        PrepareTables
    End If
    For lIdx = ReadLong(uMessage) To 1 Step -1
        lProcedure = ReadLong(uMessage)
        ReadProcedure uMessage, uProcedure
        LoadProcedure lProcedure, uProcedure
    Next
    LinkForeign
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
    Dim eType           As UcsDataTypeEnum
    Dim eStop           As UcsStopEnum
    Dim sResult         As String
    Dim lpValue         As LongPtr

    If ReadLong(uMessage) = 0 Then
        ReleaseHeldItems
    End If
    lDepth = ReadLong(uMessage)
    lProcedure = ReadLong(uMessage)
    pvReadTypes uMessage
    ReadProcedure uMessage, uProcedure
    pvReadMap uMessage, aSlots, 0
    LoadProcedure lProcedure, uProcedure
    eType = ReadLong(uMessage)
    eStop = EvaluateInFrame(lDepth, lProcedure, aSlots, sResult, MayStop:=(ReadLong(uMessage) <> 0))
    If eStop = ucsStpEnded And eType <> ucsTypNone Then
        lpValue = sResult
        sResult = FormatMemory(eType, lpValue)
    End If
    If eStop = ucsStpNone Then
        StartMessage uMessage, ucsMsgEnded
        AddLong uMessage, 0
        Exit Sub
    End If
    StartMessage uMessage, ucsMsgEvaluated
    AddLong uMessage, eStop
    AddLong uMessage, GetVmError()
    AddText uMessage, GetVmErrorText()
    AddText uMessage, sResult
End Sub
