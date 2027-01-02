Attribute VB_Name = "mdVm"
'=========================================================================
'
' VeryBasic
'
' Bytecode interpreter. Positions in memory are addresses divided by 4
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsStopEnum
    ucsStpNone = 0
    ucsStpEnded
    ucsStpError
    ucsStpBroken
    ucsStpBreakpoint
    ucsStpStep
    ucsStpPause
    ucsStpData
End Enum

Public Enum UcsRunModeEnum
    ucsRunFree = 0
    ucsRunInto
    ucsRunOver
    ucsRunOut
    ucsRunHandler
End Enum

Public Type UcsFault
    Number              As UcsErrorEnum
    Text                As String
    File                As String
    Line                As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- for VirtualAlloc
Private Const PAGE_READWRITE                As Long = &H4
Private Const MEM_COMMIT                    As Long = &H1000
Private Const MEM_RESERVE                   As Long = &H2000
Private Const MEM_RELEASE                   As Long = &H8000&
'--- VARTYPE
Private Const VT_I8                         As Long = 20
'--- HRESULT
Private Const E_NOTIMPL                     As Long = &H80004001
'--- for Variants
Private Const VT_BYREF                      As Long = &H4000
'--- for window procedures
Private Const LNG_WINDOW_ARGUMENTS          As Long = 4

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function DefWindowProc Lib "user32" Alias "DefWindowProcW" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function GetCurrentProcess Lib "kernel32" () As LongPtr
Private Declare Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As LongPtr, ByVal uExitCode As Long) As Long
Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- stack
Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Private Const LNG_STACK_SLOTS           As Long = 1048576
Private Const LNG_CHUNK_SLOTS           As Long = 4096
Private Const LNG_SPARE_SLOTS           As Long = 256
Private Const LNG_ARGUMENT_SLOTS        As Long = 128
Private Const LNG_MAX_FRAMES            As Long = 262143
'--- errors
Private Const LNG_HANDLER_NEXT          As Long = -1
Private Const STR_ERR_ADDRESSES         As String = "Too many addresses of methods, Attribute App.MaxMethodAddresses sets their number"
'--- shown values
Private Const STR_BAD_ADDRESS           As String = "<invalid address>"
Private Const LNG_MAX_ITEMS             As Long = 10
Private Const LNG_MAX_TEXT              As Long = 200
'--- calls
Private Const LNG_MAX_ARGUMENTS         As Long = 63
#If Win64 Then
Private Const LNG_REGISTERS             As Long = 4
Private Const LNG_REAL_REGISTERS        As Long = 56
#End If

'--- program
Private m_aCode()                   As LongPtr
Private m_lCodeSize                 As Long
Private m_aLoaded()                 As UcsLoadedType
Private m_aGlobals()                As UcsGlobalType
Private m_lGlobals                  As Long
'--- calls
Private m_aFrames()                 As UcsFrameType
Private m_lFrame                    As Long
Private m_lFloor                    As Long
'--- stack
Private m_lpStack                   As LongPtr
Private m_lStackStart               As LongPtr
Private m_lStackLimit               As LongPtr
Private m_lReserved                 As LongPtr
'--- memory
Private m_cChunks                   As Collection
Private m_lChunkNext                As LongPtr
Private m_lChunkFree                As Long
Private m_cStrings                  As Collection
Private m_cArrays                   As Collection
Private m_bReleased                 As Boolean
'--- stopped program
Private m_lPos                      As Long
Private m_lBase                     As LongPtr
Private m_lTop                      As LongPtr
Private m_lWrongPlace               As Long
Private m_bInStatement              As Boolean
#If STUB_DLL Then
Private m_bFinishing                As Boolean
#End If
'--- errors
Private m_eError                    As UcsErrorEnum
Private m_bErrorStop                As Boolean
Private m_bRaising                  As Boolean
Private m_bMustHandle               As Boolean
Private m_bFailed                   As Boolean
Private m_bIsStopped                As Boolean
'--- debugger
Private m_bDebugging                As Boolean
Private m_lFlags                    As LongPtr
Private m_eRunMode                  As UcsRunModeEnum
Private m_lRunFrame                 As Long
Private m_bRunLibrary               As Boolean
Private m_lStopPosition             As Long
Private m_aBreaks()                 As Long
Private m_lBreaks                   As Long
Private m_lLastProcedure            As Long
Private m_lLastPosition             As Long
Private m_bHasOld                   As Boolean
'--- expressions
Private m_bEvaluating               As Boolean
Private m_bMayStop                  As Boolean
Private m_lImmediateFrame           As Long
'--- source lines
Private m_aFiles()                  As String
Private m_aSources()                As UcsSourceType

Private Enum UcsProgramFlagEnum
    ucsPfgPause = 0
    ucsPfgStep = 1
    ucsPfgReplace = 2
    ucsPfgWatch = 3
End Enum

Private Enum UcsParamsPartEnum
#If Win64 Then
    ucsPrmNamed = 2
    ucsPrmCount = 4
    ucsPrmNamedCount = 5
#Else
    ucsPrmNamed = 1
    ucsPrmCount = 2
    ucsPrmNamedCount = 3
#End If
End Enum

'--- a procedure prepared to run. After an edit NewIndex is the procedure that takes over the frames of this one
Private Type UcsLoadedType
    CodeStart           As Long
    ParamCount          As Long
    LocalCount          As Long
    ResultSlot          As Long
    ResultType          As UcsDataTypeEnum
    IsCDecl             As Boolean
    IsInitialize        As Boolean
    IsNative            As Boolean
    IsLibrary           As Boolean
    IsEvent             As Boolean
    MaxStack            As Long
    OwnedSlots()        As Long
    OwnedTypes()        As UcsDataTypeEnum
    OwnedCount          As Long
    MemorySlots()       As Long
    MemoryTypes()       As UcsDataTypeEnum
    MemoryCount         As Long
    Locals()            As UcsVariable
    Statements()        As Long
    Skips()             As Long
    StatementCount      As Long
    Foreign             As Long
    IsBroken            As Boolean
    NewIndex            As Long
    StatementMap()      As Long
    SlotMap()           As Long
End Type

'--- ResultType is what the caller expects, which can differ from the procedure after an edit. Handler is where
'--- errors continue, LNG_HANDLER_NEXT for the next statement. ErrorPosition is the statement that Resume repeats.
'--- CallPosition is where the stack of the caller has the arguments. Extra is the number of Variants under them
Private Type UcsFrameType
    Procedure           As Long
    ReturnPosition      As Long
    CallPosition        As Long
    Extra               As Long
    Base                As LongPtr
    ResultType          As UcsDataTypeEnum
    Handler             As Long
    IsHandling          As Boolean
    ErrorPosition       As Long
    Line                As Long
    PendingFloor        As Long
    Start               As LongPtr
End Type

'--- what an instruction needs after code outside the program has called back
Private Type UcsStateType
    Position            As Long
    Base                As LongPtr
    Top                 As LongPtr
    Floor               As Long
    PendingFloor        As Long
    InStatement         As Boolean
    Error               As UcsErrorEnum
    Reserved            As LongPtr
End Type

Private Type UcsGlobalType
    Address             As LongPtr
    DataType            As UcsDataTypeEnum
End Type

Private Type UcsSourceType
    File                As Long
    Statements()        As UcsStatement
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function RunProgram(uProgram As UcsProgram, uFault As UcsFault, lExitCode As Long) As Boolean
    LoadProgram uProgram
    RunProgram = RunStart(uProgram.StartProcedure, uFault, lExitCode)
    TerminateVm
End Function

#If STUB = 0 Then
'--- the program is compiled with Testing, its start code has only the initial values of module variables
Public Function RunTest(uProgram As UcsProgram, ByVal lTest As Long, uFault As UcsFault) As Boolean
    Dim lExitCode       As Long

    LoadProgram uProgram
    '--- keeps the module variables after the start code
    m_bReleased = True
    If RunStart(uProgram.StartProcedure, uFault, lExitCode) Then
        m_bReleased = False
        RunTest = RunStart(lTest, uFault, lExitCode)
    End If
    TerminateVm
End Function
#End If

Public Sub LoadProgram(uProgram As UcsProgram)
    Dim lIdx            As Long

    InitVm
    g_aTypes = uProgram.Types
    AddDefaultMethods
    PrepareTables
    g_lTypesSerial = g_lTypesSerial + 1
    For lIdx = 0 To uProgram.GlobalCount - 1
        AddGlobal uProgram.Globals(lIdx).DataType
    Next
    For lIdx = 1 To uProgram.ProcedureCount
        LoadProcedure lIdx, uProgram.Procedures(lIdx)
    Next
    LinkForeign
    pvKeepSources uProgram
#If STUB = 0 Then
    SetResourceFile uProgram.ResourceFile
#End If
End Sub

'--- the procedures that call a method when the object is not one of the program
Public Sub LinkForeign()
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    For eType = LNG_TYPE_FIRST To UBound(g_aTypes)
        If g_aTypes(eType).SlotCount > 0 Then
            For lIdx = 1 To g_aTypes(eType).MethodCount
                '--- the debugger sends a type before some of its procedures
                If g_aTypes(eType).Methods(lIdx).Procedure > 0 And g_aTypes(eType).Methods(lIdx).Procedure <= UBound(m_aLoaded) Then
                    m_aLoaded(g_aTypes(eType).Methods(lIdx).Procedure).Foreign = g_aTypes(eType).Methods(lIdx).Foreign
                End If
            Next
        End If
    Next
End Sub

Public Function RunStart(ByVal lProcedure As Long, uFault As UcsFault, lExitCode As Long) As Boolean
    Dim eStop           As UcsStopEnum

    StartVm lProcedure
    eStop = ResumeVm(ucsRunFree)
    If eStop = ucsStpError Then
        pvGetFault uFault
    Else
        lExitCode = GetExitCode()
    End If
    RunStart = (eStop = ucsStpEnded)
End Function

'--- what an error message needs when there is no debugger
Private Sub pvKeepSources(uProgram As UcsProgram)
    Dim lIdx            As Long

    m_aFiles = uProgram.Files
    ReDim m_aSources(0 To uProgram.ProcedureCount) As UcsSourceType
    For lIdx = 1 To uProgram.ProcedureCount
        m_aSources(lIdx).File = uProgram.Procedures(lIdx).File
        m_aSources(lIdx).Statements = uProgram.Procedures(lIdx).Statements
    Next
End Sub

'--- the error that has just stopped the program and its place
Private Sub pvGetFault(uFault As UcsFault)
    Dim lProcedure      As Long
    Dim lStatement      As Long

    lProcedure = m_aFrames(m_lFrame).Procedure
    lStatement = pvFindStatement(lProcedure, m_lPos)
    With m_aSources(lProcedure)
        uFault.Number = m_eError
        uFault.File = m_aFiles(.File)
        uFault.Line = .Statements(lStatement).Line
        uFault.Text = FormatError(uFault.File, uFault.Line, .Statements(lStatement).Column, m_eError, GetVmErrorText())
    End With
End Sub

'--- runs a procedure without parameters that uses nothing but constants
Public Function EvaluateProcedure(uProcedure As UcsProcedure, vResult As Variant) As UcsErrorEnum
    InitVm
    LoadProcedure 1, uProcedure
    StartVm 1
    If ResumeVm(ucsRunFree) = ucsStpEnded Then
        Select Case GetResultType(uProcedure)
        Case ucsTypBool
            vResult = CBool(g_uMem.Ints(m_lTop * 2))
        Case ucsTypByte
            vResult = g_uMem.Bytes(m_lTop * 4)
        Case ucsTypInt
            vResult = g_uMem.Ints(m_lTop * 2)
        Case ucsTypLong
            vResult = g_uMem.Longs(m_lTop)
        Case ucsTypSng
            vResult = g_uMem.Singles(m_lTop)
        Case ucsTypDbl
            vResult = g_uMem.Doubles(m_lTop \ 2)
        Case ucsTypCur
            vResult = g_uMem.Currencies(m_lTop \ 2)
        Case ucsTypPtr
            vResult = CreateWide(g_uMem.Longs(m_lTop), g_uMem.Longs(m_lTop + 1))
        Case ucsTypDate
            vResult = g_uMem.Dates(m_lTop \ 2)
        Case ucsTypStr
            vResult = g_uMem.Strings(m_lTop)
            g_uMem.Strings(m_lTop) = vbNullString
        Case ucsTypVar
            vResult = g_uMem.Variants(m_lTop \ LNG_SLOT)
            ReleaseVariant m_lTop
        End Select
    End If
    EvaluateProcedure = m_eError
    TerminateVm
End Function

'--- Flags is an address divided by 4, shared with the debugger
Public Sub InitVm(Optional ByVal Flags As LongPtr)
    MapMemory
    m_lpStack = VirtualAlloc(0, LNG_STACK_SLOTS * LNG_SLOT_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
    '--- an instruction can look at the slot under an empty stack
    m_lStackStart = m_lpStack \ 4 + LNG_SLOT
    m_lStackLimit = m_lpStack \ 4 + LNG_STACK_SLOTS * LNG_SLOT
    Set m_cChunks = New Collection
    Set m_cStrings = New Collection
    Set m_cArrays = New Collection
    m_lChunkFree = 0
    ReDim m_aCode(0 To 4095) As LongPtr
    m_lCodeSize = 0
    ReDim m_aLoaded(1 To 16) As UcsLoadedType
    ReDim m_aGlobals(0 To 15) As UcsGlobalType
    m_lGlobals = 0
    ReDim m_aFrames(0 To 1023) As UcsFrameType
    m_lFrame = 0
    m_lFloor = 0
    m_bReleased = False
    m_bIsStopped = False
    m_eError = ucsErrNone
    ReDim g_aTypes(LNG_TYPE_FIRST To LNG_TYPE_FIRST) As UcsTypeInfo
    InitObjects
    InitEvents
#If STUB = 0 Then
    InitMigration
    InitBreaks
#End If
    InitLateCalls
    InitInterfaces
    InitNative pvGetAddress(AddressOf HandleCallback)
    m_lFlags = Flags
    m_bDebugging = (Flags <> 0)
    m_lStopPosition = 0
    g_uErr.Line = 0
    g_uErr.IsRaised = False
    ClearError
    If m_lFlags = 0 Then
        m_lFlags = pvAllocSlots(1)
    End If
    m_bHasOld = False
    m_lBreaks = 0
    m_bErrorStop = False
    m_bRaising = False
    m_bMustHandle = False
End Sub

Public Sub TerminateVm()
    Dim vElem           As Variant
    Dim lTop            As LongPtr

    pvUnwind 0
    pvReleaseGlobals
    Do While g_lPending > 0
        DestroyInstance TakePendingObject()
    Loop
    FreeDeadInstances Force:=True
    For Each vElem In m_cStrings
        lTop = vElem
        g_uMem.Strings(lTop) = vbNullString
    Next
    Set m_cStrings = Nothing
    For Each vElem In m_cArrays
        ReleaseArray vElem
    Next
    Set m_cArrays = Nothing
    For Each vElem In m_cChunks
        Call VirtualFree(vElem, 0, MEM_RELEASE)
    Next
    Set m_cChunks = Nothing
    CloseAllFiles
    TerminateNative
    Call VirtualFree(m_lpStack, 0, MEM_RELEASE)
    m_lpStack = 0
    Erase m_aCode
    Erase m_aLoaded
    Erase m_aGlobals
    Erase m_aFrames
    UnmapMemory
End Sub

Private Sub pvReleaseGlobals()
    Dim lIdx            As Long

    m_bReleased = True
    g_bIsEnding = True
    For lIdx = 0 To m_lGlobals - 1
        ReleaseMemory m_aGlobals(lIdx).DataType, m_aGlobals(lIdx).Address * 4
    Next
    g_bIsEnding = False
End Sub

Public Sub AddGlobal(ByVal eType As UcsDataTypeEnum)
    Dim lAddress        As LongPtr

    If m_lGlobals > UBound(m_aGlobals) Then
        ReDim Preserve m_aGlobals(0 To 2 * m_lGlobals - 1) As UcsGlobalType
    End If
    lAddress = pvAllocSlots(GetGlobalSlots(g_aTypes, eType))
    m_aGlobals(m_lGlobals).Address = lAddress
    m_aGlobals(m_lGlobals).DataType = eType
    PrepareMemory eType, m_aGlobals(m_lGlobals).Address * 4
    m_lGlobals = m_lGlobals + 1
End Sub

Public Sub StartVm(ByVal lProcedure As Long)
    m_lPos = 0
    m_lTop = m_lStackStart - LNG_SLOT
    m_lBase = m_lTop
    m_eError = pvEnterProcedure(lProcedure, 0, m_lPos, m_lBase, m_lTop)
    m_bInStatement = False
End Sub

'--- a statement where the program has stopped runs from its start
Public Function ResumeVm(ByVal eMode As UcsRunModeEnum) As UcsStopEnum
    If Not m_bEvaluating Then
        m_bRaising = (eMode = ucsRunHandler And m_eError <> ucsErrNone)
    End If
    If eMode = ucsRunHandler Then
        '--- stops at the first statement of the handler
        eMode = ucsRunInto
    End If
    m_eRunMode = eMode
    m_lRunFrame = m_lFrame
    m_bRunLibrary = m_aLoaded(m_aFrames(m_lFrame).Procedure).IsLibrary
    g_uMem.Bytes(m_lFlags * 4 + ucsPfgStep) = Abs(eMode <> ucsRunFree)
#If STUB = 0 Then
    If m_aLoaded(m_aFrames(m_lFrame).Procedure).IsBroken Then
        ResumeVm = ucsStpBroken
        Exit Function
    End If
    If m_bInStatement Then
        m_lPos = m_lPos + 1
        If Not m_bRaising Then
            m_eError = ucsErrNone
            g_uErr.IsRaised = False
        End If
        If g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) <> 0 And Not m_bEvaluating Then
            RefreshWatches
            m_lLastProcedure = m_aFrames(m_lFrame).Procedure
            m_lLastPosition = m_lPos
        End If
        If m_bRaising Then
            '--- objects released by an edit wait for the handler
        ElseIf g_lPending > g_lPendingFloor Then
            '--- objects released by an edit
            m_eError = ucsErrPending
        End If
    End If
#End If
    m_bErrorStop = False
    ResumeVm = pvRun()
    pvSettle ResumeVm
End Function

'--- after a stop
Private Sub pvSettle(ByVal eStop As UcsStopEnum)
    Dim lEnd            As LongPtr

    m_bInStatement = True
    g_uMem.Bytes(m_lFlags * 4 + ucsPfgPause) = 0
    If eStop = ucsStpError Then
        lEnd = m_lStackLimit
        Do While m_aLoaded(m_aFrames(m_lFrame).Procedure).IsNative Or m_aLoaded(m_aFrames(m_lFrame).Procedure).IsLibrary
#If STUB Then
            If m_lFrame = 1 Then
                '--- the start of the program
                Exit Do
            End If
#Else
            If m_lFrame = m_lFloor + 1 Then
                '--- code outside has called it and still waits
                Exit Do
            End If
#End If
            '--- an error in a DLL or in the standard library belongs to the statement that calls it
            pvDropStack m_aFrames(m_lFrame).Procedure, m_lPos, m_lBase, lEnd
            lEnd = m_lBase
            m_lPos = m_aFrames(m_lFrame).CallPosition
            pvUnwind m_lFrame - 1
        Loop
        '--- leaves the statement ready to run again
        With m_aLoaded(m_aFrames(m_lFrame).Procedure)
            pvDropStack m_aFrames(m_lFrame).Procedure, m_lPos, m_lBase, lEnd
            m_lPos = .CodeStart + .Statements(pvFindStatement(m_aFrames(m_lFrame).Procedure, m_lPos))
            m_lTop = m_lBase + (.LocalCount - 1) * LNG_SLOT
        End With
    End If
End Sub

#If STUB = 0 Then
'--- True if the program goes on after the error, in its handler or in the code outside that has called it
Public Function HasErrorHandler() As Boolean
    HasErrorHandler = m_bErrorStop
End Function

Public Function GetVmError() As UcsErrorEnum
    GetVmError = m_eError
End Function
#End If

Public Function GetVmErrorText() As String
    If g_uErr.IsRaised Then
        GetVmErrorText = g_uErr.Description
    ElseIf m_eError <> ucsErrNone Then
        GetVmErrorText = GetErrorText(m_eError)
    End If
End Function

'--- the result of the procedure that has just ended
Public Function GetExitCode() As Long
    If m_lFrame = 0 And m_lTop = m_lStackStart Then
        GetExitCode = g_uMem.Longs(m_lTop)
    End If
End Function

#If STUB = 0 Then
Public Function GetFrameCount() As Long
    GetFrameCount = m_lFrame
End Function

'--- frame 0 is the current one. The position is inside the statement that runs or waits for a call
Public Sub GetFrame(ByVal lDepth As Long, lProcedure As Long, lPosition As Long)
    lProcedure = m_aFrames(m_lFrame - lDepth).Procedure
    If lDepth = 0 Then
        lPosition = m_lPos - m_aLoaded(lProcedure).CodeStart
    Else
        lPosition = m_aFrames(m_lFrame - lDepth + 1).ReturnPosition - 1 - m_aLoaded(lProcedure).CodeStart
    End If
End Sub

Public Function GetGlobalCount() As Long
    GetGlobalCount = m_lGlobals
End Function

Public Function GetGlobalText(ByVal lIndex As Long) As String
    GetGlobalText = FormatMemory(m_aGlobals(lIndex).DataType, m_aGlobals(lIndex).Address * 4)
End Function

'--- its name is known only to the debugger
Public Sub GetGlobalItem(ByVal lIndex As Long, uItem As UcsInspectItem)
    uItem.DataType = m_aGlobals(lIndex).DataType
    uItem.Address = m_aGlobals(lIndex).Address * 4
End Sub

Public Sub GetLocalItem(ByVal lDepth As Long, ByVal lSlot As Long, uItem As UcsInspectItem)
    uItem.Address = (pvGetFrameBase(lDepth) + lSlot * LNG_SLOT) * 4
    With m_aLoaded(m_aFrames(m_lFrame - lDepth).Procedure).Locals(lSlot)
        uItem.Name = .Name
        uItem.DataType = .DataType
        If .IsByRef Or GetSlotType(g_aTypes, .DataType) = ucsTypRec Then
            uItem.Address = g_uMem.Pointers(uItem.Address \ 4)
        End If
    End With
End Sub

Public Function GetLocalCount(ByVal lDepth As Long) As Long
    GetLocalCount = m_aLoaded(m_aFrames(m_lFrame - lDepth).Procedure).LocalCount
End Function

Public Function GetLocalText(ByVal lDepth As Long, ByVal lSlot As Long) As String
    Dim lSlotAddress    As LongPtr

    lSlotAddress = pvGetFrameBase(lDepth) + lSlot * LNG_SLOT
    With m_aLoaded(m_aFrames(m_lFrame - lDepth).Procedure).Locals(lSlot)
        If .IsByRef Then
            GetLocalText = FormatMemory(.DataType, g_uMem.Pointers(lSlotAddress))
        ElseIf GetSlotType(g_aTypes, .DataType) = ucsTypRec Then
            GetLocalText = FormatMemory(.DataType, g_uMem.Pointers(lSlotAddress))
        Else
            GetLocalText = FormatMemory(.DataType, lSlotAddress * 4)
        End If
    End With
End Function

'--- changes while the program is stopped

'--- keeps the running calls of a procedure that is about to be replaced
Public Sub SaveProcedure(ByVal lProcedure As Long, ByVal lSaved As Long)
    Dim lIdx            As Long

    pvGrowLoaded lSaved
    m_aLoaded(lSaved) = m_aLoaded(lProcedure)
    For lIdx = 1 To m_lFrame
        If m_aFrames(lIdx).Procedure = lProcedure Then
            m_aFrames(lIdx).Procedure = lSaved
        End If
    Next
    For lIdx = 1 To UBound(m_aLoaded)
        If m_aLoaded(lIdx).NewIndex = lProcedure Then
            m_aLoaded(lIdx).NewIndex = lSaved
        End If
    Next
End Sub

'--- the map of statements gives numbers of new ones, see pvMoveSlots for the map of slots
Public Sub ReplaceProcedure(ByVal lOld As Long, ByVal lNew As Long, aStatementMap() As Long, aSlotMap() As Long)
    pvSetStatements lOld, ucsOpcStmt
    m_aLoaded(lOld).IsBroken = False
    m_aLoaded(lOld).NewIndex = lNew
    m_aLoaded(lOld).StatementMap = aStatementMap
    m_aLoaded(lOld).SlotMap = aSlotMap
    m_bHasOld = True
End Sub

Public Sub BreakProcedure(ByVal lProcedure As Long)
    pvSetStatements lProcedure, ucsOpcBroken
    m_aLoaded(lProcedure).IsBroken = True
End Sub

'--- after all changes. The other frames follow when they reach their next statement
Public Sub UpdateCurrentFrame()
    If m_lFrame > 0 Then
        pvMigrateFrame m_lPos, m_lBase, m_lTop
    End If
End Sub

Public Sub ConvertGlobal(ByVal lFrom As Long, ByVal lTo As Long)
    ConvertVariable m_aGlobals(lFrom).DataType, m_aGlobals(lFrom).Address * 4, m_aGlobals(lTo).DataType, m_aGlobals(lTo).Address * 4
    RestoreSink m_aGlobals(lTo).DataType, 0, m_aGlobals(lTo).Address * 4
    ReleaseMemory m_aGlobals(lFrom).DataType, m_aGlobals(lFrom).Address * 4
End Sub

'--- leads the running calls to the variables that have moved. References to a variable of another type follow
'--- together with their call
Public Sub ForwardFrames()
    Dim lDepth          As Long
    Dim lBase           As LongPtr
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim lpValue         As LongPtr

    KeepForwards
    For lDepth = 0 To m_lFrame - 1
        lBase = pvGetFrameBase(lDepth)
        With m_aLoaded(m_aFrames(m_lFrame - lDepth).Procedure)
            For lIdx = 0 To .LocalCount - 1
                If .Locals(lIdx).IsByRef And .Locals(lIdx).DataType <> ucsTypNone Then
                    lpValue = g_uMem.Pointers(lBase + lIdx * LNG_SLOT)
                    eType = .Locals(lIdx).DataType
                    If ForwardAddress(lpValue, eType) And eType = .Locals(lIdx).DataType Then
                        g_uMem.Pointers(lBase + lIdx * LNG_SLOT) = lpValue
                    End If
                End If
            Next
        End With
    Next
End Sub

Public Sub ClearBreakpoints()
    Dim lIdx            As Long

    For lIdx = 1 To m_lBreaks
        If m_aCode(m_aBreaks(lIdx)) = ucsOpcBreak Then
            m_aCode(m_aBreaks(lIdx)) = ucsOpcStmt
        End If
    Next
    m_lBreaks = 0
    ClearRules
End Sub

Public Sub AddBreakpoint(ByVal lProcedure As Long, ByVal lStatement As Long, ByVal lId As Long, ByVal lHits As Long, uCondition As UcsEvaluatorType, uLog As UcsEvaluatorType)
    Dim lPos            As Long

    lPos = m_aLoaded(lProcedure).CodeStart + m_aLoaded(lProcedure).Statements(lStatement)
    If m_aCode(lPos) = ucsOpcStmt Then
        m_aCode(lPos) = ucsOpcBreak
        m_lBreaks = m_lBreaks + 1
        ReDim Preserve m_aBreaks(1 To m_lBreaks) As Long
        m_aBreaks(m_lBreaks) = lPos
        If lId <> 0 Then
            AddRule lPos, lId, lHits, uCondition, uLog
        End If
    End If
End Sub

'--- after the watches have been set
Public Sub UpdateWatchFlag()
    g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) = Abs(HasWatches())
End Sub

'--- in a call that has made others, which end without running further. Its statements are those of its last version. 0 is
'--- the current one, as if the program has not come to it yet
Public Sub SetNextStatement(ByVal lDepth As Long, ByVal lStatement As Long)
    If lStatement = 0 Then
        m_bInStatement = False
        Exit Sub
    ElseIf lDepth > 0 Then
        If Not pvLeaveCalls(m_lFrame - lDepth) Then
            Exit Sub
        End If
    End If
    m_lStopPosition = 0
    m_eError = ucsErrNone
    m_bErrorStop = False
    With m_aLoaded(m_aFrames(m_lFrame).Procedure)
        m_lPos = .CodeStart + .Statements(lStatement)
    End With
End Sub

'--- until lFrame is the current one, at the start of the statement that has called. False if code outside of the program or
'--- the Immediate pane is between them, because it still waits for its call
Private Function pvLeaveCalls(ByVal lFrame As Long) As Boolean
    Dim lCallee         As LongPtr
    Dim lPos            As Long
    Dim lStatement      As Long

    If lFrame <= m_lFloor Or (m_bEvaluating And lFrame <= m_lImmediateFrame) Then
        Exit Function
    End If
    Do While m_lFrame > lFrame
        If m_aFrames(m_lFrame).IsHandling Then
            ClearError
        End If
        lCallee = m_lBase
        lPos = m_aFrames(m_lFrame).CallPosition
        pvUnwind m_lFrame - 1
        pvDropStack m_aFrames(m_lFrame).Procedure, lPos, m_lBase, lCallee
    Loop
    lStatement = pvFindStatement(m_aFrames(m_lFrame).Procedure, lPos)
    pvClearTemps m_aFrames(m_lFrame).Procedure, lStatement, m_lBase
    With m_aLoaded(m_aFrames(m_lFrame).Procedure)
        m_lPos = .CodeStart + .Statements(lStatement)
        m_lTop = m_lBase + (.LocalCount - 1) * LNG_SLOT
    End With
    UpdateCurrentFrame
    pvLeaveCalls = True
End Function

'--- runs a procedure whose parameters are references to the slots of a frame. ucsStpNone if it ends the program. With
'--- MayStop the procedures that it calls can be debugged before this returns
Public Function EvaluateInFrame(ByVal lDepth As Long, ByVal lProcedure As Long, aSlots() As Long, sResult As String, Optional ByVal MayStop As Boolean) As UcsStopEnum
    Dim lPos            As Long
    Dim lBase           As LongPtr
    Dim lTop            As LongPtr
    Dim eError          As UcsErrorEnum
    Dim lFloor          As Long
    Dim lFrameBase      As LongPtr
    Dim lIdx            As Long
    Dim lSlot           As LongPtr
    Dim bAddress        As Boolean
    Dim uErr            As UcsErrorState
    Dim bErrorStop      As Boolean
    Dim bEvaluating     As Boolean
    Dim bMayStop        As Boolean
    Dim lImmediate      As Long

    uErr = g_uErr
    bErrorStop = m_bErrorStop
    bEvaluating = m_bEvaluating
    bMayStop = m_bMayStop
    lImmediate = m_lImmediateFrame
    lPos = m_lPos
    lBase = m_lBase
    lTop = m_lTop
    eError = m_eError
    lFloor = m_lFloor
    lFrameBase = pvGetFrameBase(lDepth)
    For lIdx = 0 To m_aLoaded(lProcedure).ParamCount - 1
        lSlot = lFrameBase + aSlots(lIdx) * LNG_SLOT
        m_lTop = m_lTop + LNG_SLOT
        If aSlots(lIdx) >= 0 Then
            With m_aLoaded(m_aFrames(m_lFrame - lDepth).Procedure).Locals(aSlots(lIdx))
                bAddress = (.IsByRef Or GetSlotType(g_aTypes, .DataType) = ucsTypRec)
            End With
        End If
        If aSlots(lIdx) < 0 Then
            '--- not used
            g_uMem.Pointers(m_lTop) = 0
        ElseIf Not m_aLoaded(lProcedure).Locals(lIdx).IsByRef Then
            LoadValue m_aLoaded(lProcedure).Locals(lIdx).DataType, lSlot * 4, m_lTop
        ElseIf bAddress Then
            g_uMem.Pointers(m_lTop) = g_uMem.Pointers(lSlot)
        Else
            g_uMem.Pointers(m_lTop) = lSlot * 4
        End If
    Next
    m_lFloor = m_lFrame
    m_eError = pvEnterProcedure(lProcedure, m_lPos, m_lPos, m_lBase, m_lTop)
    m_bInStatement = False
    m_bEvaluating = True
    m_bMayStop = MayStop
    m_lImmediateFrame = m_lFrame
    EvaluateInFrame = ucsStpError
    If m_eError = ucsErrNone Then
        EvaluateInFrame = ResumeVm(ucsRunFree)
        Do While MayStop And EvaluateInFrame > ucsStpError And m_lFrame > m_lImmediateFrame
            EvaluateInFrame = ResumeVm(WaitForDebugger(EvaluateInFrame))
        Loop
        If m_lFrame > m_lFloor Then
            pvUnwind m_lFloor
            If EvaluateInFrame = ucsStpEnded Then
                EvaluateInFrame = ucsStpNone
            End If
        ElseIf m_aLoaded(lProcedure).ResultType = ucsTypStr Then
            sResult = g_uMem.Strings(m_lTop)
            g_uMem.Strings(m_lTop) = vbNullString
        ElseIf m_aLoaded(lProcedure).ResultType = ucsTypVar Then
            sResult = HoldValue(m_lTop)
        End If
    End If
    m_bEvaluating = bEvaluating
    m_bMayStop = bMayStop
    m_lImmediateFrame = lImmediate
    m_lFloor = lFloor
    m_bInStatement = True
    m_lPos = lPos
    m_lBase = lBase
    m_lTop = lTop
    If EvaluateInFrame <> ucsStpError Then
        m_eError = eError
    End If
    If eError <> ucsErrNone Then
        '--- the error at which the program has stopped goes on to its handler later
        g_uErr = uErr
    End If
    m_bErrorStop = bErrorStop
End Function

'--- while the program runs, between two statements. lFrame is the number of a call or 0 for the current one
Public Function EvaluateNow(ByVal lFrame As Long, uEvaluator As UcsEvaluatorType, sResult As String) As Boolean
    Dim eRunMode        As UcsRunModeEnum
    Dim lRunFrame       As Long
    Dim bRunLibrary     As Boolean
    Dim bInStatement    As Boolean
    Dim eError          As UcsErrorEnum
    Dim uErr            As UcsErrorState
    Dim lDepth          As Long
    Dim eStop           As UcsStopEnum

    eRunMode = m_eRunMode
    lRunFrame = m_lRunFrame
    bRunLibrary = m_bRunLibrary
    bInStatement = m_bInStatement
    eError = m_eError
    uErr = g_uErr
    If lFrame > 0 Then
        lDepth = m_lFrame - lFrame
    End If
    eStop = EvaluateInFrame(lDepth, uEvaluator.Procedure, uEvaluator.Slots, sResult)
    EvaluateNow = (eStop = ucsStpEnded)
    If eStop = ucsStpPause Then
        g_uMem.Bytes(m_lFlags * 4 + ucsPfgPause) = 1
    ElseIf Not EvaluateNow Then
        sResult = GetVmErrorText()
    End If
    m_eRunMode = eRunMode
    m_lRunFrame = lRunFrame
    m_bRunLibrary = bRunLibrary
    m_bInStatement = bInStatement
    m_eError = eError
    g_uErr = uErr
    g_uMem.Bytes(m_lFlags * 4 + ucsPfgStep) = Abs(eRunMode <> ucsRunFree)
End Function
#End If

'--- a member of an object, called by code that is not in the program. lpParams is the address of DISPPARAMS
Public Function InvokeMember(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, lPlace As Long) As UcsErrorEnum
    Dim uState          As UcsStateType
    Dim eOpcode         As UcsOpcodeEnum
    Dim lFirst          As LongPtr

    pvSaveState uState
    eOpcode = IIf((lFlags And (ucsMbrLet Or ucsMbrSet)) <> 0, ucsOpcLateStore, ucsOpcCallLate)
    lFirst = m_lTop + LNG_SLOT
    g_uMem.Longs(lFirst) = 0
    '--- the methods of an argument can be code of the program too, also those that count its references
    m_lReserved = lFirst + (2 * g_uMem.Longs(lpParams \ 4 + ucsPrmCount) + LNG_ARGUMENT_SLOTS) * LNG_SLOT
    InvokeMember = pvLoadArguments(lpObject, lMember, lFlags, lpParams, lFirst)
    m_lTop = lFirst + g_aLateCalls(0).ArgCount * LNG_SLOT
    m_lWrongPlace = LNG_PLACE_UNKNOWN
    If InvokeMember = ucsErrNone Then
        InvokeMember = pvCallMember(eOpcode, 0, lpObject, lFirst, m_lPos, m_lBase, m_lTop)
    End If
    lPlace = IIf(InvokeMember = ucsErrNone, LNG_PLACE_NONE, m_lWrongPlace)
    m_lReserved = 0
    If InvokeMember <> ucsErrNone Then
        Do While m_lTop >= lFirst
            ReleaseVariant m_lTop
            m_lTop = m_lTop - LNG_SLOT
        Loop
    ElseIf m_lFrame > m_lFloor Then
        InvokeMember = pvRunNested()
    End If
    If InvokeMember = ucsErrNone And m_lTop = lFirst Then
        If lpResult <> 0 Then
            g_uMem.Longs(lpResult \ 4) = 0
            MoveVariant lpResult \ 4, lFirst
        Else
            ReleaseVariant lFirst
        End If
    ElseIf InvokeMember <> ucsErrNone Then
        SetError InvokeMember, g_uErr.Line
    End If
    pvRestoreState uState
End Function

'--- copies the arguments to the slots after lFirst, the last one comes first in DISPPARAMS
Private Function pvLoadArguments(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lFlags As Long, ByVal lpParams As LongPtr, ByVal lFirst As LongPtr) As UcsErrorEnum
    Dim eView           As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum
    Dim uCall           As UcsLateCallType
    Dim bFound          As Boolean
    Dim lpArgs          As LongPtr
    Dim lpNamed         As LongPtr
    Dim lProcedure      As Long
    Dim lIdx            As Long

    If (lFlags And ucsMbrMethod) <> 0 Then
        lFlags = lFlags Or ucsMbrGet
    End If
    eView = GetViewType(lpObject)
    eType = GetObjectType(GetViewObject(lpObject))
    uCall.Kind = lFlags
    If eView <> ucsTypNone Then
        bFound = GetInterfaceMemberName(eView, lMember, uCall.Name)
    Else
        bFound = GetMemberName(eType, lMember, uCall.Name)
    End If
    If Not bFound Then
        g_aLateCalls(0) = uCall
        pvLoadArguments = ucsErrNoMember
        Exit Function
    End If
    lpArgs = g_uMem.Pointers(lpParams \ 4)
    lpNamed = g_uMem.Pointers(lpParams \ 4 + ucsPrmNamed)
    uCall.ArgCount = g_uMem.Longs(lpParams \ 4 + ucsPrmCount)
    If (lFlags And (ucsMbrLet Or ucsMbrSet)) = 0 Then
        uCall.NamedCount = g_uMem.Longs(lpParams \ 4 + ucsPrmNamedCount)
        If uCall.NamedCount > 0 Then
            ReDim uCall.Named(0 To uCall.NamedCount - 1) As String
            If eView <> ucsTypNone Then
                lProcedure = GetLinkedMethod(eType, eView, FindInterfaceMethod(eView, uCall.Name, lFlags))
            Else
                lProcedure = FindMethod(eType, uCall.Name, lFlags)
            End If
            If lProcedure <> 0 Then
                lProcedure = g_aTypes(eType).Methods(lProcedure).Procedure
                For lIdx = 0 To uCall.NamedCount - 1
                    '--- the numbers of a type library start from 0, where a procedure has its object
                    uCall.Named(uCall.NamedCount - 1 - lIdx) = m_aLoaded(lProcedure).Locals(g_uMem.Longs(lpNamed \ 4 + lIdx) + Abs(eView <> ucsTypNone)).Name
                Next
            End If
        End If
    End If
    g_aLateCalls(0) = uCall
    pvLoadVariants lpArgs, uCall.ArgCount, lFirst
End Function

Private Sub pvLoadVariants(ByVal lpArgs As LongPtr, ByVal lCount As Long, ByVal lFirst As LongPtr)
    Dim lIdx            As Long
    Dim lpArg           As LongPtr

    For lIdx = 1 To lCount
        lpArg = lpArgs + (lCount - lIdx) * LNG_VARIANT_SIZE
        If (g_uMem.Longs(lpArg \ 4) And VT_BYREF) <> 0 Then
            MoveVariant lFirst + lIdx * LNG_SLOT, lpArg \ 4
        Else
            LoadVariant lFirst + lIdx * LNG_SLOT, lpArg
        End If
    Next
End Sub

'--- an event of an object from outside. lpOwner is the object with the procedure or 0, lpParams is the address of
'--- DISPPARAMS
Public Function HandleEvent(ByVal lProcedure As Long, ByVal lpOwner As LongPtr, ByVal lpParams As LongPtr, Optional ByVal HasIndex As Boolean, Optional ByVal Index As Long) As UcsErrorEnum
    Dim uState          As UcsStateType
    Dim uCall           As UcsLateCallType
    Dim lFirst          As LongPtr
    Dim lArgs           As LongPtr
    Dim lExtra          As Long

    If m_lpStack = 0 Or m_bReleased Then
        Exit Function
    End If
    pvSaveState uState
    lFirst = m_lTop + LNG_SLOT
    g_uMem.Longs(lFirst) = 0
    uCall.ArgCount = g_uMem.Longs(lpParams \ 4 + ucsPrmCount)
    m_lReserved = lFirst + (2 * uCall.ArgCount + LNG_ARGUMENT_SLOTS) * LNG_SLOT
    lArgs = lFirst
    If HasIndex Then
        '--- the first argument is the place of the object in its array
        lArgs = lFirst + LNG_SLOT
        g_uMem.Longs(lArgs) = 0
        g_uMem.Longs(lArgs + 1) = 0
        g_uMem.Longs(lArgs) = Index
        ConvertToVariant ucsTypLong, lArgs
    End If
    pvLoadVariants g_uMem.Pointers(lpParams \ 4), uCall.ArgCount, lArgs
    uCall.ArgCount = uCall.ArgCount + Abs(HasIndex)
    g_aLateCalls(0) = uCall
    m_lTop = lFirst + uCall.ArgCount * LNG_SLOT
    HandleEvent = pvPushArguments(lProcedure, 0, lpOwner, lFirst, m_lTop)
    If HandleEvent = ucsErrNone Then
        lExtra = CLng((m_lTop - lFirst) \ LNG_SLOT) + 1 - m_aLoaded(lProcedure).ParamCount
        HandleEvent = pvEnterProcedure(lProcedure, m_lPos, m_lPos, m_lBase, m_lTop)
    End If
    m_lReserved = 0
    If HandleEvent = ucsErrNone Then
        If m_lFrame > m_lFloor Then
            m_aFrames(m_lFrame).Extra = lExtra
        End If
        HandleEvent = pvRunNested(MustHandle:=True)
    Else
        pvReleaseVariants lFirst, lFirst + uCall.ArgCount * LNG_SLOT
    End If
    pvRestoreState uState
End Function

'--- the number of a parameter by its name, 0 if there is none
Public Function FindProcedureParameter(ByVal lProcedure As Long, sName As String) As Long
    Dim lIdx            As Long

    With m_aLoaded(lProcedure)
        For lIdx = 1 To .ParamCount - 1
            If StrComp(.Locals(lIdx).Name, sName, vbTextCompare) = 0 Then
                FindProcedureParameter = lIdx
                Exit For
            End If
        Next
    End With
End Function

'--- code outside the program can call it while an instruction runs. The slots of the current procedure are kept
Private Sub pvSaveState(uState As UcsStateType)
    pvKeepState uState
    g_lPendingFloor = g_lPending
    m_lFloor = m_lFrame
    m_lTop = m_lStackStart - LNG_SLOT
    If m_lFrame > 0 Then
        With m_aLoaded(m_aFrames(m_lFrame).Procedure)
            m_lTop = m_aFrames(m_lFrame).Start + (.LocalCount + .MaxStack + LNG_SPARE_SLOTS) * LNG_SLOT
        End With
    End If
    If m_lTop < m_lReserved Then
        m_lTop = m_lReserved
    End If
    m_lReserved = 0
    m_lBase = m_lTop
End Sub

Private Sub pvKeepState(uState As UcsStateType)
    uState.Position = m_lPos
    uState.Base = m_lBase
    uState.Top = m_lTop
    uState.Floor = m_lFloor
    uState.PendingFloor = g_lPendingFloor
    uState.InStatement = m_bInStatement
    uState.Error = m_eError
    uState.Reserved = m_lReserved
End Sub

'--- a member of an object from outside. After an access violation in it the calls of the program that it has made are gone
Public Function InvokeOutside(ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lKinds As Long, ByVal lpParams As LongPtr, ByVal lpResult As LongPtr, ByVal lpInfo As LongPtr) As Long
    Dim uState          As UcsStateType
    Dim lFrame          As Long

    pvKeepState uState
    lFrame = m_lFrame
    InvokeOutside = InvokeGuarded(lpObject, lMember, lKinds, lpParams, lpResult, lpInfo)
    If HasFault() Then
#If STUB = 0 Then
        If m_lFrame > lFrame Then
            EndWatches lFrame + 1
        End If
#End If
        m_lFrame = lFrame
        pvRestoreState uState
    End If
End Function

Private Sub pvRestoreState(uState As UcsStateType)
    m_lPos = uState.Position
    m_lBase = uState.Base
    m_lTop = uState.Top
    m_lFloor = uState.Floor
    g_lPendingFloor = uState.PendingFloor
    m_bInStatement = uState.InStatement
    m_eError = uState.Error
    m_lReserved = uState.Reserved
#If STUB_DLL Then
    FinishPending
#End If
End Sub

#If STUB_DLL Then
'--- objects that were released while no code of the DLL runs
Public Sub FinishPending()
    Dim uState          As UcsStateType

    If m_lFrame > 0 Or m_bFinishing Or g_lPending = 0 Then
        Exit Sub
    End If
    m_bFinishing = True
    pvSaveState uState
    g_lPendingFloor = 0
    m_eError = pvReleasePending(m_lPos, m_lBase, m_lTop)
    If m_lFrame > 0 Then
        '--- an error in Class_Terminate has nowhere to go
        pvRunNested
    End If
    pvRestoreState uState
    m_bFinishing = False
End Sub
#End If

'--- an object of the program with one reference, after its Class_Initialize
Public Function CreateSharedObject(ByVal eType As UcsDataTypeEnum, lpObject As LongPtr) As UcsErrorEnum
    Dim uState          As UcsStateType

    lpObject = CreateInstance(eType)
    If g_aTypes(eType).Initialize <> 0 Then
        pvSaveState uState
        m_aLoaded(g_aTypes(eType).Initialize).IsInitialize = True
        CreateSharedObject = pvInjectCall(g_aTypes(eType).Initialize, lpObject, m_lPos, m_lBase, m_lTop)
        If CreateSharedObject = ucsErrNone And m_lFrame > m_lFloor Then
            CreateSharedObject = pvRunNested()
        End If
        If CreateSharedObject <> ucsErrNone Then
            SetError CreateSharedObject, g_uErr.Line
            ReleaseReference lpObject
            lpObject = 0
        End If
        pvRestoreState uState
    End If
End Function

'--- at once: when DLLs are told about the end, windows of the program can call it again
Private Sub pvEndProcess(ByVal lExitCode As Long)
    Call TerminateProcess(GetCurrentProcess(), lExitCode)
End Sub

'--- runs the call that was just started. An error ends it, and with MustHandle also the program
Private Function pvRunNested(Optional ByVal MustHandle As Boolean) As UcsErrorEnum
    Dim bMustHandle     As Boolean
    Dim eStop           As UcsStopEnum
    Dim uFault          As UcsFault

    bMustHandle = m_bMustHandle
    m_bMustHandle = MustHandle
    m_bErrorStop = False
    g_lPendingFloor = g_lPending
    eStop = pvRun()
    Do While eStop > ucsStpError Or (eStop = ucsStpError And (MustHandle Or m_bErrorStop))
        If eStop = ucsStpError And Not m_bDebugging Then
            pvSettle eStop
            pvGetFault uFault
            m_bFailed = True
            ReportFault uFault.Text
            pvEndProcess 1
        End If
        pvSettle eStop
#If STUB = 0 Then
        eStop = ResumeVm(WaitForDebugger(eStop))
#End If
    Loop
    m_bMustHandle = bMustHandle
    If eStop = ucsStpEnded And m_lFrame > m_lFloor Then
        '--- the code that has called back cannot be left in another way
#If STUB = 0 Then
        EndDebugHost
#End If
        pvEndProcess 0
    End If
    If eStop = ucsStpError Then
        pvRunNested = m_eError
        pvDropStack m_aFrames(m_lFrame).Procedure, m_lPos, m_lBase, m_lStackLimit
        pvUnwind m_lFloor
    End If
End Function

Private Function pvAllocSlots(ByVal lCount As Long) As LongPtr
    Dim lSlots          As Long
    Dim lpChunk         As LongPtr

    If lCount > m_lChunkFree Then
        lSlots = LNG_CHUNK_SLOTS
        If lCount > lSlots Then
            lSlots = lCount
        End If
        lpChunk = VirtualAlloc(0, lSlots * LNG_SLOT_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
        m_cChunks.Add lpChunk
        m_lChunkNext = lpChunk \ 4
        m_lChunkFree = lSlots
    End If
    pvAllocSlots = m_lChunkNext
    m_lChunkNext = m_lChunkNext + lCount * LNG_SLOT
    m_lChunkFree = m_lChunkFree - lCount
End Function

'--- loading

Private Sub pvGrowLoaded(ByVal lProcedure As Long)
    If lProcedure > UBound(m_aLoaded) Then
        ReDim Preserve m_aLoaded(1 To 2 * lProcedure) As UcsLoadedType
    End If
End Sub

Public Sub LoadProcedure(ByVal lProcedure As Long, uProcedure As UcsProcedure)
    Dim uEmpty          As UcsLoadedType
    Dim lStart          As Long
    Dim lConstants      As LongPtr
    Dim lIdx            As Long

    pvGrowLoaded lProcedure
    m_aLoaded(lProcedure) = uEmpty
    lStart = m_lCodeSize
    lConstants = pvAllocSlots(uProcedure.ConstantCount)
    For lIdx = 0 To uProcedure.ConstantCount - 1
        pvStoreConstant lConstants + lIdx * LNG_SLOT, uProcedure.Constants(lIdx)
    Next
    '--- one more, so that reading the operand of the last instruction stays inside
    Do While m_lCodeSize + uProcedure.CodeSize + 1 > UBound(m_aCode)
        ReDim Preserve m_aCode(0 To 2 * UBound(m_aCode) + 1) As LongPtr
    Loop
    lIdx = 0
    Do While lIdx < uProcedure.CodeSize
        m_aCode(lStart + lIdx) = uProcedure.Code(lIdx)
        Select Case GetOpcodeOperand(uProcedure.Code(lIdx))
        Case ucsOpdNone
            If uProcedure.Code(lIdx) = ucsOpcNextEvent Then
                m_aLoaded(lProcedure).IsNative = True
                m_aLoaded(lProcedure).IsEvent = True
            End If
            lIdx = lIdx - 1
        Case ucsOpdConst
            m_aCode(lStart + lIdx + 1) = lConstants + uProcedure.Code(lIdx + 1) * LNG_SLOT
            Select Case uProcedure.Code(lIdx)
            Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore
                m_aCode(lStart + lIdx + 1) = AddLateCall(CStr(uProcedure.Constants(uProcedure.Code(lIdx + 1))))
            Case ucsOpcCallNative
                m_aCode(lStart + lIdx + 1) = AddNativeCall(CStr(uProcedure.Constants(uProcedure.Code(lIdx + 1))))
                m_aLoaded(lProcedure).IsNative = True
            End Select
        Case ucsOpdField
            pvLoadField lStart + lIdx, uProcedure.Code(lIdx + 1)
        Case ucsOpdSlot
            m_aCode(lStart + lIdx + 1) = uProcedure.Code(lIdx + 1) * LNG_SLOT
        Case ucsOpdGlobal
            m_aCode(lStart + lIdx + 1) = m_aGlobals(uProcedure.Code(lIdx + 1)).Address
        Case ucsOpdTarget
            m_aCode(lStart + lIdx + 1) = lStart + uProcedure.Code(lIdx + 1)
        Case Else
            m_aCode(lStart + lIdx + 1) = uProcedure.Code(lIdx + 1)
        End Select
        lIdx = lIdx + 2
    Loop
    m_lCodeSize = lStart + uProcedure.CodeSize
    With m_aLoaded(lProcedure)
        .CodeStart = lStart
        .ParamCount = uProcedure.ParamCount
        .LocalCount = uProcedure.LocalCount
        .ResultSlot = uProcedure.ResultSlot
        .ResultType = GetResultType(uProcedure)
        .IsCDecl = uProcedure.IsCDecl
        .IsLibrary = uProcedure.IsLibrary
        .MaxStack = uProcedure.MaxStack
        .Locals = uProcedure.Locals
        .StatementCount = uProcedure.StatementCount
        '--- constants are evaluated by procedures without statements
        ReDim .Statements(1 To .StatementCount + 1) As Long
        ReDim .Skips(1 To .StatementCount + 1) As Long
        For lIdx = 1 To .StatementCount
            .Skips(lIdx) = uProcedure.Statements(lIdx).Skip
            .Statements(lIdx) = uProcedure.Statements(lIdx).Position
        Next
        ReDim .OwnedSlots(0 To .LocalCount) As Long
        ReDim .OwnedTypes(0 To .LocalCount) As UcsDataTypeEnum
        ReDim .MemorySlots(0 To .LocalCount) As Long
        ReDim .MemoryTypes(0 To .LocalCount) As UcsDataTypeEnum
        For lIdx = 0 To .LocalCount - 1
            If Not .Locals(lIdx).IsByRef And lIdx >= .ParamCount Then
                If NeedsMemory(.Locals(lIdx).DataType) Then
                    .MemorySlots(.MemoryCount) = lIdx * LNG_SLOT
                    .MemoryTypes(.MemoryCount) = .Locals(lIdx).DataType
                    .MemoryCount = .MemoryCount + 1
                End If
            End If
        Next
        '--- the arguments are released after the variables
        For lIdx = .ParamCount To .LocalCount - 1
            pvAddOwned lProcedure, lIdx
        Next
        For lIdx = 0 To .ParamCount - 1
            pvAddOwned lProcedure, lIdx
        Next
    End With
End Sub

Private Sub pvLoadField(ByVal lPos As Long, ByVal lField As Long)
    With g_aTypes(lField \ LNG_TYPE_FACTOR).Fields(lField Mod LNG_TYPE_FACTOR)
        If .Level > 0 Then
            m_aCode(lPos) = IIf(m_aCode(lPos) = ucsOpcMeFieldRef, ucsOpcMeNewFieldRef, ucsOpcObjectNewFieldRef)
            m_aCode(lPos + 1) = lField
        ElseIf m_aCode(lPos) = ucsOpcFieldRef Then
            m_aCode(lPos + 1) = .Offset
        Else
            m_aCode(lPos + 1) = .Offset + LNG_OBJECT_HEADER
        End If
    End With
End Sub

Private Sub pvAddOwned(ByVal lProcedure As Long, ByVal lSlot As Long)
    With m_aLoaded(lProcedure)
        If HasOwnedValue(.Locals(lSlot).DataType) And Not .Locals(lSlot).IsByRef And lSlot <> .ResultSlot Then
            .OwnedSlots(.OwnedCount) = lSlot * LNG_SLOT
            .OwnedTypes(.OwnedCount) = .Locals(lSlot).DataType
            .OwnedCount = .OwnedCount + 1
        End If
    End With
End Sub

Private Sub pvStoreConstant(ByVal lTop As LongPtr, vValue As Variant)
    Dim lpVariable      As LongPtr

    Select Case VarType(vValue)
    Case vbSingle
        g_uMem.Singles(lTop) = vValue
    Case vbDouble
        g_uMem.Doubles(lTop \ 2) = vValue
    Case vbCurrency
        g_uMem.Currencies(lTop \ 2) = vValue
    Case vbDate
        g_uMem.Dates(lTop \ 2) = vValue
    Case VT_I8
        GetWideParts vValue, g_uMem.Longs(lTop), g_uMem.Longs(lTop + 1)
    Case vbString
        g_uMem.Strings(lTop) = vValue
        m_cStrings.Add lTop
    Case Is > vbArray
        If GetVariantArray(VarPtr(vValue) \ 4, lpVariable) Then
            g_uMem.Pointers(lTop) = CopyArray(g_uMem.Pointers(lpVariable \ 4))
            m_cArrays.Add g_uMem.Pointers(lTop)
        End If
    End Select
End Sub

#If STUB = 0 Then
Private Sub pvSetStatements(ByVal lProcedure As Long, ByVal eOpcode As UcsOpcodeEnum)
    Dim lIdx            As Long

    With m_aLoaded(lProcedure)
        For lIdx = 1 To .StatementCount
            m_aCode(.CodeStart + .Statements(lIdx)) = eOpcode
        Next
    End With
End Sub
#End If

Private Function pvFindStatement(ByVal lProcedure As Long, ByVal lPos As Long) As Long
    Dim lIdx            As Long

    pvFindStatement = 1
    With m_aLoaded(lProcedure)
        For lIdx = .StatementCount To 2 Step -1
            If .CodeStart + .Statements(lIdx) <= lPos Then
                pvFindStatement = lIdx
                Exit Function
            End If
        Next
    End With
End Function

'--- calls

Private Function pvEnterProcedure(ByVal lProcedure As Long, ByVal lReturn As Long, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lEnd            As LongPtr
    Dim lSlot           As LongPtr
    Dim lIdx            As Long

    With m_aLoaded(lProcedure)
        lEnd = lTop + (.LocalCount - .ParamCount) * LNG_SLOT
        If lEnd + .MaxStack * LNG_SLOT >= m_lStackLimit Or m_lFrame >= LNG_MAX_FRAMES Then
            pvEnterProcedure = ucsErrOutOfStack
            Exit Function
        End If
        If m_lFrame = UBound(m_aFrames) Then
            ReDim Preserve m_aFrames(0 To 2 * m_lFrame + 1) As UcsFrameType
        End If
        m_lFrame = m_lFrame + 1
        m_aFrames(m_lFrame).Procedure = lProcedure
        m_aFrames(m_lFrame).ReturnPosition = lReturn
        m_aFrames(m_lFrame).CallPosition = lReturn - 2
        m_aFrames(m_lFrame).Extra = 0
        m_aFrames(m_lFrame).Base = lBase
        m_aFrames(m_lFrame).ResultType = .ResultType
        m_aFrames(m_lFrame).Handler = 0
        m_aFrames(m_lFrame).IsHandling = False
        m_aFrames(m_lFrame).Line = 0
        m_aFrames(m_lFrame).PendingFloor = g_lPendingFloor
        lSlot = lTop + LNG_SLOT
        lTop = lEnd
        lBase = lSlot - .ParamCount * LNG_SLOT
        m_aFrames(m_lFrame).Start = lBase
        lPos = .CodeStart
    End With
    Do While lSlot <= lEnd
        g_uMem.Longs(lSlot) = 0
        g_uMem.Longs(lSlot + 1) = 0
        g_uMem.Pointers(lSlot + LNG_VARIANT_DATA) = 0
        lSlot = lSlot + LNG_SLOT
    Loop
    With m_aLoaded(lProcedure)
        For lIdx = 0 To .MemoryCount - 1
            g_uMem.Pointers(lBase + .MemorySlots(lIdx)) = AllocValue(.MemoryTypes(lIdx))
        Next
    End With
End Function

'--- a call that is not in the code, made between two instructions
Private Function pvInjectCall(ByVal lProcedure As Long, ByVal lpObject As LongPtr, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    lTop = lTop + LNG_SLOT
    g_uMem.Pointers(lTop) = lpObject
    AddReference lpObject
    pvInjectCall = pvEnterProcedure(lProcedure, lPos, lPos, lBase, lTop)
    If pvInjectCall = ucsErrNone Then
        m_aFrames(m_lFrame).CallPosition = m_aFrames(m_lFrame).ReturnPosition
        g_lPendingFloor = g_lPending
    Else
        ReleaseReference lpObject
        lTop = lTop - LNG_SLOT
    End If
End Function

'--- ends the objects that nothing refers to, until one of them has a Class_Terminate to run
Private Function pvReleasePending(lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lpObject        As LongPtr
    Dim lProcedure      As Long
    Dim lFrame          As Long

    lFrame = m_lFrame
    Do While g_lPending > g_lPendingFloor
        lpObject = TakePendingObject()
        lProcedure = g_aTypes(GetObjectType(lpObject)).Terminate
        If lProcedure = 0 Then
            DestroyInstance lpObject
        ElseIf Not StartTerminate(lpObject) Then
            DestroyInstance lpObject
        Else
            pvReleasePending = pvInjectCall(lProcedure, lpObject, lPos, lBase, lTop)
            If pvReleasePending <> ucsErrNone Or m_lFrame > lFrame Then
                Exit Do
            End If
        End If
    Loop
    FreeDeadInstances
End Function

'--- the last call has ended. Module variables are released before the program ends
Private Function pvFinish(lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    pvFinish = pvReleasePending(lPos, lBase, lTop)
#If STUB_DLL = 0 Then
    If m_lFrame = 0 And Not m_bReleased Then
        pvReleaseGlobals
        pvFinish = pvReleasePending(lPos, lBase, lTop)
    End If
#End If
End Function

Private Sub pvLeaveProcedure(lPos As Long, lBase As LongPtr, lTop As LongPtr)
    Dim lIdx            As Long
    Dim lResult         As LongPtr

    m_lPos = lPos
#If STUB = 0 Then
    If g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) <> 0 And Not m_bEvaluating Then
        pvTrackReturn lPos, lBase, lTop
    End If
#End If
    With m_aLoaded(m_aFrames(m_lFrame).Procedure)
        For lIdx = 0 To .OwnedCount - 1
            ReleaseValue .OwnedTypes(lIdx), lBase + .OwnedSlots(lIdx)
        Next
        lTop = lBase - LNG_SLOT
        If .ResultSlot >= 0 Then
            lTop = lBase
            lResult = lBase + .ResultSlot * LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lResult)
            g_uMem.Longs(lTop + 1) = g_uMem.Longs(lResult + 1)
            If .ResultType = ucsTypVar Then
                g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = g_uMem.Pointers(lResult + LNG_VARIANT_DATA)
                g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = g_uMem.Pointers(lResult + LNG_VARIANT_HIGH)
            End If
        End If
        If .ResultType <> m_aFrames(m_lFrame).ResultType Then
            pvFixResult .ResultType, m_aFrames(m_lFrame).ResultType, lTop
        End If
    End With
    If m_aFrames(m_lFrame).IsHandling Then
        ClearError
    End If
    If m_aFrames(m_lFrame).Extra > 0 Then
        pvReleaseExtra m_aFrames(m_lFrame).Extra, m_aFrames(m_lFrame).ResultType, lBase, lTop
    End If
    lPos = m_aFrames(m_lFrame).ReturnPosition
    lBase = m_aFrames(m_lFrame).Base
    g_lPendingFloor = m_aFrames(m_lFrame).PendingFloor
    m_lFrame = m_lFrame - 1
#If STUB = 0 Then
    If m_bHasOld And m_lFrame > 0 Then
        If m_aLoaded(m_aFrames(m_lFrame).Procedure).NewIndex <> 0 Then
            g_uMem.Bytes(m_lFlags * 4 + ucsPfgReplace) = 1
        End If
    End If
#End If
End Sub

#If STUB = 0 Then
'--- the rest of the statement that has called belongs to the caller
Private Sub pvTrackReturn(ByVal lPos As Long, ByVal lBase As LongPtr, ByVal lTop As LongPtr)
    pvTrackChanges lPos, lBase, lTop
    EndWatches m_lFrame
    If m_lFrame > 1 Then
        m_lLastProcedure = m_aFrames(m_lFrame - 1).Procedure
        m_lLastPosition = m_aFrames(m_lFrame).ReturnPosition - 1
    End If
End Sub

'--- looks at the watched variables after the statement that was the last one to run
Private Sub pvTrackChanges(ByVal lPos As Long, ByVal lBase As LongPtr, ByVal lTop As LongPtr)
    m_lPos = lPos
    m_lBase = lBase
    m_lTop = lTop
    CheckWatches m_lLastProcedure, m_lLastPosition - m_aLoaded(m_lLastProcedure).CodeStart
End Sub
#End If

'--- a call by name takes any type as a Variant, and after an edit the caller can expect another type
Private Sub pvFixResult(ByVal eType As UcsDataTypeEnum, ByVal eExpected As UcsDataTypeEnum, lTop As LongPtr)
    If eExpected = ucsTypNone Then
        ReleaseValue eType, lTop
        lTop = lTop - LNG_SLOT
    ElseIf eType = ucsTypNone Then
        lTop = lTop + LNG_SLOT
        g_uMem.Longs(lTop) = 0
        g_uMem.Longs(lTop + 1) = 0
        If NeedsMemory(eExpected) Then
            g_uMem.Pointers(lTop) = AllocValue(eExpected)
        End If
    Else
#If STUB = 0 Then
        ConvertOwnedSlot eType, eExpected, lTop
        DropForwards
#Else
        If GetSlotType(g_aTypes, eType) = ucsTypRec Then
            '--- a Variant cannot hold a UDT
            ReleaseValue eType, lTop
            g_uMem.Longs(lTop) = 0
            g_uMem.Longs(lTop + 1) = 0
        Else
            ConvertToVariant eType, lTop
        End If
#End If
    End If
End Sub

'--- ends calls without running them further, until lFloor of them are left
Private Sub pvUnwind(ByVal lFloor As Long)
    Dim lIdx            As Long
    Dim lCallee         As LongPtr
    Dim lReturn         As Long

#If STUB = 0 Then
    If g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) <> 0 And Not m_bEvaluating And m_lFrame > lFloor Then
        EndWatches lFloor + 1
    End If
#End If
    Do While m_lFrame > lFloor
        If m_aLoaded(m_aFrames(m_lFrame).Procedure).IsInitialize Then
            '--- there is no Class_Terminate for this object
            StartTerminate g_uMem.Pointers(m_lBase)
        End If
        With m_aLoaded(m_aFrames(m_lFrame).Procedure)
            For lIdx = 0 To .OwnedCount - 1
                ReleaseValue .OwnedTypes(lIdx), m_lBase + .OwnedSlots(lIdx)
            Next
            If .ResultSlot >= 0 Then
                ReleaseValue .ResultType, m_lBase + .ResultSlot * LNG_SLOT
            End If
        End With
        lCallee = m_lBase
        lReturn = m_aFrames(m_lFrame).CallPosition
        m_lBase = m_aFrames(m_lFrame).Base
        g_lPendingFloor = m_aFrames(m_lFrame).PendingFloor
        m_lFrame = m_lFrame - 1
        If m_lFrame > lFloor Then
            pvDropStack m_aFrames(m_lFrame).Procedure, lReturn, m_lBase, lCallee
        End If
    Loop
End Sub

'--- releases the values that an unfinished statement has on the stack below lEnd
Private Sub pvDropStack(ByVal lProcedure As Long, ByVal lPos As Long, ByVal lBase As LongPtr, ByVal lEnd As LongPtr)
    Dim aTypes()        As Long
    Dim lIdx            As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lPops           As Long
    Dim lCount          As Long
    Dim lSlot           As LongPtr

    ReDim aTypes(0 To m_aLoaded(lProcedure).MaxStack + 1) As Long
    lIdx = m_aLoaded(lProcedure).CodeStart + m_aLoaded(lProcedure).Statements(pvFindStatement(lProcedure, lPos))
    Do While lIdx < lPos
        Select Case m_aCode(lIdx)
        Case ucsOpcCall, ucsOpcCallMethod, ucsOpcCallVirtual
            lPops = m_aLoaded(m_aCode(lIdx + 1)).ParamCount
            ePush = m_aLoaded(m_aCode(lIdx + 1)).ResultType
        Case ucsOpcCallBuiltin
            GetBuiltinStack CLng(m_aCode(lIdx + 1)), lPops, ePush
        Case ucsOpcElementRef
            lPops = CLng(m_aCode(lIdx + 1)) + 1
            ePush = ucsTypPtr
        Case ucsOpcFixedRef
            lPops = g_aTypes(m_aCode(lIdx + 1)).DimCount + 1
            ePush = ucsTypPtr
        Case ucsOpcReDim, ucsOpcReDimPreserve
            '--- the number of dimensions is the constant pushed by the instruction before
            lPops = 2 * CLng(m_aCode(lIdx - 1) And &HFF) + 2
            ePush = ucsTypNone
        Case ucsOpcMakeArray
            lPops = CLng(m_aCode(lIdx + 1))
            ePush = ucsTypArr
        Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore
            lPops = g_aLateCalls(m_aCode(lIdx + 1)).ArgCount + 1
            ePush = IIf(m_aCode(lIdx) = ucsOpcLateStore, ucsTypNone, ucsTypVar)
        Case ucsOpcMoveDown
            aTypes(lCount - 1 - m_aCode(lIdx + 1)) = aTypes(lCount - 1)
            lPops = 1
            ePush = ucsTypNone
        Case Else
            lPops = GetOpcodePops(CLng(m_aCode(lIdx)))
            ePush = GetOpcodePush(CLng(m_aCode(lIdx)))
        End Select
        lCount = lCount - lPops
        If ePush <> ucsTypNone Then
            aTypes(lCount) = ePush
            lCount = lCount + 1
        End If
        If GetOpcodeOperand(CLng(m_aCode(lIdx))) <> ucsOpdNone Then
            lIdx = lIdx + 1
        End If
        lIdx = lIdx + 1
    Loop
    lSlot = lBase + m_aLoaded(lProcedure).LocalCount * LNG_SLOT
    For lIdx = 0 To lCount - 1
        If lSlot < lEnd Then
            ReleaseValue aTypes(lIdx), lSlot
        End If
        lSlot = lSlot + LNG_SLOT
    Next
End Sub

#If STUB = 0 Then
Private Function pvGetFrameBase(ByVal lDepth As Long) As LongPtr
    pvGetFrameBase = m_aFrames(m_lFrame - lDepth).Start
End Function

Public Function FormatMemory(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As String
    Dim lTop            As LongPtr
    Dim lpVariable      As LongPtr
    Dim eRecord         As UcsDataTypeEnum

    If eType = ucsTypNone Then
        Exit Function
    ElseIf Not HasValidMemory(eType, lpValue) Then
        FormatMemory = STR_BAD_ADDRESS
        Exit Function
    End If
    If eType >= LNG_TYPE_FIRST Or eType = ucsTypObj Then
        FormatMemory = pvFormatComplex(eType, lpValue)
        Exit Function
    End If
    If eType = ucsTypVar Then
        lTop = GetVariantTarget(lpValue) \ 4
        If GetVariantArray(lTop, lpVariable) Then
            FormatMemory = pvFormatArray(g_uMem.Pointers(lpVariable \ 4))
            Exit Function
        ElseIf IsVariantObject(lTop) Then
            FormatMemory = pvFormatObject(GetVariantObject(lTop))
            Exit Function
        ElseIf GetRecord(lTop, eRecord, lpVariable) Then
            FormatMemory = pvFormatComplex(eRecord, lpVariable)
            Exit Function
        End If
    End If
    lTop = m_lTop + LNG_SLOT
    LoadValue eType, lpValue, lTop
    If eType = ucsTypVar Then
        DescribeVariant lTop
        FormatMemory = g_uMem.Strings(lTop)
    ElseIf eType = ucsTypStr Then
        FormatMemory = """" & Replace(g_uMem.Strings(lTop), """", """""") & """"
    Else
        If ConvertSlot(eType, ucsTypStr, lTop) = ucsErrNone Then
            FormatMemory = g_uMem.Strings(lTop)
        End If
    End If
    g_uMem.Strings(lTop) = vbNullString
End Function

Private Function pvFormatComplex(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As String
    Dim sText           As String
    Dim lIdx            As Long

    Select Case GetSlotType(g_aTypes, eType)
    Case ucsTypObj
        sText = pvFormatObject(g_uMem.Pointers(lpValue \ 4))
    Case ucsTypArr
        sText = pvFormatArray(g_uMem.Pointers(lpValue \ 4))
    Case Else
        If g_aTypes(eType).Kind = ucsKndFixedString Then
            sText = """" & Replace(GetFixedString(eType, lpValue), """", """""") & """"
        Else
            For lIdx = 1 To g_aTypes(eType).FieldCount
                With g_aTypes(eType).Fields(lIdx)
                    sText = sText & IIf(lIdx > 1, ", ", vbNullString) & .Name & "=" & FormatField(.DataType, lpValue + .Offset)
                End With
                If Len(sText) > LNG_MAX_TEXT Then
                    sText = sText & ", ..."
                    Exit For
                End If
            Next
            sText = "{" & sText & "}"
        End If
    End Select
    pvFormatComplex = sText
End Function

'--- an array with a fixed size inside a UDT has no descriptor
Public Function FormatField(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr) As String
    Dim lpArray         As LongPtr

    If GetTypeKind(g_aTypes, eType) = ucsKndArray Then
        If g_aTypes(eType).DimCount > 0 Then
            lpArray = CreateArrayView(eType, lpValue)
            FormatField = pvFormatArray(lpArray)
            ReleaseArray lpArray
            Exit Function
        End If
    End If
    FormatField = FormatMemory(eType, lpValue)
End Function

Private Function pvFormatObject(ByVal lpObject As LongPtr) As String
    lpObject = GetViewObject(lpObject)
    If lpObject = 0 Then
        pvFormatObject = "Nothing"
    ElseIf IsOwnObject(lpObject) Then
        pvFormatObject = "{" & g_aTypes(GetObjectType(lpObject)).Name & "}"
    Else
        pvFormatObject = "{" & GetExternalName(lpObject) & "}"
    End If
End Function

Private Function pvFormatArray(ByVal lpArray As LongPtr) As String
    Dim lDims           As Long
    Dim lIdx            As Long
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim sText           As String

    If lpArray = 0 Then
        pvFormatArray = "()"
        Exit Function
    End If
    lDims = g_uMem.Ints(lpArray \ 2)
    For lIdx = 1 To lDims
        GetArrayBound lpArray, lIdx, False, lLow
        GetArrayBound lpArray, lIdx, True, lHigh
        sText = sText & IIf(lIdx > 1, ", ", vbNullString) & lLow & " To " & lHigh
    Next
    sText = "(" & sText & ")"
    For lIdx = 0 To CountArrayElements(lpArray) - 1
        If lIdx = LNG_MAX_ITEMS Or Len(sText) > LNG_MAX_TEXT Then
            sText = sText & " ..."
            Exit For
        End If
        sText = sText & " " & FormatMemory(GetElementType(lpArray), GetItemAddress(lpArray, lIdx))
    Next
    pvFormatArray = sText
End Function

'--- moving a frame to the new version of its procedure

Private Sub pvMigrateFrame(lPos As Long, lBase As LongPtr, lTop As LongPtr)
    Dim lOld            As Long
    Dim lNew            As Long

    Do
        lOld = m_aFrames(m_lFrame).Procedure
        lNew = m_aLoaded(lOld).NewIndex
        If lNew = 0 Then
            Exit Do
        End If
        pvMoveSlots lOld, lNew, lBase
        With m_aLoaded(lNew)
            lPos = .CodeStart + .Statements(m_aLoaded(lOld).StatementMap(pvFindStatement(lOld, lPos)))
            lTop = lBase + (.LocalCount - 1) * LNG_SLOT
        End With
        With m_aFrames(m_lFrame)
            If .Handler > 0 Then
                .Handler = pvMapPosition(lOld, lNew, .Handler)
            End If
            If .IsHandling Then
                .ErrorPosition = pvMapPosition(lOld, lNew, .ErrorPosition)
            End If
        End With
        m_lStopPosition = 0
        m_aFrames(m_lFrame).Procedure = lNew
        If g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) <> 0 Then
            m_lPos = lPos
            m_lBase = lBase
            m_lTop = lTop
            MoveWatches m_lFrame, m_aLoaded(lOld).SlotMap
        End If
    Loop
    g_uMem.Bytes(m_lFlags * 4 + ucsPfgReplace) = 0
End Sub

Private Function pvMapPosition(ByVal lOld As Long, ByVal lNew As Long, ByVal lPos As Long) As Long
    pvMapPosition = m_aLoaded(lNew).CodeStart + m_aLoaded(lNew).Statements(m_aLoaded(lOld).StatementMap(pvFindStatement(lOld, lPos)))
End Function

'--- for every new slot the map has an old slot, -1 for an empty value or -2 - N for a reference to the new slot N
Private Sub pvMoveSlots(ByVal lOld As Long, ByVal lNew As Long, ByVal lBase As LongPtr)
    Dim lCount          As Long
    Dim aOld()          As Long
    Dim lIdx            As Long

    lCount = m_aLoaded(lOld).LocalCount
    ReDim aOld(0 To lCount * LNG_SLOT) As Long
    For lIdx = 0 To lCount * LNG_SLOT - 1
        aOld(lIdx) = g_uMem.Longs(lBase + lIdx)
    Next
    '--- references come last, because they can lead to the values
    For lIdx = 0 To m_aLoaded(lNew).LocalCount - 1
        If Not m_aLoaded(lNew).Locals(lIdx).IsByRef Then
            pvMoveSlot lOld, lNew, lIdx, pvGetMappedSlot(lOld, lIdx), lBase, aOld
        End If
    Next
    For lIdx = 0 To m_aLoaded(lNew).LocalCount - 1
        If m_aLoaded(lNew).Locals(lIdx).IsByRef Then
            pvMoveReference lOld, lNew, lIdx, pvGetMappedSlot(lOld, lIdx), lBase, aOld
        End If
    Next
    For lIdx = 0 To lCount - 1
        If Not m_aLoaded(lOld).Locals(lIdx).IsByRef Then
            ReleaseValue m_aLoaded(lOld).Locals(lIdx).DataType, VarPtr(aOld(lIdx * LNG_SLOT)) \ 4
        End If
    Next
    DropForwards
End Sub

Private Function pvGetMappedSlot(ByVal lOld As Long, ByVal lSlot As Long) As Long
    pvGetMappedSlot = -1
    If lSlot < UBound(m_aLoaded(lOld).SlotMap) Then
        pvGetMappedSlot = m_aLoaded(lOld).SlotMap(lSlot)
    End If
End Function

Private Sub pvMoveSlot(ByVal lOld As Long, ByVal lNew As Long, ByVal lSlot As Long, ByVal lFrom As Long, ByVal lBase As LongPtr, aOld() As Long)
    Dim eNew            As UcsDataTypeEnum
    Dim lTop            As LongPtr
    Dim lpValue         As LongPtr

    eNew = m_aLoaded(lNew).Locals(lSlot).DataType
    lTop = lBase + lSlot * LNG_SLOT
    If lFrom >= 0 Then
        If Not m_aLoaded(lOld).Locals(lFrom).IsByRef Then
            MoveVariant lTop, VarPtr(aOld(lFrom * LNG_SLOT)) \ 4
            g_uMem.Pointers(VarPtr(aOld(lFrom * LNG_SLOT)) \ 4) = 0
            ConvertOwnedSlot m_aLoaded(lOld).Locals(lFrom).DataType, eNew, lTop, Original:=(lBase + lFrom * LNG_SLOT) * 4
            Exit Sub
        End If
    End If
    g_uMem.Longs(lTop) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = 0
    If NeedsMemory(eNew) Then
        g_uMem.Pointers(lTop) = AllocValue(eNew)
    End If
    If lFrom >= 0 Then
        '--- a value of its own instead of a reference
        lpValue = lTop * 4
        If GetSlotType(g_aTypes, eNew) = ucsTypRec Then
            lpValue = g_uMem.Pointers(lTop)
        End If
        ConvertVariable m_aLoaded(lOld).Locals(lFrom).DataType, g_uMem.Pointers(VarPtr(aOld(lFrom * LNG_SLOT)) \ 4), eNew, lpValue, InRecord:=True
    End If
End Sub

Private Sub pvMoveReference(ByVal lOld As Long, ByVal lNew As Long, ByVal lSlot As Long, ByVal lFrom As Long, ByVal lBase As LongPtr, aOld() As Long)
    Dim eNew            As UcsDataTypeEnum
    Dim lpValue         As LongPtr
    Dim eOld            As UcsDataTypeEnum

    eNew = m_aLoaded(lNew).Locals(lSlot).DataType
    If lFrom <= -2 Then
        lpValue = (lBase + (-2 - lFrom) * LNG_SLOT) * 4
        If GetSlotType(g_aTypes, eNew) = ucsTypRec Then
            lpValue = g_uMem.Pointers(lpValue \ 4)
        End If
    ElseIf lFrom >= 0 Then
        If m_aLoaded(lOld).Locals(lFrom).IsByRef And g_uMem.Pointers(VarPtr(aOld(lFrom * LNG_SLOT)) \ 4) <> 0 Then
            lpValue = g_uMem.Pointers(VarPtr(aOld(lFrom * LNG_SLOT)) \ 4)
            eOld = m_aLoaded(lOld).Locals(lFrom).DataType
            If eOld <> eNew Then
                lpValue = ForwardReference(lpValue, eOld, eNew)
            Else
                ForwardAddress lpValue, eOld
            End If
        End If
    End If
    g_uMem.Pointers(lBase + lSlot * LNG_SLOT) = lpValue
End Sub

'--- called for statements only while there is something to check. Moves on if the program does not stop
Private Function pvCheckStatement(lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsStopEnum
    Dim bHidden         As Boolean

    If g_uMem.Bytes(m_lFlags * 4 + ucsPfgReplace) <> 0 Then
        If m_aLoaded(m_aFrames(m_lFrame).Procedure).NewIndex <> 0 Then
            pvMigrateFrame lPos, lBase, lTop
        End If
    End If
    '--- only a breakpoint stops in the standard library, from there it can be stepped through
    bHidden = (m_aLoaded(m_aFrames(m_lFrame).Procedure).IsLibrary And Not m_bRunLibrary)
    If g_uMem.Bytes(m_lFlags * 4 + ucsPfgWatch) <> 0 And Not m_bEvaluating Then
        pvTrackChanges lPos, lBase, lTop
        If Not m_aLoaded(m_aFrames(m_lFrame).Procedure).IsNative Then
            m_lLastProcedure = m_aFrames(m_lFrame).Procedure
            m_lLastPosition = lPos
            If HasNews() And Not bHidden Then
                pvCheckStatement = ucsStpData
            End If
        End If
    End If
    If m_aCode(lPos) = ucsOpcBroken Then
        pvCheckStatement = ucsStpBroken
    ElseIf g_uMem.Bytes(m_lFlags * 4 + ucsPfgPause) <> 0 And (Not bHidden Or (m_bEvaluating And Not m_bMayStop)) Then
        pvCheckStatement = ucsStpPause
    ElseIf m_bEvaluating And (Not m_bMayStop Or m_lFrame = m_lImmediateFrame) Then
        '--- it only runs to its end
    ElseIf pvCheckStatement = ucsStpNone Then
        If m_aCode(lPos) = ucsOpcBreak Then
            m_lPos = lPos
            m_lBase = lBase
            m_lTop = lTop
            If CheckRule(lPos) Then
                pvCheckStatement = ucsStpBreakpoint
            End If
        End If
        If pvCheckStatement = ucsStpNone And Not bHidden Then
            Select Case m_eRunMode
            Case ucsRunInto
                If Not m_aLoaded(m_aFrames(m_lFrame).Procedure).IsNative Then
                    pvCheckStatement = ucsStpStep
                End If
            Case ucsRunOver
                If m_lFrame <= m_lRunFrame Then
                    pvCheckStatement = ucsStpStep
                End If
            Case ucsRunOut
                If m_lFrame < m_lRunFrame Then
                    pvCheckStatement = ucsStpStep
                End If
            End Select
        End If
    End If
    If pvCheckStatement = ucsStpNone Then
        lPos = lPos + 1
    End If
End Function
#End If

'--- errors

'--- the number of the nearest call that handles errors, 0 if there is none
Private Function pvFindHandler() As Long
    Dim lFrame          As Long

    For lFrame = m_lFrame To m_lFloor + 1 Step -1
        If m_aLoaded(m_aFrames(lFrame).Procedure).IsEvent And lFrame < m_lFrame Then
            '--- as in VB6, the one who raises the event does not get the errors of those who handle it
            Exit For
        ElseIf m_aFrames(lFrame).Handler <> 0 And Not m_aFrames(lFrame).IsHandling Then
            pvFindHandler = lFrame
            Exit For
        End If
    Next
End Function

#If STUB = 0 Then
'--- the debugger shows an error before the program handles it
Private Function pvStopsAtError(ByVal eError As UcsErrorEnum) As Boolean
    Dim lFrame          As Long

    If Not m_bDebugging Or m_bEvaluating Then
        Exit Function
    ElseIf m_bRaising Then
        m_bRaising = False
        Exit Function
    ElseIf IsErrorIgnored(eError) Then
        Exit Function
    End If
    lFrame = pvFindHandler()
    If lFrame > 0 Then
        pvStopsAtError = Not m_aLoaded(m_aFrames(lFrame).Procedure).IsLibrary
    Else
        pvStopsAtError = (m_lFloor > 0 And Not m_bMustHandle And Not pvIsInLibrary())
    End If
    m_bErrorStop = pvStopsAtError
End Function

'--- code outside has called the standard library and gets the error as a number, no statement of the program has failed
Private Function pvIsInLibrary() As Boolean
    Dim lFrame          As Long

    For lFrame = m_lFloor + 1 To m_lFrame
        If Not m_aLoaded(m_aFrames(lFrame).Procedure).IsLibrary And Not m_aLoaded(m_aFrames(lFrame).Procedure).IsNative Then
            Exit Function
        End If
    Next
    pvIsInLibrary = True
End Function
#End If

'--- continues in the nearest call that handles errors. The calls above it end
Private Function pvHandleError(ByVal eError As UcsErrorEnum, lPos As Long, lBase As LongPtr, lTop As LongPtr) As Boolean
    Dim lFrame          As Long
    Dim lCallee         As LongPtr

    lFrame = pvFindHandler()
    If lFrame = 0 Then
        Exit Function
    End If
    pvDropStack m_aFrames(m_lFrame).Procedure, lPos, lBase, m_lStackLimit
    m_lBase = lBase
    Do While m_lFrame > lFrame
        lCallee = m_lBase
        lPos = m_aFrames(m_lFrame).CallPosition
        pvUnwind m_lFrame - 1
        pvDropStack m_aFrames(m_lFrame).Procedure, lPos, m_lBase, lCallee
    Loop
    lBase = m_lBase
    SetError eError, m_aFrames(m_lFrame).Line
    With m_aFrames(m_lFrame)
        pvClearTemps .Procedure, pvFindStatement(.Procedure, lPos), lBase
        .ErrorPosition = m_aLoaded(.Procedure).CodeStart + m_aLoaded(.Procedure).Statements(pvFindStatement(.Procedure, lPos))
        If .Handler = LNG_HANDLER_NEXT Then
            lPos = pvGetNextPosition(.Procedure, .ErrorPosition)
        Else
            .IsHandling = True
            lPos = .Handler
        End If
        lTop = lBase + (m_aLoaded(.Procedure).LocalCount - 1) * LNG_SLOT
#If STUB = 0 Then
        If m_aLoaded(.Procedure).NewIndex <> 0 Then
            g_uMem.Bytes(m_lFlags * 4 + ucsPfgReplace) = 1
        End If
#End If
    End With
    pvHandleError = True
End Function

'--- the values that a statement keeps until its end
Private Sub pvClearTemps(ByVal lProcedure As Long, ByVal lStatement As Long, ByVal lBase As LongPtr)
    Dim lIdx            As Long

    With m_aLoaded(lProcedure)
        For lIdx = .ParamCount To .LocalCount - 1
            If .Locals(lIdx).Role >= LNG_ROLE_TEMP And .Locals(lIdx).Statement = lStatement And Not .Locals(lIdx).IsByRef Then
                ReleaseValue .Locals(lIdx).DataType, lBase + lIdx * LNG_SLOT
            End If
        Next
    End With
End Sub

'--- the first statement of an Else branch does not follow the last one of the branch before it
Private Function pvGetNextPosition(ByVal lProcedure As Long, ByVal lPos As Long) As Long
    Dim lIdx            As Long

    lIdx = pvFindStatement(lProcedure, lPos) + 1
    With m_aLoaded(lProcedure)
        Do While lIdx <= .StatementCount
            If .Skips(lIdx) = 0 Then
                Exit Do
            End If
            lIdx = .Skips(lIdx)
        Loop
        If lIdx > .StatementCount Then
            lIdx = .StatementCount
        End If
        pvGetNextPosition = .CodeStart + .Statements(lIdx)
    End With
End Function

Private Function pvExecuteHandling(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, lPos As Long) As UcsErrorEnum
    With m_aFrames(m_lFrame)
        Select Case eOpcode
        Case ucsOpcOnError
            .Handler = lOperand
            ClearError
            lPos = lPos + 2
        Case ucsOpcOnErrorOff
            .Handler = 0
            ClearError
            lPos = lPos + 1
        Case ucsOpcOnErrorNext
            .Handler = LNG_HANDLER_NEXT
            ClearError
            lPos = lPos + 1
        Case ucsOpcSetLine
            .Line = lOperand
            lPos = lPos + 2
        Case ucsOpcResume, ucsOpcResumeNext, ucsOpcResumeAt
            If Not .IsHandling Then
                pvExecuteHandling = ucsErrResumeWithoutError
                Exit Function
            End If
            .IsHandling = False
            ClearError
            If eOpcode = ucsOpcResume Then
                lPos = .ErrorPosition
            ElseIf eOpcode = ucsOpcResumeNext Then
                lPos = pvGetNextPosition(.Procedure, .ErrorPosition)
            Else
                lPos = lOperand
            End If
        End Select
    End With
End Function

'--- the interpreter

Private Function pvRun() As UcsStopEnum
    Dim lTop            As LongPtr
    Dim eError          As UcsErrorEnum
    Dim lPos            As Long
    Dim lBase           As LongPtr
    Dim lOperand        As LongPtr
    Dim eOpcode         As UcsOpcodeEnum
    Dim lpPlace         As LongPtr
    Dim lLeft           As Long
    Dim lRight          As Long
    Dim dblResult       As Double
    Dim eStop           As UcsStopEnum

    lPos = m_lPos
    lBase = m_lBase
    lTop = m_lTop
    eError = m_eError
    Do
        If eError <> ucsErrNone Then
#If STUB Then
            If eError = ucsErrEnded Then
                eError = ucsErrNone
                eStop = ucsStpEnded
                Exit Do
            End If
#End If
            If eError <> ucsErrPending Then
#If STUB = 0 Then
                If pvStopsAtError(eError) Then
                    Exit Do
                End If
#End If
                If Not pvHandleError(eError, lPos, lBase, lTop) Then
                    Exit Do
                End If
            End If
            eError = pvReleasePending(lPos, lBase, lTop)
            If eError <> ucsErrNone Then
                Exit Do
            End If
        End If
        eOpcode = CLng(m_aCode(lPos))
        lOperand = m_aCode(lPos + 1)
        Select Case eOpcode
        '--- flow
#If STUB Then
        Case ucsOpcStmt
            lPos = lPos + 1
#Else
        Case ucsOpcStmt
            If g_uMem.Longs(m_lFlags) = 0 Then
                lPos = lPos + 1
            Else
                eStop = pvCheckStatement(lPos, lBase, lTop)
                If eStop <> ucsStpNone Then
                    Exit Do
                End If
            End If
        Case ucsOpcBreak, ucsOpcBroken
            eStop = pvCheckStatement(lPos, lBase, lTop)
            If eStop <> ucsStpNone Then
                Exit Do
            End If
#End If
        Case ucsOpcNop
            lPos = lPos + 1
        Case ucsOpcJump
            lPos = CLng(lOperand)
        Case ucsOpcJumpIf
            If g_uMem.Ints(lTop * 2) <> 0 Then
                lPos = CLng(lOperand)
            Else
                lPos = lPos + 2
            End If
            lTop = lTop - LNG_SLOT
        Case ucsOpcJumpIfNot
            If g_uMem.Ints(lTop * 2) = 0 Then
                lPos = CLng(lOperand)
            Else
                lPos = lPos + 2
            End If
            lTop = lTop - LNG_SLOT
        Case ucsOpcCall
            eError = pvEnterProcedure(CLng(lOperand), lPos + 2, lPos, lBase, lTop)
        Case ucsOpcRet
            pvLeaveProcedure lPos, lBase, lTop
            If m_lFrame = m_lFloor Then
                eError = pvFinish(lPos, lBase, lTop)
                If m_lFrame = m_lFloor Then
                    eStop = ucsStpEnded
                    Exit Do
                End If
            ElseIf g_lPending > g_lPendingFloor Then
                eError = ucsErrPending
            End If
        Case ucsOpcEnd
            eStop = ucsStpEnded
            Exit Do
        Case ucsOpcStop
            If Not m_bDebugging Then
                eStop = ucsStpEnded
                Exit Do
            ElseIf (m_bEvaluating And Not m_bMayStop) Or m_lStopPosition = lPos Then
                m_lStopPosition = 0
                lPos = lPos + 1
            Else
                eStop = ucsStpBreakpoint
                m_lStopPosition = lPos
                With m_aLoaded(m_aFrames(m_lFrame).Procedure)
                    lPos = .CodeStart + .Statements(pvFindStatement(m_aFrames(m_lFrame).Procedure, lPos))
                End With
                Exit Do
            End If
#If STUB = 0 Then
        Case ucsOpcFail
            g_uErr.IsRaised = False
            eError = ucsErrAssertion
            Exit Do
#End If
        Case ucsOpcLoopStart
            g_uMem.Longs(lBase + lOperand + 2) = 1
            lPos = lPos + 2
        Case ucsOpcLoopCheck
            If g_uMem.Longs(lBase + lOperand + 2) = 0 Then
                eError = ucsErrLoopNotStarted
            Else
                lPos = lPos + 2
            End If
        Case ucsOpcLoopCheckVar
            If g_uMem.Ints((lBase + lOperand) * 2) = 0 Then
                eError = ucsErrLoopNotStarted
            Else
                lPos = lPos + 2
            End If
        Case ucsOpcTestVar
            eError = TestVariant(lTop)
            If eError = ucsErrNone Then
                lPos = lPos + 1
            End If
        Case ucsOpcCallBuiltin
            m_lPos = lPos
            eError = CallBuiltin(CLng(lOperand), lTop)
            If eError = ucsErrNone Then
                lPos = lPos + 2
                If g_lPending > g_lPendingFloor Then
                    eError = ucsErrPending
                End If
            End If
        '--- addresses
        Case ucsOpcPushConstRef
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = lOperand * 4
            lPos = lPos + 2
        Case ucsOpcPushLocalRef
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = (lBase + lOperand) * 4
            lPos = lPos + 2
        Case ucsOpcPushGlobalRef
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = lOperand * 4
            lPos = lPos + 2
        Case ucsOpcPushParamRef
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lBase + lOperand)
            lPos = lPos + 2
        '--- fields and elements
        Case ucsOpcFieldRef
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lTop) + lOperand
            lPos = lPos + 2
        Case ucsOpcMeFieldRef
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lBase) + lOperand
            lPos = lPos + 2
        Case ucsOpcElementRef
            If lOperand = 1 Then
                '--- lpPlace is the descriptor, lRight the index from 0
                lpPlace = g_uMem.Pointers(g_uMem.Pointers(lTop - LNG_SLOT) \ 4) \ 4
                If lpPlace = 0 Then
                    eError = ucsErrSubscript
                ElseIf g_uMem.Ints(lpPlace * 2) <> 1 Then
                    eError = ucsErrSubscript
                Else
                    lRight = g_uMem.Longs(lTop) - g_uMem.Longs(lpPlace + ucsArpLower)
                    If g_uMem.Longs(lTop) < g_uMem.Longs(lpPlace + ucsArpLower) Or lRight >= g_uMem.Longs(lpPlace + ucsArpCount) Then
                        eError = ucsErrSubscript
                    Else
                        lTop = lTop - LNG_SLOT
                        g_uMem.Pointers(lTop) = g_uMem.Pointers(lpPlace + ucsArpData) + lRight * g_uMem.Longs(lpPlace + ucsArpItemSize)
                        lPos = lPos + 2
                    End If
                End If
            Else
                eError = GetElementAddress(g_uMem.Pointers(g_uMem.Pointers(lTop - lOperand * LNG_SLOT) \ 4), lTop - (lOperand - 1) * LNG_SLOT, CLng(lOperand), lpPlace)
                If eError = ucsErrNone Then
                    lTop = lTop - lOperand * LNG_SLOT
                    g_uMem.Pointers(lTop) = lpPlace
                    lPos = lPos + 2
                End If
            End If
        Case ucsOpcLoadIndLong
            g_uMem.Longs(lTop) = g_uMem.Longs(g_uMem.Pointers(lTop) \ 4)
            lPos = lPos + 1
        Case ucsOpcLoadIndByte
            g_uMem.Longs(lTop) = g_uMem.Bytes(g_uMem.Pointers(lTop))
            lPos = lPos + 1
        Case ucsOpcLoadIndInt
            g_uMem.Longs(lTop) = g_uMem.Ints(g_uMem.Pointers(lTop) \ 2)
            lPos = lPos + 1
        Case ucsOpcStoreIndLong
            g_uMem.Longs(g_uMem.Pointers(lTop) \ 4) = g_uMem.Longs(lTop - LNG_SLOT)
            lTop = lTop - 2 * LNG_SLOT
            lPos = lPos + 1
        Case ucsOpcStoreIndByte
            g_uMem.Bytes(g_uMem.Pointers(lTop)) = g_uMem.Bytes((lTop - LNG_SLOT) * 4)
            lTop = lTop - 2 * LNG_SLOT
            lPos = lPos + 1
        '--- constants and variables of up to 4 bytes
        Case ucsOpcPushBool, ucsOpcPushByte, ucsOpcPushInt, ucsOpcPushLong
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = CLng(lOperand)
            lPos = lPos + 2
        Case ucsOpcLoadLocalLong, ucsOpcLoadLocalInt, ucsOpcLoadLocalBool, ucsOpcLoadLocalByte, ucsOpcLoadLocalSng
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lBase + lOperand)
            lPos = lPos + 2
        Case ucsOpcStoreLocalLong, ucsOpcStoreLocalInt, ucsOpcStoreLocalBool, ucsOpcStoreLocalByte, ucsOpcStoreLocalSng
            g_uMem.Longs(lBase + lOperand) = g_uMem.Longs(lTop)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        Case ucsOpcPushSng, ucsOpcLoadGlobalLong, ucsOpcLoadGlobalInt, ucsOpcLoadGlobalBool, ucsOpcLoadGlobalByte, ucsOpcLoadGlobalSng
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lOperand)
            lPos = lPos + 2
        Case ucsOpcStoreGlobalLong, ucsOpcStoreGlobalInt, ucsOpcStoreGlobalBool, ucsOpcStoreGlobalByte, ucsOpcStoreGlobalSng
            g_uMem.Longs(lOperand) = g_uMem.Longs(lTop)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        '--- constants and variables of 8 bytes
        Case ucsOpcLoadLocalDbl, ucsOpcLoadLocalCur, ucsOpcLoadLocalDate
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lBase + lOperand)
            g_uMem.Longs(lTop + 1) = g_uMem.Longs(lBase + lOperand + 1)
            lPos = lPos + 2
        Case ucsOpcStoreLocalDbl, ucsOpcStoreLocalCur, ucsOpcStoreLocalDate
            g_uMem.Longs(lBase + lOperand) = g_uMem.Longs(lTop)
            g_uMem.Longs(lBase + lOperand + 1) = g_uMem.Longs(lTop + 1)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        Case ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate, ucsOpcPushWide, ucsOpcLoadGlobalDbl, ucsOpcLoadGlobalCur, ucsOpcLoadGlobalDate
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lOperand)
            g_uMem.Longs(lTop + 1) = g_uMem.Longs(lOperand + 1)
            lPos = lPos + 2
        Case ucsOpcStoreGlobalDbl, ucsOpcStoreGlobalCur, ucsOpcStoreGlobalDate
            g_uMem.Longs(lOperand) = g_uMem.Longs(lTop)
            g_uMem.Longs(lOperand + 1) = g_uMem.Longs(lTop + 1)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        '--- strings; a free slot is cleared before it is assigned, a store moves the string
        Case ucsOpcPushStr, ucsOpcLoadGlobalStr
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = 0
            g_uMem.Strings(lTop) = g_uMem.Strings(lOperand)
            lPos = lPos + 2
        Case ucsOpcLoadLocalStr
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = 0
            g_uMem.Strings(lTop) = g_uMem.Strings(lBase + lOperand)
            lPos = lPos + 2
        Case ucsOpcStoreLocalStr
            g_uMem.Strings(lBase + lOperand) = vbNullString
            g_uMem.Pointers(lBase + lOperand) = g_uMem.Pointers(lTop)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        Case ucsOpcStoreGlobalStr
            g_uMem.Strings(lOperand) = vbNullString
            g_uMem.Pointers(lOperand) = g_uMem.Pointers(lTop)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        Case ucsOpcPopStr
            g_uMem.Strings(lTop) = vbNullString
            lTop = lTop - LNG_SLOT
            lPos = lPos + 1
        Case ucsOpcConcat
            lTop = lTop - LNG_SLOT
            g_uMem.Strings(lTop) = g_uMem.Strings(lTop) & g_uMem.Strings(lTop + LNG_SLOT)
            g_uMem.Strings(lTop + LNG_SLOT) = vbNullString
            lPos = lPos + 1
        Case ucsOpcAppend
            '--- the variable is not copied first, so it can grow at the same place
            lpPlace = g_uMem.Pointers(lTop) \ 4
            lTop = lTop - LNG_SLOT
            g_uMem.Strings(lpPlace) = g_uMem.Strings(lpPlace) & g_uMem.Strings(lTop)
            g_uMem.Strings(lTop) = vbNullString
            lTop = lTop - LNG_SLOT
            lPos = lPos + 1
        '--- Long
        Case ucsOpcAddLong
            lLeft = g_uMem.Longs(lTop - LNG_SLOT)
            lRight = g_uMem.Longs(lTop)
            If lRight >= 0 Then
                If lLeft > LNG_MAX_LONG - lRight Then
                    eError = ucsErrOverflow
                End If
            ElseIf lLeft < LNG_MIN_LONG - lRight Then
                eError = ucsErrOverflow
            End If
            If eError = ucsErrNone Then
                lTop = lTop - LNG_SLOT
                g_uMem.Longs(lTop) = lLeft + lRight
                lPos = lPos + 1
            End If
        Case ucsOpcSubLong
            lLeft = g_uMem.Longs(lTop - LNG_SLOT)
            lRight = g_uMem.Longs(lTop)
            If lRight >= 0 Then
                If lLeft < LNG_MIN_LONG + lRight Then
                    eError = ucsErrOverflow
                End If
            ElseIf lLeft > LNG_MAX_LONG + lRight Then
                eError = ucsErrOverflow
            End If
            If eError = ucsErrNone Then
                lTop = lTop - LNG_SLOT
                g_uMem.Longs(lTop) = lLeft - lRight
                lPos = lPos + 1
            End If
        Case ucsOpcMulLong
            dblResult = CDbl(g_uMem.Longs(lTop - LNG_SLOT)) * g_uMem.Longs(lTop)
            If dblResult < -2147483648# Or dblResult > 2147483647# Then
                eError = ucsErrOverflow
            Else
                lTop = lTop - LNG_SLOT
                g_uMem.Longs(lTop) = dblResult
                lPos = lPos + 1
            End If
        Case ucsOpcAndLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lTop) And g_uMem.Longs(lTop + LNG_SLOT)
            lPos = lPos + 1
        Case ucsOpcOrLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Or g_uMem.Longs(lTop + LNG_SLOT)
            lPos = lPos + 1
        Case ucsOpcEqLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) = g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        Case ucsOpcNeLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) <> g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        Case ucsOpcLtLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) < g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        Case ucsOpcLeLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) <= g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        Case ucsOpcGtLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) > g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        Case ucsOpcGeLong
            lTop = lTop - LNG_SLOT
            g_uMem.Longs(lTop) = (g_uMem.Longs(lTop) >= g_uMem.Longs(lTop + LNG_SLOT))
            lPos = lPos + 1
        '--- Double
        Case ucsOpcAddDbl
            If Abs(g_uMem.Doubles((lTop - LNG_SLOT) \ 2)) < DBL_SAFE_ADD And Abs(g_uMem.Doubles(lTop \ 2)) < DBL_SAFE_ADD Then
                lTop = lTop - LNG_SLOT
                g_uMem.Doubles(lTop \ 2) = g_uMem.Doubles(lTop \ 2) + g_uMem.Doubles((lTop + LNG_SLOT) \ 2)
                lPos = lPos + 1
            Else
                eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
            End If
        Case ucsOpcSubDbl
            If Abs(g_uMem.Doubles((lTop - LNG_SLOT) \ 2)) < DBL_SAFE_ADD And Abs(g_uMem.Doubles(lTop \ 2)) < DBL_SAFE_ADD Then
                lTop = lTop - LNG_SLOT
                g_uMem.Doubles(lTop \ 2) = g_uMem.Doubles(lTop \ 2) - g_uMem.Doubles((lTop + LNG_SLOT) \ 2)
                lPos = lPos + 1
            Else
                eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
            End If
        Case ucsOpcMulDbl
            If Abs(g_uMem.Doubles((lTop - LNG_SLOT) \ 2)) < DBL_SAFE_MUL And Abs(g_uMem.Doubles(lTop \ 2)) < DBL_SAFE_MUL Then
                lTop = lTop - LNG_SLOT
                g_uMem.Doubles(lTop \ 2) = g_uMem.Doubles(lTop \ 2) * g_uMem.Doubles((lTop + LNG_SLOT) \ 2)
                lPos = lPos + 1
            Else
                eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
            End If
        Case ucsOpcDivDbl
            If Abs(g_uMem.Doubles((lTop - LNG_SLOT) \ 2)) < DBL_SAFE_MUL And Abs(g_uMem.Doubles(lTop \ 2)) > DBL_SAFE_DIV Then
                lTop = lTop - LNG_SLOT
                g_uMem.Doubles(lTop \ 2) = g_uMem.Doubles(lTop \ 2) / g_uMem.Doubles((lTop + LNG_SLOT) \ 2)
                lPos = lPos + 1
            Else
                eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
            End If
        Case ucsOpcNegDbl
            g_uMem.Doubles(lTop \ 2) = -g_uMem.Doubles(lTop \ 2)
            lPos = lPos + 1
        Case ucsOpcConvDbl
            If lOperand = ucsTypLong Then
                g_uMem.Doubles(lTop \ 2) = g_uMem.Longs(lTop)
                lPos = lPos + 2
            Else
                eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
            End If
        Case ucsOpcCallMethod, ucsOpcCallVirtual, ucsOpcNewObject, ucsOpcEnsureObject, ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore, ucsOpcValueVar, ucsOpcCallNative, ucsOpcStoreSink, ucsOpcStoreSinkElement, ucsOpcNextEvent
            m_lPos = lPos
            eError = pvExecuteCall(eOpcode, CLng(lOperand), lPos, lBase, lTop)
        Case Else
            eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
        End Select
    Loop
    m_lPos = lPos
    m_lBase = lBase
    m_lTop = lTop
    m_eError = eError
    If eError <> ucsErrNone Then
        eStop = ucsStpError
    End If
    pvRun = eStop
End Function

'--- the less frequent instructions, decoded by family and type
Private Function pvExecuteOther(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As LongPtr, ByVal lBase As LongPtr, lTop As LongPtr, lPos As Long) As UcsErrorEnum
    Dim eFamily         As UcsOpcodeEnum
    Dim eType           As UcsDataTypeEnum
    Dim eError          As UcsErrorEnum
    Dim lpAddress       As LongPtr

    m_lPos = lPos
    eFamily = eOpcode And LNG_OPCODE_FAMILY
    eType = eOpcode And LNG_OPCODE_TYPE
    If eType = ucsTypVar And eFamily >= (ucsOpcAddVar And LNG_OPCODE_FAMILY) And eFamily <= (ucsOpcGeVar And LNG_OPCODE_FAMILY) Then
        eError = CalculateVariants(eFamily, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 1
        End If
        pvExecuteOther = eError
        Exit Function
    End If
    Select Case eFamily
    Case ucsOpcOnError And LNG_OPCODE_FAMILY
        eError = pvExecuteHandling(eOpcode, CLng(lOperand), lPos)
    Case ucsOpcFieldRef And LNG_OPCODE_FAMILY, ucsOpcReDim And LNG_OPCODE_FAMILY
        eError = pvExecuteMemory(eOpcode, CLng(lOperand), lBase, lTop, lPos)
    Case ucsOpcPushSpecial And LNG_OPCODE_FAMILY, ucsOpcConcatVar And LNG_OPCODE_FAMILY, ucsOpcCompareTyped And LNG_OPCODE_FAMILY
        eError = pvExecuteSpecial(eOpcode, CLng(lOperand), lBase, lTop, lPos)
    Case ucsOpcPushLong And LNG_OPCODE_FAMILY
        lTop = lTop + LNG_SLOT
        g_uMem.Longs(lTop) = CLng(lOperand)
        g_uMem.Longs(lTop + 1) = lOperand < 0
        lPos = lPos + 2
    Case ucsOpcPopLong And LNG_OPCODE_FAMILY
        ReleaseValue eType, lTop
        lTop = lTop - LNG_SLOT
        lPos = lPos + 1
    Case ucsOpcLoadLocalVar And LNG_OPCODE_FAMILY
        lTop = lTop + LNG_SLOT
        LoadValue eType, (lBase + lOperand) * 4, lTop
        lPos = lPos + 2
    Case ucsOpcStoreLocalVar And LNG_OPCODE_FAMILY
        eError = StoreValue(eType, (lBase + lOperand) * 4, lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        End If
    Case ucsOpcLoadGlobalVar And LNG_OPCODE_FAMILY
        lTop = lTop + LNG_SLOT
        LoadValue eType, lOperand * 4, lTop
        lPos = lPos + 2
    Case ucsOpcStoreGlobalVar And LNG_OPCODE_FAMILY
        eError = StoreValue(eType, lOperand * 4, lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        End If
    Case ucsOpcLoadRefLong And LNG_OPCODE_FAMILY
        lTop = lTop + LNG_SLOT
        LoadValue eType, g_uMem.Pointers(lBase + lOperand), lTop
        lPos = lPos + 2
    Case ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
        eError = StoreValue(eType, g_uMem.Pointers(lBase + lOperand), lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        End If
    Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY
        lpAddress = g_uMem.Pointers(lTop)
        LoadValue eType, lpAddress, lTop
        lPos = lPos + 1
    Case ucsOpcStoreIndLong And LNG_OPCODE_FAMILY
        eError = StoreValue(eType, g_uMem.Pointers(lTop), lTop - LNG_SLOT)
        If eError = ucsErrNone Then
            lTop = lTop - 2 * LNG_SLOT
            lPos = lPos + 1
        End If
    Case ucsOpcConvLong And LNG_OPCODE_FAMILY
        eError = ConvertOperand(CLng(lOperand), eType, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcNegLong And LNG_OPCODE_FAMILY
        eError = NegateSlot(eType, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 1
        End If
    Case ucsOpcNotLong And LNG_OPCODE_FAMILY
        g_uMem.Longs(lTop) = Not g_uMem.Longs(lTop)
        g_uMem.Longs(lTop + 1) = Not g_uMem.Longs(lTop + 1)
        lPos = lPos + 1
    Case ucsOpcAndLong And LNG_OPCODE_FAMILY
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) And g_uMem.Longs(lTop + LNG_SLOT)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 1) And g_uMem.Longs(lTop + LNG_SLOT + 1)
        lPos = lPos + 1
    Case ucsOpcOrLong And LNG_OPCODE_FAMILY
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Or g_uMem.Longs(lTop + LNG_SLOT)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 1) Or g_uMem.Longs(lTop + LNG_SLOT + 1)
        lPos = lPos + 1
    Case ucsOpcXorLong And LNG_OPCODE_FAMILY
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Xor g_uMem.Longs(lTop + LNG_SLOT)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 1) Xor g_uMem.Longs(lTop + LNG_SLOT + 1)
        lPos = lPos + 1
    Case ucsOpcEqvLong And LNG_OPCODE_FAMILY
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Eqv g_uMem.Longs(lTop + LNG_SLOT)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 1) Eqv g_uMem.Longs(lTop + LNG_SLOT + 1)
        lPos = lPos + 1
    Case ucsOpcImpLong And LNG_OPCODE_FAMILY
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Imp g_uMem.Longs(lTop + LNG_SLOT)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lTop + 1) Imp g_uMem.Longs(lTop + LNG_SLOT + 1)
        lPos = lPos + 1
    Case ucsOpcEqLong And LNG_OPCODE_FAMILY, ucsOpcNeLong And LNG_OPCODE_FAMILY, ucsOpcLtLong And LNG_OPCODE_FAMILY, ucsOpcLeLong And LNG_OPCODE_FAMILY, ucsOpcGtLong And LNG_OPCODE_FAMILY, ucsOpcGeLong And LNG_OPCODE_FAMILY
        pvCompare eFamily, eType, lTop
        lPos = lPos + 1
    Case Else
        eError = CalculateSlots(eFamily, eType, lTop - LNG_SLOT, lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
            lPos = lPos + 1
        End If
    End Select
    If g_lPending > g_lPendingFloor And eError = ucsErrNone Then
        eError = ucsErrPending
    End If
    pvExecuteOther = eError
End Function

'--- addresses, UDTs and arrays
Private Function pvExecuteMemory(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lBase As LongPtr, lTop As LongPtr, lPos As Long) As UcsErrorEnum
    Dim eError          As UcsErrorEnum
    Dim sText           As String
    Dim lpValue         As LongPtr
    Dim lDims           As Long
    Dim bFound          As Boolean

    lpValue = g_uMem.Pointers(lTop)
    Select Case eOpcode
    Case ucsOpcObjectFieldRef
        If lpValue = 0 Then
            eError = ucsErrObjectNotSet
        Else
            g_uMem.Pointers(lTop) = lpValue + lOperand
        End If
    Case ucsOpcObjectNewFieldRef
        If lpValue = 0 Then
            eError = ucsErrObjectNotSet
        Else
            g_uMem.Pointers(lTop) = GetFieldAddress(lpValue, lOperand \ LNG_TYPE_FACTOR, lOperand Mod LNG_TYPE_FACTOR)
        End If
    Case ucsOpcMeNewFieldRef
        lTop = lTop + LNG_SLOT
        g_uMem.Pointers(lTop) = GetFieldAddress(g_uMem.Pointers(lBase), lOperand \ LNG_TYPE_FACTOR, lOperand Mod LNG_TYPE_FACTOR)
    Case ucsOpcFixedRef
        lDims = g_aTypes(lOperand).DimCount
        eError = GetFixedAddress(lOperand, g_uMem.Pointers(lTop - lDims * LNG_SLOT), lTop - (lDims - 1) * LNG_SLOT, lpValue)
        If eError = ucsErrNone Then
            lTop = lTop - lDims * LNG_SLOT
            g_uMem.Pointers(lTop) = lpValue
        End If
    Case ucsOpcCheckRef
        If lpValue = 0 Then
            eError = ucsErrObjectNotSet
        Else
            lPos = lPos - 1
        End If
    Case ucsOpcCopyRecord
        CopyItem lOperand, g_uMem.Pointers(lTop - LNG_SLOT), lpValue
        lTop = lTop - 2 * LNG_SLOT
    Case ucsOpcLoadFixed
        sText = GetFixedString(lOperand, lpValue)
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = sText
    Case ucsOpcStoreFixed
        SetFixedString lOperand, lpValue, g_uMem.Strings(lTop - LNG_SLOT)
        g_uMem.Strings(lTop - LNG_SLOT) = vbNullString
        lTop = lTop - 2 * LNG_SLOT
    Case ucsOpcClearLocal
        ReleaseValue m_aLoaded(m_aFrames(m_lFrame).Procedure).Locals(lOperand \ LNG_SLOT).DataType, lBase + lOperand
    Case ucsOpcStoreRecord
        ReleaseValue m_aLoaded(m_aFrames(m_lFrame).Procedure).Locals(lOperand \ LNG_SLOT).DataType, lBase + lOperand
        g_uMem.Pointers(lBase + lOperand) = lpValue
        lTop = lTop - LNG_SLOT
    Case ucsOpcReDim, ucsOpcReDimPreserve
        eError = RedimArray(lOperand, eOpcode = ucsOpcReDimPreserve, lTop)
    Case ucsOpcErase
        eError = EraseArray(lOperand, lpValue)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
        End If
    Case ucsOpcArrayLock
        g_uMem.Pointers(lTop) = LockArray(lpValue)
    Case ucsOpcFileGet, ucsOpcFilePut
        If eOpcode = ucsOpcFileGet Then
            eError = GetValue(g_uMem.Longs(lTop - 2 * LNG_SLOT), g_uMem.Longs(lTop - LNG_SLOT), lOperand, lpValue)
        Else
            eError = PutValue(g_uMem.Longs(lTop - 2 * LNG_SLOT), g_uMem.Longs(lTop - LNG_SLOT), lOperand, lpValue)
        End If
        If eError = ucsErrNone Then
            lTop = lTop - 3 * LNG_SLOT
        End If
    Case ucsOpcMakeArray
        lpValue = CreateVariantArray(lOperand, lTop)
        lTop = lTop - (lOperand - 1) * LNG_SLOT
        g_uMem.Pointers(lTop) = lpValue
    Case ucsOpcArrayView
        g_uMem.Pointers(lTop) = CreateArrayView(lOperand, lpValue)
    Case ucsOpcEachStart
        eError = StartEach(lBase + lOperand, lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
        End If
    Case ucsOpcEachNext
        eError = TakeNextItem(lBase + lOperand, bFound)
        If eError = ucsErrNone Then
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = bFound
        End If
    Case Else
        Debug.Assert False
        eError = ucsErrInvalidCall
    End Select
    If eError = ucsErrNone Then
        lPos = lPos + 2
    End If
    pvExecuteMemory = eError
End Function

'--- objects and members that are found by name
Private Function pvExecuteSpecial(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lBase As LongPtr, lTop As LongPtr, lPos As Long) As UcsErrorEnum
    Dim eError          As UcsErrorEnum
    Dim lpObject        As LongPtr
    Dim bResult         As Boolean
    Dim sText           As String
    Dim lpValue         As LongPtr

    lpObject = g_uMem.Pointers(lTop)
    Select Case eOpcode
    Case ucsOpcPushNothing
        lTop = lTop + LNG_SLOT
        g_uMem.Pointers(lTop) = 0
        lPos = lPos + 1
    Case ucsOpcMoveDown
        MoveVariant lTop - lOperand * LNG_SLOT, lTop
        lTop = lTop - LNG_SLOT
        lPos = lPos + 2
    Case ucsOpcPushSpecial
        lTop = lTop + LNG_SLOT
        PushSpecialVariant lOperand, lTop
        lPos = lPos + 2
    Case ucsOpcRefToVar
        ReferVariant lOperand, lTop
        lPos = lPos + 2
    Case ucsOpcCastObject
        If lpObject <> 0 Then
            eError = CastObject(lOperand, lTop)
        End If
        lPos = lPos + IIf(eError = ucsErrNone, 2, 0)
    Case ucsOpcCastArray
        If lpObject <> 0 Then
            If GetElementType(lpObject) <> GetSlotType(g_aTypes, g_aTypes(lOperand).ElementType) Then
                eError = ucsErrTypeMismatch
            End If
        End If
        lPos = lPos + IIf(eError = ucsErrNone, 2, 0)
    Case ucsOpcIsSame
        bResult = IsSameObject(g_uMem.Pointers(lTop), g_uMem.Pointers(lTop - LNG_SLOT))
        ReleaseValue ucsTypObj, lTop
        lTop = lTop - LNG_SLOT
        ReleaseValue ucsTypObj, lTop
        g_uMem.Longs(lTop) = bResult
        lPos = lPos + 1
    Case ucsOpcTypeOf
        If lpObject = 0 Then
            eError = ucsErrObjectNotSet
        Else
            bResult = IsKindOf(lpObject, lOperand)
            ReleaseValue ucsTypObj, lTop
            g_uMem.Longs(lTop) = bResult
            lPos = lPos + 2
        End If
    Case ucsOpcProcAddress
        lTop = lTop + LNG_SLOT
        g_uMem.Pointers(lTop) = pvGetCallback(lOperand, 0)
        lPos = lPos + 2
    Case ucsOpcMethodAddress
        eError = pvBindMethod(lOperand, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcErrorValue
        ConvertErrorVariant lTop, lOperand <> 0
        lPos = lPos + 2
    Case ucsOpcRecordToAnsi
        sText = String$(GetAnsiSize(lOperand) \ 2 + 1, 0)
        CopyAnsiRecord lOperand, g_uMem.Pointers(lTop), StrPtr(sText), True
        g_uMem.Pointers(lTop) = 0
        g_uMem.Strings(lTop) = sText
        lPos = lPos + 2
    Case ucsOpcAnsiToRecord
        CopyAnsiRecord lOperand, g_uMem.Pointers(lTop - LNG_SLOT), g_uMem.Pointers(lTop), False
        g_uMem.Strings(lTop - LNG_SLOT) = vbNullString
        lTop = lTop - 2 * LNG_SLOT
        lPos = lPos + 2
    Case ucsOpcVarAddress
        lTop = lTop + LNG_SLOT
        g_uMem.Pointers(lTop) = GetVariantTarget((lBase + lOperand) * 4)
        lPos = lPos + 2
    Case ucsOpcConcatVar
        eError = CalculateVariants(eOpcode, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 1
        End If
    Case ucsOpcLike, ucsOpcLikeText, ucsOpcCompareText
        eError = CompareTexts(eOpcode, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 1
        End If
    Case ucsOpcCompareTyped
        eError = CompareVariants(lOperand, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcRecordToVar
        eError = MakeRecordVariant(lOperand, lTop)
        lPos = lPos + 2
    Case ucsOpcVarRecord
        eError = FindRecord(lOperand, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcTypeOfVar
        lpValue = GetVariantObject(lTop)
        bResult = False
        If lpValue <> 0 Then
            bResult = IsKindOf(lpValue, lOperand)
        ElseIf IsVariantObject(lTop) Then
            eError = ucsErrObjectNotSet
        End If
        If eError = ucsErrNone Then
            ReleaseVariant lTop
            g_uMem.Longs(lTop) = bResult
            lPos = lPos + 2
        End If
    Case Else
        '--- these need the registers of the VM
        pvExecuteSpecial = ucsErrInvalidCall
        Debug.Assert False
        Exit Function
    End Select
    pvExecuteSpecial = eError
End Function

Private Function pvIsForeignCall(ByVal lProcedure As Long, ByVal lTop As LongPtr) As Boolean
    If m_aLoaded(lProcedure).Foreign <> 0 Then
        pvIsForeignCall = pvIsForeign(lTop - (m_aLoaded(lProcedure).ParamCount - 1) * LNG_SLOT)
    End If
End Function

'--- the object in the slot is not one of the program. A view becomes its object
Private Function pvIsForeign(ByVal lSlot As LongPtr) As Boolean
    If Not IsOwnObject(g_uMem.Pointers(lSlot)) Then
        g_uMem.Pointers(lSlot) = GetViewObject(g_uMem.Pointers(lSlot))
        pvIsForeign = Not IsOwnObject(g_uMem.Pointers(lSlot))
    End If
End Function

'--- instructions that can continue in another procedure
Private Function pvExecuteCall(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lpObject        As LongPtr
    Dim lProcedure      As Long

    Select Case eOpcode
    Case ucsOpcCallMethod
        If g_uMem.Pointers(lTop - (m_aLoaded(lOperand).ParamCount - 1) * LNG_SLOT) = 0 Then
            pvExecuteCall = ucsErrObjectNotSet
        Else
            If m_aLoaded(lOperand).Foreign <> 0 Then
                If pvIsForeign(lTop - (m_aLoaded(lOperand).ParamCount - 1) * LNG_SLOT) Then
                    lOperand = m_aLoaded(lOperand).Foreign
                End If
            End If
            pvExecuteCall = pvEnterProcedure(lOperand, lPos + 2, lPos, lBase, lTop)
        End If
    Case ucsOpcCallVirtual
        lpObject = g_uMem.Pointers(lTop - (m_aLoaded(lOperand).ParamCount - 1) * LNG_SLOT)
        If lpObject = 0 Then
            pvExecuteCall = ucsErrObjectNotSet
        ElseIf pvIsForeignCall(lOperand, lTop) Then
            pvExecuteCall = pvEnterProcedure(m_aLoaded(lOperand).Foreign, lPos + 2, lPos, lBase, lTop)
        Else
            lpObject = g_uMem.Pointers(lTop - (m_aLoaded(lOperand).ParamCount - 1) * LNG_SLOT)
            lOperand = FindVirtual(GetObjectType(lpObject), lOperand)
            If lOperand = 0 Then
                pvExecuteCall = ucsErrNoMember
            Else
                pvExecuteCall = pvEnterProcedure(lOperand, lPos + 2, lPos, lBase, lTop)
            End If
        End If
    Case ucsOpcNewObject
        pvExecuteCall = pvCreateObject(lOperand, lpObject, lProcedure)
        If pvExecuteCall = ucsErrNone Then
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = lpObject
            lPos = lPos + 2
        End If
    Case ucsOpcEnsureObject
        If g_uMem.Pointers(g_uMem.Pointers(lTop) \ 4) = 0 Then
            pvExecuteCall = pvCreateObject(lOperand, lpObject, lProcedure)
            If pvExecuteCall = ucsErrNone Then
                g_uMem.Pointers(g_uMem.Pointers(lTop) \ 4) = lpObject
                lPos = lPos + 2
            End If
        Else
            lPos = lPos + 2
        End If
    Case ucsOpcValueVar
        If IsVariantObject(lTop) Then
            pvExecuteCall = TakeDefaultValue(lTop)
        End If
        If pvExecuteCall = ucsErrNone Then
            lPos = lPos + 1
        End If
    Case ucsOpcStoreSink
        pvExecuteCall = StoreSink(lOperand, lTop)
        If pvExecuteCall = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcStoreSinkElement
        pvExecuteCall = StoreSinkElement(lOperand, lTop)
        If pvExecuteCall = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcNextEvent
        pvExecuteCall = pvCallEvent(m_aFrames(m_lFrame).Procedure, lPos, lBase, lTop)
    Case ucsOpcCallNative
        pvExecuteCall = pvCallNative(m_aFrames(m_lFrame).Procedure, lOperand, lBase)
        If pvExecuteCall = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case Else
        pvExecuteCall = pvCallLate(eOpcode, lOperand, lPos, lBase, lTop)
    End Select
    If lProcedure <> 0 Then
        pvExecuteCall = pvInjectCall(lProcedure, lpObject, lPos, lBase, lTop)
    End If
    If g_lPending > g_lPendingFloor And pvExecuteCall = ucsErrNone Then
        pvExecuteCall = ucsErrPending
    End If
End Function

'--- the Variants that the arguments of a call by name were made from. lBase is the first argument
Private Sub pvReleaseExtra(ByVal lExtra As Long, ByVal eResultType As UcsDataTypeEnum, ByVal lBase As LongPtr, lTop As LongPtr)
    Dim lSlot           As LongPtr

    For lSlot = lBase - lExtra * LNG_SLOT To lBase - LNG_SLOT Step LNG_SLOT
        ReleaseVariant lSlot
    Next
    If eResultType <> ucsTypNone Then
        MoveVariant lBase - lExtra * LNG_SLOT, lTop
    End If
    lTop = lTop - lExtra * LNG_SLOT
End Sub

'--- the current procedure is the event. Its parameters are copied for the next procedure that handles it
Private Function pvCallEvent(ByVal lEvent As Long, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lState          As LongPtr
    Dim lSerial         As Long
    Dim lProcedure      As Long
    Dim lpOwner         As LongPtr
    Dim bElement        As Boolean
    Dim lIndex          As Long
    Dim lShift          As Long
    Dim lIdx            As Long
    Dim lOldTop         As LongPtr

#If STUB = 0 Then
    If m_aLoaded(lEvent).NewIndex <> 0 Then
        '--- the event was edited, its new version goes on from the same connection
        pvMigrateFrame lPos, lBase, lTop
        Exit Function
    End If
#End If
    lState = lBase + m_aLoaded(lEvent).ParamCount * LNG_SLOT
    If g_uMem.Longs(lState + LNG_SLOT) = 0 Then
        g_uMem.Longs(lState + LNG_SLOT) = GetLastSerial()
    End If
    lSerial = g_uMem.Longs(lState)
    If Not FindEventHandler(g_uMem.Pointers(lBase), lEvent, g_uMem.Longs(lState + LNG_SLOT), lSerial, lProcedure, lpOwner, bElement, lIndex) Then
        lPos = lPos + 1
        Exit Function
    End If
    g_uMem.Longs(lState) = lSerial
    '--- a handler for the elements of an array has their index as its first parameter
    g_uMem.Longs(lState + 2 * LNG_SLOT) = lIndex
    lShift = Abs(lpOwner <> 0) + Abs(bElement)
    If m_aLoaded(lProcedure).ParamCount - lShift <> m_aLoaded(lEvent).ParamCount - 1 Then
        pvCallEvent = ucsErrWrongArguments
        Exit Function
    End If
    lOldTop = lTop
    If lpOwner <> 0 Then
        lTop = lTop + LNG_SLOT
        g_uMem.Pointers(lTop) = lpOwner
        AddReference lpOwner
    End If
    If bElement Then
        lTop = lTop + LNG_SLOT
        g_uMem.Longs(lTop) = lIndex
        If m_aLoaded(lProcedure).Locals(lShift - 1).IsByRef Then
            g_uMem.Pointers(lTop) = (lState + 2 * LNG_SLOT) * 4
        End If
    End If
    For lIdx = 1 To m_aLoaded(lEvent).ParamCount - 1
        lTop = lTop + LNG_SLOT
        If m_aLoaded(lEvent).Locals(lIdx).IsByRef Then
            g_uMem.Pointers(lTop) = g_uMem.Pointers(lBase + lIdx * LNG_SLOT)
        Else
            LoadValue m_aLoaded(lEvent).Locals(lIdx).DataType, (lBase + lIdx * LNG_SLOT) * 4, lTop
        End If
    Next
    pvCallEvent = pvEnterProcedure(lProcedure, lPos, lPos, lBase, lTop)
    If pvCallEvent = ucsErrNone Then
        m_aFrames(m_lFrame).CallPosition = m_aFrames(m_lFrame).ReturnPosition
    Else
        For lIdx = m_aLoaded(lProcedure).ParamCount - 1 To 0 Step -1
            If Not m_aLoaded(lProcedure).Locals(lIdx).IsByRef Then
                ReleaseValue m_aLoaded(lProcedure).Locals(lIdx).DataType, lTop
            End If
            lTop = lTop - LNG_SLOT
        Next
        lTop = lOldTop
    End If
End Function

'--- the parameters of the current procedure are the arguments
Private Function pvCallNative(ByVal lProcedure As Long, ByVal lCall As Long, ByVal lBase As LongPtr) As UcsErrorEnum
    Dim aTypes()        As Long
    Dim lIdx            As Long
    Dim lResult         As LongPtr

    ReDim aTypes(0 To m_aLoaded(lProcedure).ParamCount) As Long
    For lIdx = 0 To m_aLoaded(lProcedure).ParamCount - 1
        aTypes(lIdx) = m_aLoaded(lProcedure).Locals(lIdx).DataType
    Next
    lResult = lBase + m_aLoaded(lProcedure).ResultSlot * LNG_SLOT
    pvCallNative = CallNative(lCall, lBase, aTypes, lResult)
End Function

'--- callbacks

Private Function pvGetAddress(ByVal lpAddress As LongPtr) As LongPtr
    pvGetAddress = lpAddress
End Function

'--- puts the address of a method in the place of the object
Private Function pvBindMethod(ByVal lProcedure As Long, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpObject        As LongPtr
    Dim lpAddress       As LongPtr

    lpObject = GetViewObject(g_uMem.Pointers(lTop))
    If lpObject = 0 Then
        pvBindMethod = ucsErrObjectNotSet
        Exit Function
    ElseIf IsOwnObject(lpObject) Then
        lProcedure = FindVirtual(GetObjectType(lpObject), lProcedure)
    Else
        lProcedure = 0
    End If
    If lProcedure = 0 Then
        pvBindMethod = ucsErrNoMember
        Exit Function
    End If
    lpAddress = pvGetCallback(lProcedure, lpObject)
    If lpAddress = 0 Then
        SetError ucsErrOutOfMemory, g_uErr.Line
        g_uErr.Description = STR_ERR_ADDRESSES
        g_uErr.IsRaised = True
        pvBindMethod = ucsErrOutOfMemory
        Exit Function
    End If
    ReleaseValue ucsTypObj, lTop
    g_uMem.Pointers(lTop) = lpAddress
End Function

'--- lpObject is 0 for a procedure of a module. The first parameter of a method is its object
Private Function pvGetCallback(ByVal lProcedure As Long, ByVal lpObject As LongPtr) As LongPtr
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim bReal           As Boolean

    With m_aLoaded(lProcedure)
        If Not .IsCDecl Then
            For lIdx = Abs(lpObject <> 0) To .ParamCount - 1
                lSize = lSize + GetArgumentSize(.Locals(lIdx).DataType, .Locals(lIdx).IsByRef)
            Next
        End If
        bReal = (.ResultType = ucsTypSng Or .ResultType = ucsTypDbl Or .ResultType = ucsTypDate)
    End With
    If lpObject <> 0 Then
        pvGetCallback = GetMethodAddress(lpObject, lProcedure, lSize, bReal)
    Else
        pvGetCallback = GetCallbackAddress(lProcedure, lSize, bReal)
    End If
End Function

'--- in the stack of the processor
Public Function GetArgumentSize(ByVal eType As UcsDataTypeEnum, ByVal bByRef As Boolean) As Long
#If Win64 Then
    GetArgumentSize = 8
#Else
    GetArgumentSize = 4
    If Not bByRef Then
        Select Case eType
        Case ucsTypPtr, ucsTypDbl, ucsTypCur, ucsTypDate
            GetArgumentSize = 8
        Case ucsTypVar
            GetArgumentSize = 16
        End Select
    End If
#End If
End Function

#If Win64 Then
'--- the first four arguments come in registers and those that are real numbers in other ones, which the entry has put
'--- in front of the rest. A Variant comes as its address
Public Function GetArgumentPlace(ByVal eType As UcsDataTypeEnum, ByVal bByRef As Boolean, ByVal lpArg As LongPtr, ByVal lIndex As Long) As LongPtr
    GetArgumentPlace = lpArg
    If Not bByRef Then
        Select Case eType
        Case ucsTypSng, ucsTypDbl, ucsTypDate
            If lIndex < LNG_REGISTERS Then
                GetArgumentPlace = lpArg - LNG_REAL_REGISTERS
            End If
        Case ucsTypVar
            GetArgumentPlace = g_uMem.Pointers(lpArg \ 4)
        End Select
    End If
End Function
#End If

'--- a procedure is called by its address. lpResult has 8 bytes, which are 0
Public Function HandleCallback(ByVal lProcedure As Long, ByVal lpArgs As LongPtr, ByVal lpResult As LongPtr) As Long
    Dim lpObject        As LongPtr

    If m_lpStack = 0 Or m_bIsStopped Then
        Exit Function
    End If
    If lProcedure < 0 Then
#If STUB_DLL Then
        If IsOwnObject(g_uMem.Pointers(lpArgs \ 4)) Then
            If FindSharedClass(g_uPackage, GetObjectType(g_uMem.Pointers(lpArgs \ 4))) <> 0 Then
                HandleSharedMethod -1 - lProcedure, lpArgs, lpResult
                Exit Function
            End If
        End If
#End If
        pvHandleMethod -1 - lProcedure, lpArgs, lpResult
        Exit Function
    End If
    If lProcedure >= LNG_FIRST_BINDING Then
        lProcedure = GetBoundMethod(lProcedure, lpObject)
        If lpObject = 0 Then
            Exit Function
        ElseIf Not HasReferences(lpObject) Then
            Exit Function
        End If
    End If
    If m_bFailed Then
        g_uMem.Pointers(lpResult \ 4) = pvIgnoreMessage(m_aLoaded(lProcedure).ParamCount - Abs(lpObject <> 0), lpArgs \ 4)
        Exit Function
    End If
    pvCallFromOutside lProcedure, lpObject, 0, lpArgs, False, lpResult
End Function

'--- no code of the program runs after that
Public Sub StopCallbacks()
    m_bIsStopped = True
End Sub

'--- while the program shows the error that ends it, no code of it runs any more. Its windows still draw themselves
Private Function pvIgnoreMessage(ByVal lCount As Long, ByVal lArgs As LongPtr) As LongPtr
    Dim lStep           As Long

    If lCount = LNG_WINDOW_ARGUMENTS Then
        lStep = LenB(lArgs) \ 4
        If IsWindow(g_uMem.Pointers(lArgs)) <> 0 Then
            pvIgnoreMessage = DefWindowProc(g_uMem.Pointers(lArgs), g_uMem.Longs(lArgs + lStep), g_uMem.Pointers(lArgs + 2 * lStep), g_uMem.Pointers(lArgs + 3 * lStep))
        End If
    End If
End Function

'--- a method of an interface from a type library that a class of the program implements
Private Sub pvHandleMethod(ByVal lSlot As Long, ByVal lpArgs As LongPtr, ByVal lpResult As LongPtr)
    Dim lpObject        As LongPtr
    Dim eInterface      As UcsDataTypeEnum
    Dim bStatus         As Boolean
    Dim bReal           As Boolean
    Dim lArgSize        As Long
    Dim lMethod         As Long
    Dim eError          As UcsErrorEnum

    lpObject = g_uMem.Pointers(lpArgs \ 4)
    eInterface = ucsTypNone
    If Not IsOwnObject(lpObject) Then
        ReadView lpObject, eInterface
    End If
    If lSlot >= LNG_DEFAULT_METHODS And (eInterface = ucsTypNone Or GetTypeKind(g_aTypes, eInterface) = ucsKndClass) Then
        pvHandleSlot lpObject, IIf(eInterface = ucsTypNone, GetObjectType(lpObject), eInterface), lSlot, lpArgs, lpResult
        Exit Sub
    ElseIf eInterface = ucsTypNone Then
        g_uMem.Longs(lpResult \ 4) = E_NOTIMPL
        SetMethodSize lSlot, GetDefaultMethodSize(lpObject, lSlot), False
        Exit Sub
    End If
    bStatus = g_aTypes(eInterface).Methods(lSlot + 1).HasStatus
    lArgSize = g_aTypes(eInterface).Methods(lSlot + 1).ArgSize
    lMethod = GetLinkedMethod(GetObjectType(lpObject), eInterface, lSlot + 1)
    If lMethod = 0 Then
        g_uMem.Longs(lpResult \ 4) = E_NOTIMPL
    Else
        lMethod = g_aTypes(GetObjectType(lpObject)).Methods(lMethod).Procedure
        eError = pvCallFromOutside(lMethod, lpObject, 1, lpArgs + LenB(lpArgs), bStatus, lpResult)
        If eError <> ucsErrNone Then
            g_uMem.Longs(lpResult \ 4) = LeaveErrorInfo(eError)
        End If
        If Not bStatus Then
            bReal = (m_aLoaded(lMethod).ResultType = ucsTypSng Or m_aLoaded(lMethod).ResultType = ucsTypDbl Or m_aLoaded(lMethod).ResultType = ucsTypDate)
        End If
    End If
    SetMethodSize lSlot, lArgSize, bReal
End Sub

'--- a method in the table of a class, which machine code calls as VB6 does it. For a view eClass is the one that the class of
'--- the object implements
Private Sub pvHandleSlot(ByVal lpObject As LongPtr, ByVal eClass As UcsDataTypeEnum, ByVal lSlot As Long, ByVal lpArgs As LongPtr, ByVal lpResult As LongPtr)
    Dim lItem           As Long
    Dim lField          As Long
    Dim eKind           As UcsMemberEnum
    Dim lProcedure      As Long
    Dim lArgSize        As Long
    Dim lIdx            As Long
    Dim eError          As UcsErrorEnum

    lItem = g_aTypes(eClass).Slots(lSlot - LNG_DEFAULT_METHODS)
    If lItem = 0 Then
        '--- an edit has removed the method, the size of its arguments is that of the last call
        g_uMem.Longs(lpResult \ 4) = LeaveErrorInfo(ucsErrNoMember)
        Exit Sub
    End If
    lArgSize = LenB(lpArgs)
    If lItem > 0 Then
        lProcedure = g_aTypes(eClass).Methods(lItem).Procedure
        If GetObjectType(lpObject) <> eClass Then
            lProcedure = FindVirtual(GetObjectType(lpObject), lProcedure)
        End If
    Else
        ReadFieldSlot lItem, lField, eKind
        If GetObjectType(lpObject) <> eClass Then
            lItem = FindImplementation(GetObjectType(lpObject), g_aTypes(eClass).Name & ".", g_aTypes(eClass).Fields(lField).Name, eKind)
            If lItem <> 0 Then
                lProcedure = g_aTypes(GetObjectType(lpObject)).Methods(lItem).Procedure
            End If
        End If
    End If
    eError = ucsErrNoMember
    If lProcedure <> 0 Then
        For lIdx = 1 To m_aLoaded(lProcedure).ParamCount - 1
            lArgSize = lArgSize + GetArgumentSize(m_aLoaded(lProcedure).Locals(lIdx).DataType, m_aLoaded(lProcedure).Locals(lIdx).IsByRef)
        Next
        If m_aLoaded(lProcedure).ResultType <> ucsTypNone Then
            lArgSize = lArgSize + LenB(lpArgs)
        End If
        eError = pvCallFromOutside(lProcedure, lpObject, 1, lpArgs + LenB(lpArgs), True, lpResult)
    ElseIf lField <> 0 Then
        With g_aTypes(eClass).Fields(lField)
            lArgSize = lArgSize + IIf(eKind = ucsMbrGet, LenB(lpArgs), GetArgumentSize(.DataType, False))
            If GetObjectType(lpObject) = eClass Then
                pvHandleField eKind, .DataType, GetFieldAddress(lpObject, eClass, lField), lpArgs + LenB(lpArgs)
                eError = ucsErrNone
            End If
        End With
    End If
    g_uMem.Longs(lpResult \ 4) = 0
    If eError <> ucsErrNone Then
        g_uMem.Longs(lpResult \ 4) = LeaveErrorInfo(eError)
    End If
    SetMethodSize lSlot, lArgSize, False
End Sub

'--- a public variable of a class, whose argument is the new value or the address for the old one
Private Sub pvHandleField(ByVal eKind As UcsMemberEnum, ByVal eType As UcsDataTypeEnum, ByVal lpField As LongPtr, ByVal lpArg As LongPtr)
    Dim lSlot           As LongPtr

    lSlot = m_lTop + LNG_SLOT
    If eKind = ucsMbrGet Then
        LoadValue GetSlotType(g_aTypes, eType), lpField, lSlot
        pvStoreResultAt eType, lSlot, g_uMem.Pointers(lpArg \ 4)
    Else
        pvLoadCallbackArgument eType, False, lpArg, lSlot, lSlot + LNG_SLOT
        ReleaseMemory eType, lpField
        pvStoreResultAt eType, lSlot, lpField
    End If
End Sub

'--- lShift is 1 when the caller has the object as its first argument. With bStatus an error is returned and the address
'--- for the result comes after the arguments, without it an error ends the program
Private Function pvCallFromOutside(ByVal lProcedure As Long, ByVal lpObject As LongPtr, ByVal lShift As Long, ByVal lpArgs As LongPtr, ByVal bStatus As Boolean, ByVal lpResult As LongPtr) As UcsErrorEnum
    Dim uState          As UcsStateType
    Dim lCount          As Long
    Dim lSpare          As LongPtr
    Dim lReserved       As LongPtr
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim bByRef          As Boolean

    pvSaveState uState
    lCount = m_aLoaded(lProcedure).ParamCount
    lSpare = m_lTop + LNG_SLOT
    '--- the methods of an argument can be code of the program too, also those that count its references
    lReserved = lSpare + 2 * (lCount + 1) * LNG_SLOT
    m_lReserved = lReserved
    m_lTop = m_lTop + lCount * LNG_SLOT
    m_lBase = m_lTop
    If lpObject <> 0 Then
        AddReference lpObject
        m_lTop = m_lTop + LNG_SLOT
        g_uMem.Pointers(m_lTop) = lpObject
    End If
    For lIdx = Abs(lpObject <> 0) To lCount - 1
        eType = m_aLoaded(lProcedure).Locals(lIdx).DataType
        bByRef = m_aLoaded(lProcedure).Locals(lIdx).IsByRef
        m_lTop = m_lTop + LNG_SLOT
#If Win64 Then
        pvLoadCallbackArgument eType, bByRef, GetArgumentPlace(eType, bByRef, lpArgs, lIdx - Abs(lpObject <> 0) + lShift), m_lTop, lSpare + lIdx * LNG_SLOT
#Else
        pvLoadCallbackArgument eType, bByRef, lpArgs, m_lTop, lSpare + lIdx * LNG_SLOT
#End If
        lpArgs = lpArgs + GetArgumentSize(eType, bByRef)
    Next
    m_eError = pvEnterProcedure(lProcedure, m_lPos, m_lPos, m_lBase, m_lTop)
    m_lReserved = 0
    If m_eError <> ucsErrNone Then
        For lIdx = 0 To lCount - 1
            If Not m_aLoaded(lProcedure).Locals(lIdx).IsByRef Then
                ReleaseValue m_aLoaded(lProcedure).Locals(lIdx).DataType, m_lTop - (lCount - 1 - lIdx) * LNG_SLOT
            End If
        Next
        If Not bStatus Then
            '--- reported by the statement that has called the DLL
            g_eCallbackError = m_eError
        End If
    Else
        m_eError = pvRunNested(MustHandle:=Not bStatus)
        If Not bStatus Then
            pvStoreCallbackResult m_aLoaded(lProcedure).ResultType, m_lTop, lpResult
        ElseIf m_aLoaded(lProcedure).ResultType <> ucsTypNone And m_eError = ucsErrNone Then
            pvStoreResultAt m_aLoaded(lProcedure).ResultType, m_lTop, g_uMem.Pointers(lpArgs \ 4)
        End If
    End If
    If bStatus And m_eError <> ucsErrNone Then
        pvCallFromOutside = m_eError
        SetError m_eError, g_uErr.Line
    End If
    m_lReserved = lReserved
    lCount = m_aLoaded(lProcedure).ParamCount
    For lIdx = 0 To lCount - 1
        If m_aLoaded(lProcedure).Locals(lIdx).IsByRef Then
            ReleaseValue m_aLoaded(lProcedure).Locals(lIdx).DataType, lSpare + lIdx * LNG_SLOT
        End If
    Next
    pvRestoreState uState
End Function

'--- moves a result to the memory of the caller, which has nothing to release there
Private Sub pvStoreResultAt(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr, ByVal lpTarget As LongPtr)
    If lpTarget = 0 Then
        ReleaseValue eType, lTop
        Exit Sub
    End If
    Select Case GetSlotType(g_aTypes, eType)
    Case ucsTypRec
        Call CopyMemory(lpTarget, g_uMem.Pointers(lTop), g_aTypes(eType).Size)
        FreeMemory g_uMem.Pointers(lTop)
        g_uMem.Pointers(lTop) = 0
    Case ucsTypStr, ucsTypObj, ucsTypArr
        g_uMem.Pointers(lpTarget \ 4) = g_uMem.Pointers(lTop)
    Case ucsTypVar
        g_uMem.Longs(lpTarget \ 4) = 0
        MoveVariant lpTarget \ 4, lTop
    Case Else
        StoreValue eType, lpTarget, lTop
    End Select
End Sub

'--- outside code keeps what it passes. A variable that it leaves out is replaced with an empty one
Private Sub pvLoadCallbackArgument(ByVal eType As UcsDataTypeEnum, ByVal bByRef As Boolean, ByVal lpArg As LongPtr, ByVal lTop As LongPtr, ByVal lSpare As LongPtr)
    g_uMem.Longs(lTop) = 0
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Longs(lSpare) = 0
    g_uMem.Longs(lSpare + 1) = 0
    g_uMem.Pointers(lSpare + LNG_VARIANT_DATA) = 0
    g_uMem.Pointers(lSpare + LNG_VARIANT_HIGH) = 0
    If bByRef Then
        g_uMem.Pointers(lTop) = g_uMem.Pointers(lpArg \ 4)
        If g_uMem.Pointers(lTop) = 0 And GetSlotType(g_aTypes, eType) <> ucsTypRec Then
            g_uMem.Pointers(lTop) = lSpare * 4
        End If
        Exit Sub
    End If
    Select Case GetSlotType(g_aTypes, eType)
    Case ucsTypBool, ucsTypInt
        g_uMem.Longs(lTop) = g_uMem.Ints(lpArg \ 2)
    Case ucsTypByte
        g_uMem.Longs(lTop) = g_uMem.Bytes(lpArg)
    Case ucsTypPtr, ucsTypDbl, ucsTypCur, ucsTypDate
        g_uMem.Longs(lTop) = g_uMem.Longs(lpArg \ 4)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lpArg \ 4 + 1)
    Case ucsTypStr, ucsTypObj, ucsTypVar
        LoadValue GetSlotType(g_aTypes, eType), lpArg, lTop
    Case Else
        g_uMem.Pointers(lTop) = g_uMem.Pointers(lpArg \ 4)
    End Select
End Sub

'--- a number fills the whole register, outside code can expect a LongPtr
Private Sub pvStoreCallbackResult(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr, ByVal lpResult As LongPtr)
#If Win64 = 0 Then
    Dim dblValue        As Double

#End If
    Select Case GetSlotType(g_aTypes, eType)
    Case ucsTypNone
        '--- nothing
    Case ucsTypVar, ucsTypRec, ucsTypArr
        '--- does not fit in the registers
        ReleaseValue eType, lTop
    Case ucsTypBool, ucsTypInt
        g_uMem.Pointers(lpResult \ 4) = g_uMem.Ints(lTop * 2)
    Case ucsTypByte
        g_uMem.Pointers(lpResult \ 4) = g_uMem.Bytes(lTop * 4)
    Case ucsTypLong
        g_uMem.Pointers(lpResult \ 4) = g_uMem.Longs(lTop)
#If Win64 = 0 Then
    Case ucsTypSng
        dblValue = g_uMem.Singles(lTop)
        Call CopyMemory(lpResult, VarPtr(dblValue), 8)
#End If
    Case Else
        g_uMem.Longs(lpResult \ 4) = g_uMem.Longs(lTop)
        g_uMem.Longs(lpResult \ 4 + 1) = g_uMem.Longs(lTop + 1)
    End Select
End Sub

'--- lProcedure is Class_Initialize if there is one
Private Function pvCreateObject(ByVal eType As UcsDataTypeEnum, lpObject As LongPtr, lProcedure As Long) As UcsErrorEnum
    Dim oObject         As Object

    If g_aTypes(eType).Kind = ucsKndClass Then
        lpObject = CreateInstance(eType)
        lProcedure = g_aTypes(eType).Initialize
        If lProcedure <> 0 Then
            m_aLoaded(lProcedure).IsInitialize = True
        End If
    ElseIf g_aTypes(eType).Name = "Collection" Then
        Set oObject = New Collection
        lpObject = ObjPtr(oObject)
        AddReference lpObject
    ElseIf LenB(g_aTypes(eType).ClassId) = 0 Then
        pvCreateObject = ucsErrCannotCreate
    ElseIf CreateExternal(eType, lpObject) <> 0 Then
        pvCreateObject = ucsErrCannotCreate
    End If
End Function

'--- the object or the array is under the arguments, see UcsLateCallType
Private Function pvCallLate(ByVal eOpcode As UcsOpcodeEnum, ByVal lCall As Long, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lFirst          As LongPtr
    Dim lpObject        As LongPtr
    Dim lpVariable      As LongPtr
    Dim eError          As UcsErrorEnum
    Dim eType           As UcsDataTypeEnum

    lFirst = lTop - g_aLateCalls(lCall).ArgCount * LNG_SLOT
    lpObject = GetVariantObject(lFirst)
    If lpObject = 0 Then
        If LenB(g_aLateCalls(lCall).Name) = 0 And GetVariantArray(GetVariantTarget(lFirst * 4) \ 4, lpVariable) Then
            eError = pvUseElement(eOpcode, lpVariable, lFirst, lTop)
        ElseIf GetRecord(GetVariantTarget(lFirst * 4) \ 4, eType, lpVariable) Then
            eError = pvUseRecord(eOpcode, lCall, eType, lpVariable, lFirst, lTop)
        ElseIf IsVariantObject(lFirst) Then
            eError = ucsErrObjectNotSet
        ElseIf LenB(g_aLateCalls(lCall).Name) = 0 Then
            eError = ucsErrTypeMismatch
        Else
            eError = ucsErrObjectRequired
        End If
    ElseIf pvUseLibraryObject(lCall, lpObject, lFirst) Then
        eError = InvokeObject(lCall, lFirst)
    ElseIf IsOwnObject(lpObject) Or IsView(lpObject) Then
        pvCallLate = pvCallMember(eOpcode, lCall, lpObject, lFirst, lPos, lBase, lTop)
        Exit Function
    Else
        eError = InvokeObject(lCall, lFirst)
    End If
    If eError = ucsErrNone Then
        Do While lTop > lFirst
            ReleaseVariant lTop
            lTop = lTop - LNG_SLOT
        Loop
        If eOpcode = ucsOpcLateStore Then
            ReleaseVariant lTop
            lTop = lTop - LNG_SLOT
        End If
        lPos = lPos + 2
    End If
    pvCallLate = eError
End Function

'--- the member is of an object from a type library that the class adds to its own. That one takes its place on the stack
Private Function pvUseLibraryObject(ByVal lCall As Long, ByVal lpObject As LongPtr, ByVal lFirst As LongPtr) As Boolean
    Dim lKinds          As Long
    Dim lpOwner         As LongPtr

    If GetLibraryObject(lpObject) <> 0 Then
        lKinds = g_aLateCalls(lCall).Kind
        If lKinds = ucsMbrMethod Then
            lKinds = ucsMbrMethod Or ucsMbrGet
        End If
        lpOwner = FindOwner(lpObject, g_aLateCalls(lCall).Name, lKinds)
        If Not IsOwnObject(lpOwner) Then
            AddReference lpOwner
            ReleaseVariant lFirst
            g_uMem.Longs(lFirst) = 0
            g_uMem.Pointers(lFirst) = lpOwner
            ConvertToVariant ucsTypObj, lFirst
            pvUseLibraryObject = True
        End If
    End If
End Function

'--- an element of an array in a Variant. The value to store comes after the indexes
Private Function pvUseElement(ByVal eOpcode As UcsOpcodeEnum, ByVal lpVariable As LongPtr, ByVal lFirst As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lLast           As LongPtr
    Dim lSlot           As LongPtr
    Dim eError          As UcsErrorEnum
    Dim lpElement       As LongPtr
    Dim eElement        As UcsDataTypeEnum

    lLast = lTop
    If eOpcode = ucsOpcLateStore Then
        lLast = lTop - LNG_SLOT
    End If
    '--- the indexes stay Variants for the stack, their values are moved to the front
    For lSlot = lFirst + LNG_SLOT To lLast Step LNG_SLOT
        eError = ConvertFromVariant(ucsTypLong, lSlot)
        If eError <> ucsErrNone Then
            pvUseElement = eError
            Exit Function
        End If
        ConvertToVariant ucsTypLong, lSlot
    Next
    eError = GetElementAddress(g_uMem.Pointers(lpVariable \ 4), lFirst + LNG_SLOT + 2, CLng((lLast - lFirst) \ LNG_SLOT), lpElement)
    If eError <> ucsErrNone Then
        pvUseElement = eError
        Exit Function
    End If
    eElement = GetElementType(g_uMem.Pointers(lpVariable \ 4))
    If eOpcode = ucsOpcLateStore Then
        eError = ConvertFromVariant(eElement, lTop)
        If eError = ucsErrNone Then
            eError = StoreValue(eElement, lpElement, lTop)
            g_uMem.Pointers(lTop) = 0
        End If
    ElseIf eOpcode = ucsOpcLateRef And IsReference(lFirst) Then
        g_uMem.Pointers(lFirst) = lpElement
        ReferVariant eElement, lFirst
    Else
        '--- the element is read before the array can be released
        LoadValue eElement, lpElement, lTop + LNG_SLOT
        If eElement <> ucsTypVar Then
            ConvertToVariant eElement, lTop + LNG_SLOT
        End If
        ReleaseVariant lFirst
        MoveVariant lFirst, lTop + LNG_SLOT
    End If
    pvUseElement = eError
End Function

'--- a field of a UDT in a Variant, or an element of an array in it
Private Function pvUseRecord(ByVal eOpcode As UcsOpcodeEnum, ByVal lCall As Long, ByVal eType As UcsDataTypeEnum, ByVal lpRecord As LongPtr, ByVal lFirst As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lField          As Long
    Dim lpField         As LongPtr
    Dim lDims           As Long
    Dim lIdx            As Long
    Dim eError          As UcsErrorEnum
    Dim sText           As String
    Dim lScratch        As LongPtr

    lField = FindField(eType, g_aLateCalls(lCall).Name)
    If lField = 0 Then
        pvUseRecord = IIf(LenB(g_aLateCalls(lCall).Name) = 0, ucsErrTypeMismatch, ucsErrMissingField)
        Exit Function
    End If
    lpField = lpRecord + g_aTypes(eType).Fields(lField).Offset
    eType = g_aTypes(eType).Fields(lField).DataType
    lScratch = lTop + LNG_SLOT
    lDims = g_aLateCalls(lCall).ArgCount - Abs(eOpcode = ucsOpcLateStore)
    If lDims > 0 Then
        For lIdx = 1 To lDims
            eError = ConvertFromVariant(ucsTypLong, lFirst + lIdx * LNG_SLOT)
            If eError <> ucsErrNone Then
                pvUseRecord = eError
                Exit Function
            End If
            ConvertToVariant ucsTypLong, lFirst + lIdx * LNG_SLOT
        Next
        If GetTypeKind(g_aTypes, eType) <> ucsKndArray Then
            eError = ucsErrWrongArguments
        ElseIf g_aTypes(eType).DimCount = 0 Then
            eError = GetElementAddress(g_uMem.Pointers(lpField \ 4), lFirst + LNG_SLOT + 2, lDims, lpField)
        ElseIf g_aTypes(eType).DimCount = lDims Then
            eError = GetFixedAddress(eType, lpField, lFirst + LNG_SLOT + 2, lpField)
        Else
            eError = ucsErrSubscript
        End If
        If eError <> ucsErrNone Then
            pvUseRecord = eError
            Exit Function
        End If
        eType = g_aTypes(eType).ElementType
    End If
    Select Case GetTypeKind(g_aTypes, eType)
    Case ucsKndRecord
        If eOpcode = ucsOpcLateStore Then
            g_uMem.Pointers(lScratch) = lTop * 4
            eError = FindRecord(eType, lScratch)
            If eError = ucsErrNone Then
                CopyItem eType, g_uMem.Pointers(lScratch), lpField
            End If
        Else
            g_uMem.Pointers(lScratch) = lpField
            eError = MakeRecordVariant(eType, lScratch)
        End If
    Case ucsKndFixedString
        If eOpcode = ucsOpcLateStore Then
            eError = ConvertFromVariant(ucsTypStr, lTop)
            If eError = ucsErrNone Then
                SetFixedString eType, lpField, g_uMem.Strings(lTop)
                g_uMem.Strings(lTop) = vbNullString
            End If
        Else
            sText = GetFixedString(eType, lpField)
            g_uMem.Pointers(lScratch) = 0
            g_uMem.Strings(lScratch) = sText
            ConvertToVariant ucsTypStr, lScratch
        End If
    Case Else
        If GetSlotType(g_aTypes, eType) = ucsTypRec Then
            eError = ucsErrTypeMismatch
        ElseIf eOpcode = ucsOpcLateStore Then
            eError = ConvertFromVariant(IIf(IsDirectType(g_aTypes, eType), eType, GetSlotType(g_aTypes, eType)), lTop)
            If eError = ucsErrNone Then
                eError = pvCastArgument(eType, lTop)
                If eError = ucsErrNone Then
                    eError = StoreValue(eType, lpField, lTop)
                End If
                g_uMem.Pointers(lTop) = 0
            End If
        Else
            LoadValue eType, lpField, lScratch
            If eType <> ucsTypVar Then
                ConvertSlot eType, ucsTypVar, lScratch
            End If
        End If
    End Select
    If eError = ucsErrNone And eOpcode <> ucsOpcLateStore Then
        '--- the field is read before the UDT can be released
        ReleaseVariant lFirst
        MoveVariant lFirst, lScratch
    End If
    pvUseRecord = eError
End Function

'--- a member of an object of the program. The arguments stay on the stack under the call, where ByRef leads to them
Private Function pvCallMember(ByVal eOpcode As UcsOpcodeEnum, ByVal lCall As Long, ByVal lpObject As LongPtr, ByVal lFirst As LongPtr, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lKinds          As Long
    Dim lpTarget        As LongPtr
    Dim eView           As UcsDataTypeEnum
    Dim eType           As UcsDataTypeEnum
    Dim lField          As Long
    Dim lMethod         As Long
    Dim lpOwner         As LongPtr
    Dim lpField         As LongPtr
    Dim eError          As UcsErrorEnum
    Dim lProcedure      As Long
    Dim lOldTop         As LongPtr

    lKinds = g_aLateCalls(lCall).Kind
    If eOpcode <> ucsOpcLateStore And lKinds <> ucsMbrGet Then
        lKinds = ucsMbrMethod Or ucsMbrGet
    End If
    lpTarget = lpObject
    eView = GetViewType(lpObject)
    lpObject = GetViewObject(lpObject)
    eType = GetObjectType(lpObject)
    If g_aLateCalls(lCall).FoundType = eType And g_aLateCalls(lCall).FoundView = eView And g_aLateCalls(lCall).FoundKinds = lKinds And g_aLateCalls(lCall).FoundSerial = g_lTypesSerial Then
        lField = g_aLateCalls(lCall).FoundField
        lMethod = g_aLateCalls(lCall).FoundMethod
    Else
        lpOwner = lpObject
        If eView <> ucsTypNone Then
            lMethod = GetLinkedMethod(eType, eView, FindInterfaceMethod(eView, g_aLateCalls(lCall).Name, lKinds))
        Else
            lpOwner = FindOwner(lpObject, g_aLateCalls(lCall).Name, lKinds)
            eType = GetObjectType(lpOwner)
            pvFindMember lCall, eType, lKinds, lField, lMethod
        End If
        If lpOwner = lpObject And lCall > 0 Then
            g_aLateCalls(lCall).FoundSerial = g_lTypesSerial
            g_aLateCalls(lCall).FoundType = eType
            g_aLateCalls(lCall).FoundView = eView
            g_aLateCalls(lCall).FoundKinds = lKinds
            g_aLateCalls(lCall).FoundField = lField
            g_aLateCalls(lCall).FoundMethod = lMethod
        End If
        lpObject = lpOwner
    End If
    If eView = ucsTypNone Then
        lpTarget = lpObject
    End If
    If lField <> 0 Then
        lpField = GetFieldAddress(lpObject, eType, lField)
        eType = g_aTypes(eType).Fields(lField).DataType
        If GetSlotType(g_aTypes, eType) <> ucsTypRec And g_aLateCalls(lCall).ArgCount <> Abs(eOpcode = ucsOpcLateStore) Then
            pvCallMember = pvUseResult(eOpcode, lCall, lpTarget, lFirst, lPos, lBase, lTop)
            Exit Function
        ElseIf GetSlotType(g_aTypes, eType) = ucsTypRec Then
            eError = ucsErrWrongArguments
        ElseIf eOpcode = ucsOpcLateStore And g_aLateCalls(lCall).Kind = ucsMbrLet And pvHasObject(eType, lpField) Then
            '--- a control without the name of its default member
            AddReference g_uMem.Pointers(lpField \ 4)
            ReleaseVariant lFirst
            g_uMem.Longs(lFirst) = 0
            g_uMem.Pointers(lFirst) = g_uMem.Pointers(lpField \ 4)
            ConvertToVariant ucsTypObj, lFirst
            pvCallMember = pvStoreInDefault(lCall, lPos, lBase, lTop)
            Exit Function
        ElseIf eOpcode = ucsOpcLateStore Then
            If g_aLateCalls(lCall).Kind = ucsMbrLet And eType = ucsTypVar And IsVariantObject(lTop) Then
                '--- without Set it is the value of the object
                If GetVariantObject(lTop) <> 0 Then
                    eError = TakeDefaultValue(lTop)
                End If
                If eError <> ucsErrNone Then
                    pvCallMember = eError
                    Exit Function
                End If
            End If
            eError = ConvertFromVariant(IIf(IsDirectType(g_aTypes, eType), eType, GetSlotType(g_aTypes, eType)), lTop)
            m_lWrongPlace = 0
            If eError = ucsErrNone Then
                eError = pvCastArgument(eType, lTop)
                If eError <> ucsErrNone Then
                    g_uMem.Pointers(lTop) = 0
                End If
            End If
            If eError = ucsErrNone Then
                eError = StoreValue(eType, lpField, lTop)
                lTop = lTop - LNG_SLOT
                ReleaseVariant lTop
                lTop = lTop - LNG_SLOT
            End If
        Else
            LoadValue eType, lpField, lTop + LNG_SLOT
            ConvertSlot eType, ucsTypVar, lTop + LNG_SLOT
            ReleaseVariant lTop
            MoveVariant lTop, lTop + LNG_SLOT
        End If
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
        pvCallMember = eError
        Exit Function
    End If
    If lMethod = 0 Then
        pvCallMember = ucsErrNoMember
        If eOpcode = ucsOpcLateStore And g_aLateCalls(lCall).ArgCount > 1 Then
            pvCallMember = pvUseResult(eOpcode, lCall, lpTarget, lFirst, lPos, lBase, lTop)
        End If
        Exit Function
    End If
    lProcedure = g_aTypes(eType).Methods(lMethod).Procedure
    If m_aLoaded(lProcedure).ParamCount = 1 + Abs(eOpcode = ucsOpcLateStore) And g_aLateCalls(lCall).ArgCount >= m_aLoaded(lProcedure).ParamCount Then
        pvCallMember = pvUseResult(eOpcode, lCall, lpTarget, lFirst, lPos, lBase, lTop)
        Exit Function
    End If
    If eView <> ucsTypNone And g_aLateCalls(lCall).NamedCount > 0 And lCall > 0 Then
        pvRenameArguments lCall, eView, lKinds, lProcedure
        lCall = 0
    End If
    lOldTop = lTop
    eError = pvPushArguments(lProcedure, lCall, lpObject, lFirst, lTop)
    If eError = ucsErrNone Then
        lField = CLng((lTop - lFirst) \ LNG_SLOT) + 1 - m_aLoaded(lProcedure).ParamCount
        eError = pvEnterProcedure(lProcedure, lPos + 2, lPos, lBase, lTop)
    End If
    If eError = ucsErrNone Then
        m_aFrames(m_lFrame).Extra = lField
        m_aFrames(m_lFrame).ResultType = IIf(eOpcode = ucsOpcLateStore, ucsTypNone, ucsTypVar)
    Else
        lTop = lOldTop
    End If
    pvCallMember = eError
End Function

Private Function pvHasObject(ByVal eType As UcsDataTypeEnum, ByVal lpField As LongPtr) As Boolean
    If GetSlotType(g_aTypes, eType) = ucsTypObj Then
        pvHasObject = (g_uMem.Pointers(lpField \ 4) <> 0)
    End If
End Function

'--- the parameters of the procedure can have other names than those of the interface. The new call has the number 0
Private Sub pvRenameArguments(ByVal lCall As Long, ByVal eView As UcsDataTypeEnum, ByVal lKinds As Long, ByVal lProcedure As Long)
    Dim uCall           As UcsLateCallType
    Dim lMethod         As Long
    Dim lIdx            As Long
    Dim lPlace          As Long

    uCall = g_aLateCalls(lCall)
    lMethod = FindInterfaceMethod(eView, uCall.Name, lKinds)
    For lIdx = 0 To uCall.NamedCount - 1
        lPlace = FindInterfaceParameter(eView, lMethod, uCall.Named(lIdx))
        If lPlace >= 0 And lPlace < m_aLoaded(lProcedure).ParamCount - 1 Then
            uCall.Named(lIdx) = m_aLoaded(lProcedure).Locals(lPlace + 1).Name
        End If
    Next
    g_aLateCalls(0) = uCall
End Sub

Private Sub pvFindMember(ByVal lCall As Long, ByVal eType As UcsDataTypeEnum, ByVal lKinds As Long, lField As Long, lMethod As Long)
    With g_aLateCalls(lCall)
        If LenB(.Interface) <> 0 Then
            lMethod = FindImplementation(eType, .Interface, .Name, lKinds)
        End If
        If LenB(.Name) <> 0 And lMethod = 0 Then
            lField = FindField(eType, .Name)
        End If
        If lField = 0 And lMethod = 0 Then
            lMethod = FindMethod(eType, .Name, lKinds)
        End If
        If lField = 0 And lMethod = 0 Then
            lMethod = FindImplementation(eType, vbNullString, .Name, lKinds)
        End If
    End With
End Sub

'--- the member has no parameters, so the arguments are for the default member of the object that it gives. This is done only once
'--- for a default member, whose call has the number 0 after that
Private Function pvUseResult(ByVal eOpcode As UcsOpcodeEnum, ByVal lCall As Long, ByVal lpObject As LongPtr, ByVal lFirst As LongPtr, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim uCall           As UcsLateCallType
    Dim lKinds          As Long
    Dim eType           As UcsDataTypeEnum
    Dim lMember         As Long
    Dim aParams(0 To 3) As LongPtr
    Dim vResult         As Variant
    Dim lpVariable      As LongPtr
    Dim eError          As UcsErrorEnum

    uCall = g_aLateCalls(lCall)
    lKinds = IIf(uCall.Kind = ucsMbrGet, ucsMbrGet, ucsMbrMethod Or ucsMbrGet)
    If IsView(lpObject) Then
        lMember = FindInterfaceMethod(GetViewType(lpObject), uCall.Name, lKinds)
        If lMember = 0 Then
            pvUseResult = ucsErrNoMember
            Exit Function
        ElseIf LenB(uCall.Name) = 0 Or uCall.NamedCount > 0 Then
            pvUseResult = ucsErrWrongArguments
            Exit Function
        End If
        lMember = g_aTypes(GetViewType(lpObject)).Methods(lMember).Target
    Else
        eType = GetObjectType(lpObject)
        lMember = FindField(eType, uCall.Name)
        If lMember <> 0 Then
            lMember = lMember + LNG_FIELD_ID
        End If
    End If
    If lMember = 0 Then
        lMember = FindMethod(eType, uCall.Name, lKinds)
        If lMember = 0 Then
            pvUseResult = ucsErrNoMember
            Exit Function
        ElseIf eOpcode = ucsOpcLateStore And uCall.NamedCount = 0 And m_aLoaded(g_aTypes(eType).Methods(lMember).Procedure).ParamCount = uCall.ArgCount Then
            pvUseResult = pvStoreInResult(lCall, lpObject, lMember, lFirst, lPos, lBase, lTop)
            Exit Function
        ElseIf (LenB(uCall.Name) = 0 And lCall = 0) Or uCall.NamedCount > 0 Or m_aLoaded(g_aTypes(eType).Methods(lMember).Procedure).ResultType = ucsTypNone Then
            pvUseResult = ucsErrWrongArguments
            Exit Function
        End If
    End If
    m_lReserved = lTop
    eError = InvokeMember(lpObject, lMember, lKinds, VarPtr(aParams(0)), VarPtr(vResult), 0)
    m_lReserved = 0
    If eError <> ucsErrNone Then
        g_uErr.IsRaised = True
    ElseIf VarType(vResult) = vbArray + vbObject Or VarType(vResult) = vbArray + vbDataObject Then
        GetVariantArray VarPtr(vResult) \ 4, lpVariable
        eError = pvUseControlArray(eOpcode, lCall, lpVariable, lFirst, lPos, lBase, lTop)
    ElseIf Not IsVariantObject(VarPtr(vResult) \ 4) Then
        eError = ucsErrNoObjectResult
    ElseIf GetVariantObject(VarPtr(vResult) \ 4) = 0 Then
        eError = ucsErrNoMember
    Else
        ReleaseVariant lFirst
        MoveVariant lFirst, VarPtr(vResult) \ 4
        g_uMem.Longs(VarPtr(vResult) \ 4) = 0
        uCall.Name = vbNullString
        uCall.Interface = vbNullString
        g_aLateCalls(0) = uCall
        eError = pvCallLate(eOpcode, 0, lPos, lBase, lTop)
    End If
    pvUseResult = eError
End Function

'--- oForm.Controls("txtName") = "text" when there is no Property Let: the value is for the default member of the object that the
'--- property gives
Private Function pvStoreInResult(ByVal lCall As Long, ByVal lpObject As LongPtr, ByVal lMember As Long, ByVal lFirst As LongPtr, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim aArgs()         As Variant
    Dim aParams(0 To 3) As LongPtr
    Dim vValue          As Variant
    Dim vResult         As Variant
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim eError          As UcsErrorEnum

    lCount = g_aLateCalls(lCall).ArgCount - 1
    MoveVariant VarPtr(vValue) \ 4, lTop
    g_uMem.Longs(lTop) = 0
    ReDim aArgs(0 To lCount - 1) As Variant
    For lIdx = 0 To lCount - 1
        lTop = lTop - LNG_SLOT
        MoveVariant VarPtr(aArgs(lIdx)) \ 4, lTop
        g_uMem.Longs(lTop) = 0
    Next
    aParams(0) = VarPtr(aArgs(0))
    aParams(2) = lCount
    m_lReserved = lTop
    eError = InvokeMember(lpObject, lMember, ucsMbrMethod Or ucsMbrGet, VarPtr(aParams(0)), VarPtr(vResult), 0)
    m_lReserved = 0
    MoveVariant lTop, VarPtr(vValue) \ 4
    g_uMem.Longs(VarPtr(vValue) \ 4) = 0
    If eError <> ucsErrNone Then
        g_uErr.IsRaised = True
    ElseIf GetVariantObject(VarPtr(vResult) \ 4) = 0 Then
        eError = ucsErrNoObjectResult
    Else
        ReleaseVariant lFirst
        MoveVariant lFirst, VarPtr(vResult) \ 4
        g_uMem.Longs(VarPtr(vResult) \ 4) = 0
        eError = pvStoreInDefault(lCall, lPos, lBase, lTop)
    End If
    pvStoreInResult = eError
End Function

'--- the object and the value are on the stack
Private Function pvStoreInDefault(ByVal lCall As Long, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim uCall           As UcsLateCallType

    uCall = g_aLateCalls(lCall)
    uCall.Name = vbNullString
    uCall.Interface = vbNullString
    uCall.ArgCount = 1
    g_aLateCalls(0) = uCall
    pvStoreInDefault = pvCallLate(ucsOpcLateStore, 0, lPos, lBase, lTop)
End Function

'--- a control of a control array, such as oForm.cmdItem(1) with an oForm As Object. A value to store is for its default member
Private Function pvUseControlArray(ByVal eOpcode As UcsOpcodeEnum, ByVal lCall As Long, ByVal lpArray As LongPtr, ByVal lFirst As LongPtr, lPos As Long, lBase As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim vValue          As Variant
    Dim lIndex          As Long
    Dim eError          As UcsErrorEnum

    If lTop <> lFirst + IIf(eOpcode = ucsOpcLateStore, 2, 1) * LNG_SLOT Then
        pvUseControlArray = ucsErrWrongArguments
        Exit Function
    End If
    If eOpcode = ucsOpcLateStore Then
        MoveVariant VarPtr(vValue) \ 4, lTop
        g_uMem.Longs(lTop) = 0
        lTop = lTop - LNG_SLOT
    End If
    eError = ConvertFromVariant(ucsTypLong, lTop)
    If eError = ucsErrNone Then
        lIndex = g_uMem.Longs(lTop)
        ConvertToVariant ucsTypLong, lTop
        eError = pvUseElement(ucsOpcLateIndex, lpArray, lFirst, lTop)
        If eError = ucsErrSubscript Or (eError = ucsErrNone And GetVariantObject(lFirst) = 0) Then
            eError = ucsErrNoElement
            SetError eError, g_uErr.Line
            g_uErr.Description = Replace(g_uErr.Description, "element", "element '" & lIndex & "'")
            g_uErr.IsRaised = True
        End If
    End If
    If eOpcode = ucsOpcLateStore Then
        ReleaseVariant lTop
        MoveVariant lTop, VarPtr(vValue) \ 4
        g_uMem.Longs(VarPtr(vValue) \ 4) = 0
        If eError = ucsErrNone Then
            eError = pvStoreInDefault(lCall, lPos, lBase, lTop)
        End If
    ElseIf eError = ucsErrNone Then
        ReleaseVariant lTop
        lTop = lTop - LNG_SLOT
        lPos = lPos + 2
    End If
    pvUseControlArray = eError
End Function

Private Function pvPushArguments(ByVal lProcedure As Long, ByVal lCall As Long, ByVal lpObject As LongPtr, ByVal lFirst As LongPtr, lTop As LongPtr) As UcsErrorEnum
    Dim lShift          As Long
    Dim lParams         As Long
    Dim lArgs           As Long
    Dim lRest           As Long
    Dim lValues         As Long
    Dim aHolders(0 To LNG_MAX_ARGUMENTS) As LongPtr
    Dim lIdx            As Long
    Dim eError          As UcsErrorEnum
    Dim lPlaces         As LongPtr

    '--- a procedure of a module has no object in front of its parameters
    lShift = IIf(lpObject = 0, -1, 0)
    lParams = m_aLoaded(lProcedure).ParamCount - 1 - lShift
    lArgs = g_aLateCalls(lCall).ArgCount
    lRest = pvFindParamArray(lProcedure)
    If lRest <> 0 Then
        lRest = lRest - lShift
        If g_aLateCalls(lCall).NamedCount > 0 Then
            pvPushArguments = ucsErrNoNamedArguments
            Exit Function
        End If
    ElseIf lArgs > lParams Then
        pvPushArguments = ucsErrWrongArguments
        Exit Function
    End If
    If (g_aLateCalls(lCall).Kind And (ucsMbrLet Or ucsMbrSet)) <> 0 And lArgs > 0 Then
        '--- the value of a property is always the last one
        lValues = 1
    End If
    If lParams > LNG_MAX_ARGUMENTS Then
        pvPushArguments = ucsErrWrongArguments
        Exit Function
    End If
    For lIdx = 1 To lArgs - g_aLateCalls(lCall).NamedCount
        If lIdx > lArgs - lValues Then
            aHolders(lParams) = lFirst + lIdx * LNG_SLOT
        ElseIf (lRest = 0 Or lIdx < lRest) And Not IsMissingVariant(lFirst + lIdx * LNG_SLOT) Then
            aHolders(lIdx) = lFirst + lIdx * LNG_SLOT
        End If
    Next
    For lIdx = lIdx To lArgs
        eError = pvFindParameter(lProcedure, g_aLateCalls(lCall).Named(lIdx - lArgs + g_aLateCalls(lCall).NamedCount - 1), lFirst + lIdx * LNG_SLOT, lParams, aHolders)
        If eError <> ucsErrNone Then
            pvPushArguments = eError
            Exit Function
        End If
    Next
    lPlaces = lTop + LNG_SLOT
    If lRest <> 0 Then
        lTop = lTop + LNG_SLOT
        pvPackArguments lFirst + lRest * LNG_SLOT, lArgs - lValues - lRest + 1, lTop
        aHolders(lRest) = lTop
    End If
    With m_aLoaded(lProcedure)
        '--- arguments that are left out get a place too
        For lIdx = 1 To lParams
            If aHolders(lIdx) = 0 Then
                If Not .Locals(lIdx + lShift).IsOptional Then
                    pvReleaseVariants lPlaces, lTop
                    pvPushArguments = ucsErrNotOptional
                    Exit Function
                End If
                lTop = lTop + LNG_SLOT
                aHolders(lIdx) = lTop
                If IsEmpty(.Locals(lIdx + lShift).Value) And .Locals(lIdx + lShift).DataType = ucsTypVar Then
                    PushSpecialVariant 2, lTop
                ElseIf IsEmpty(.Locals(lIdx + lShift).Value) And GetSlotType(g_aTypes, .Locals(lIdx + lShift).DataType) = ucsTypObj Then
                    '--- Nothing
                    g_uMem.Pointers(lTop) = 0
                    ConvertToVariant ucsTypObj, lTop
                Else
                    g_uMem.Longs(lTop) = 0
                    g_uMem.Variants(lTop \ LNG_SLOT) = .Locals(lIdx + lShift).Value
                End If
            End If
        Next
        If lpObject <> 0 Then
            lTop = lTop + LNG_SLOT
            g_uMem.Pointers(lTop) = lpObject
            AddReference lpObject
        End If
        For lIdx = 1 To lParams
            lTop = lTop + LNG_SLOT
            eError = pvPushArgument(.Locals(lIdx + lShift).DataType, .Locals(lIdx + lShift).IsByRef, aHolders(lIdx), lTop)
            If eError <> ucsErrNone Then
                m_lWrongPlace = lArgs - CLng((aHolders(lIdx) - lFirst) \ LNG_SLOT)
                Exit For
            End If
        Next
        If eError <> ucsErrNone Then
            lTop = lTop - lIdx * LNG_SLOT
            For lIdx = 1 To lIdx - 1
                If Not .Locals(lIdx + lShift).IsByRef Then
                    ReleaseValue GetSlotType(g_aTypes, .Locals(lIdx + lShift).DataType), lTop + lIdx * LNG_SLOT
                End If
            Next
            ReleaseReference lpObject
            pvReleaseVariants lPlaces, lTop - (1 + lShift) * LNG_SLOT
        End If
    End With
    pvPushArguments = eError
End Function

'--- its place among the locals, 0 if there is none. The value of a property can come after it
Private Function pvFindParamArray(ByVal lProcedure As Long) As Long
    Dim lIdx            As Long

    With m_aLoaded(lProcedure)
        For lIdx = .ParamCount - 1 To 1 Step -1
            If .Locals(lIdx).IsParamArray Then
                pvFindParamArray = lIdx
                Exit For
            End If
        Next
    End With
End Function

'--- the arguments for a ParamArray become an array in a Variant at lTop, and their places Empty
Private Sub pvPackArguments(ByVal lFirst As LongPtr, ByVal lCount As Long, ByVal lTop As LongPtr)
    Dim lpArray         As LongPtr
    Dim lIdx            As Long

    If lCount < 0 Then
        lCount = 0
    End If
    lpArray = CreateVariantArray(lCount, lFirst + (lCount - 1) * LNG_SLOT)
    For lIdx = 0 To lCount - 1
        g_uMem.Longs(lFirst + lIdx * LNG_SLOT) = 0
    Next
    g_uMem.Longs(lTop) = 0
    SetVariantArray lTop, lpArray
End Sub

Private Sub pvReleaseVariants(ByVal lFirst As LongPtr, ByVal lLast As LongPtr)
    Dim lSlot           As LongPtr

    For lSlot = lFirst To lLast Step LNG_SLOT
        ReleaseVariant lSlot
    Next
End Sub

Private Function pvFindParameter(ByVal lProcedure As Long, sName As String, ByVal lHolder As LongPtr, ByVal lParams As Long, aHolders() As LongPtr) As UcsErrorEnum
    Dim lIdx            As Long

    pvFindParameter = ucsErrNoSuchNamed
    For lIdx = 1 To lParams
        If StrComp(m_aLoaded(lProcedure).Locals(lIdx).Name, sName, vbTextCompare) = 0 Then
            If aHolders(lIdx) = 0 Then
                aHolders(lIdx) = lHolder
                pvFindParameter = ucsErrNone
            End If
            Exit For
        End If
    Next
End Function

'--- a value of the type of the parameter is kept in the Variant, which has it at the same place for all types
Private Function pvPushArgument(ByVal eType As UcsDataTypeEnum, ByVal bByRef As Boolean, ByVal lHolder As LongPtr, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim eSlot           As UcsDataTypeEnum
    Dim lpVariable      As LongPtr
    Dim eError          As UcsErrorEnum

    eSlot = GetSlotType(g_aTypes, eType)
    If eSlot = ucsTypRec Then
        eError = ucsErrTypeMismatch
    ElseIf eSlot = ucsTypArr Then
        If Not GetVariantArray(GetVariantTarget(lHolder * 4) \ 4, lpVariable) Then
            eError = ucsErrTypeMismatch
        ElseIf g_uMem.Pointers(lpVariable \ 4) <> 0 Then
            If GetElementType(g_uMem.Pointers(lpVariable \ 4)) <> GetSlotType(g_aTypes, g_aTypes(eType).ElementType) Then
                eError = ucsErrTypeMismatch
            End If
        End If
        g_uMem.Pointers(lTop) = lpVariable
    ElseIf Not bByRef Then
        LoadVariant lTop, lHolder * 4
        eError = ConvertFromVariant(IIf(IsDirectType(g_aTypes, eType), eType, eSlot), lTop)
        If eError = ucsErrNone Then
            eError = pvCastArgument(eType, lTop)
        End If
    ElseIf eSlot = ucsTypVar Then
        g_uMem.Pointers(lTop) = GetVariantTarget(lHolder * 4)
    ElseIf pvNeedsCast(eType, eSlot, lHolder) Then
        LoadVariant lTop, lHolder * 4
        eError = ConvertFromVariant(IIf(IsDirectType(g_aTypes, eType), eType, eSlot), lTop)
        If eError = ucsErrNone Then
            eError = pvCastArgument(eType, lTop)
        End If
        If eError = ucsErrNone Then
            If Not IsDirectType(g_aTypes, eType) Then
                ConvertToVariant eSlot, lTop
            Else
                SetVariantDirect lTop
            End If
            ReleaseVariant lHolder
            MoveVariant lHolder, lTop
            g_uMem.Pointers(lTop) = (lHolder + LNG_VARIANT_DATA) * 4
        End If
    Else
        g_uMem.Pointers(lTop) = g_uMem.Pointers(lHolder + LNG_VARIANT_DATA)
    End If
    If eError <> ucsErrNone Then
        g_uMem.Pointers(lTop) = 0
    End If
    pvPushArgument = eError
End Function

'--- False if the Variant refers to a variable of this type. An object there needs the interface of the type at the same address
Private Function pvNeedsCast(ByVal eType As UcsDataTypeEnum, ByVal eSlot As UcsDataTypeEnum, ByVal lHolder As LongPtr) As Boolean
    Dim lpObject        As LongPtr
    Dim lpFound         As LongPtr

    If Not IsVariantRef(lHolder, eSlot) Then
        pvNeedsCast = True
    ElseIf GetTypeKind(g_aTypes, eType) = ucsKndExternal Then
        lpObject = g_uMem.Pointers(g_uMem.Pointers(lHolder + LNG_VARIANT_DATA) \ 4)
        If lpObject <> 0 And LenB(g_aTypes(eType).InterfaceId) <> 0 Then
            lpFound = QueryObject(lpObject, g_aTypes(eType).InterfaceId)
            ReleaseReference lpFound
            pvNeedsCast = (lpFound <> lpObject)
        End If
    ElseIf GetTypeKind(g_aTypes, eType) = ucsKndClass Then
        lpObject = g_uMem.Pointers(g_uMem.Pointers(lHolder + LNG_VARIANT_DATA) \ 4)
        If lpObject <> 0 Then
            pvNeedsCast = Not IsInstance(lpObject, eType)
        End If
    End If
End Function

'--- an object that comes as IDispatch
Private Function pvCastArgument(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    If GetTypeKind(g_aTypes, eType) = ucsKndClass Then
        If g_uMem.Pointers(lTop) <> 0 Then
            pvCastArgument = CastInstance(eType, lTop)
            If pvCastArgument <> ucsErrNone Then
                ReleaseReference g_uMem.Pointers(lTop)
            End If
        End If
    ElseIf GetTypeKind(g_aTypes, eType) = ucsKndExternal Then
        If g_uMem.Pointers(lTop) <> 0 And LenB(g_aTypes(eType).InterfaceId) <> 0 Then
            pvCastArgument = CastObject(eType, lTop)
            If pvCastArgument <> ucsErrNone Then
                ReleaseReference g_uMem.Pointers(lTop)
            End If
        End If
    End If
End Function

Private Sub pvCompare(ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, lTop As LongPtr)
    Dim lOrder          As Long
    Dim bResult         As Boolean

    lTop = lTop - LNG_SLOT
    lOrder = CompareSlots(eType, lTop, lTop + LNG_SLOT)
    If eType = ucsTypStr Then
        g_uMem.Strings(lTop) = vbNullString
        g_uMem.Strings(lTop + LNG_SLOT) = vbNullString
    End If
    Select Case eFamily
    Case ucsOpcEqLong And LNG_OPCODE_FAMILY
        bResult = (lOrder = 0)
    Case ucsOpcNeLong And LNG_OPCODE_FAMILY
        bResult = (lOrder <> 0)
    Case ucsOpcLtLong And LNG_OPCODE_FAMILY
        bResult = (lOrder < 0)
    Case ucsOpcLeLong And LNG_OPCODE_FAMILY
        bResult = (lOrder <= 0)
    Case ucsOpcGtLong And LNG_OPCODE_FAMILY
        bResult = (lOrder > 0)
    Case ucsOpcGeLong And LNG_OPCODE_FAMILY
        bResult = (lOrder >= 0)
    End Select
    g_uMem.Longs(lTop) = bResult
End Sub
