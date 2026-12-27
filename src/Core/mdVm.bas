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

Public Type UcsFault
    Number              As UcsErrorEnum
    Procedure           As Long
    Position            As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- for VirtualAlloc
Private Const PAGE_READWRITE                As Long = &H4
Private Const MEM_COMMIT                    As Long = &H1000
Private Const MEM_RESERVE                   As Long = &H2000
Private Const MEM_RELEASE                   As Long = &H8000&

Private Declare Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As Long, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As Long, ByVal dwFreeType As Long) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_SLOT                  As Long = LNG_SLOT_SIZE \ 4
Private Const LNG_STACK_SLOTS           As Long = 1048576
Private Const LNG_CHUNK_SLOTS           As Long = 4096
Private Const LNG_MAX_FRAMES           As Long = 262143

'--- a procedure prepared to run, with its slots split in values and strings to release
Private Type UcsLoadedType
    CodeStart           As Long
    ParamCount          As Long
    LocalCount          As Long
    ResultSlot          As Long
    MaxStack            As Long
    StringSlots()       As Long
    StringCount         As Long
End Type

Private Type UcsFrameType
    Procedure           As Long
    ReturnPosition      As Long
    Base                As Long
End Type

Private m_aCode()                   As Long
Private m_lCodeSize                 As Long
Private m_aLoaded()                 As UcsLoadedType
Private m_aFrames()                 As UcsFrameType
Private m_lFrame                    As Long
Private m_lpStack                   As LongPtr
Private m_lStackLimit               As Long
Private m_cChunks                   As Collection
Private m_cStrings                  As Collection
Private m_lChunkNext                As Long
Private m_lChunkFree                As Long
Private m_lGlobals                  As Long
Private m_uFault                    As UcsFault

'=========================================================================
' Functions
'=========================================================================

Public Function RunProgram(uProgram As UcsProgram, uFault As UcsFault, lExitCode As Long) As Boolean
    Dim lIdx            As Long

    pvInit
    ReDim m_aLoaded(1 To uProgram.ProcedureCount) As UcsLoadedType
    m_lGlobals = pvAllocSlots(uProgram.GlobalCount)
    For lIdx = 1 To uProgram.ProcedureCount
        pvLoadProcedure lIdx, uProgram.Procedures(lIdx)
    Next
    RunProgram = pvRun(uProgram.StartProcedure)
    If RunProgram And uProgram.Procedures(uProgram.StartProcedure).ResultSlot >= 0 Then
        lExitCode = g_uMem.Longs(m_lpStack \ 4)
    End If
    uFault = m_uFault
    For lIdx = 0 To uProgram.GlobalCount - 1
        If uProgram.Globals(lIdx).DataType = ucsTypStr Then
            g_uMem.Strings(m_lGlobals + lIdx * LNG_SLOT) = vbNullString
        End If
    Next
    pvTerminate
End Function

'--- runs a procedure without parameters that uses nothing but constants
Public Function EvaluateProcedure(uProcedure As UcsProcedure, vResult As Variant) As UcsErrorEnum
    Dim lTop            As Long

    pvInit
    ReDim m_aLoaded(1 To 1) As UcsLoadedType
    pvLoadProcedure 1, uProcedure
    If pvRun(1) Then
        lTop = m_lpStack \ 4
        Select Case uProcedure.Locals(uProcedure.ResultSlot).DataType
        Case ucsTypBool
            vResult = CBool(g_uMem.Ints(lTop * 2))
        Case ucsTypByte
            vResult = g_uMem.Bytes(lTop * 4)
        Case ucsTypInt
            vResult = g_uMem.Ints(lTop * 2)
        Case ucsTypLong
            vResult = g_uMem.Longs(lTop)
        Case ucsTypSng
            vResult = g_uMem.Singles(lTop)
        Case ucsTypDbl
            vResult = g_uMem.Doubles(lTop \ 2)
        Case ucsTypCur
            vResult = g_uMem.Currencies(lTop \ 2)
        Case ucsTypDate
            vResult = g_uMem.Dates(lTop \ 2)
        Case ucsTypStr
            vResult = g_uMem.Strings(lTop)
            g_uMem.Strings(lTop) = vbNullString
        End Select
    End If
    EvaluateProcedure = m_uFault.Number
    pvTerminate
End Function

Private Sub pvInit()
    Dim uEmpty          As UcsFault

    MapMemory
    m_lpStack = VirtualAlloc(0, LNG_STACK_SLOTS * LNG_SLOT_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
    m_lStackLimit = m_lpStack \ 4 + LNG_STACK_SLOTS * LNG_SLOT
    Set m_cChunks = New Collection
    Set m_cStrings = New Collection
    m_lChunkFree = 0
    ReDim m_aCode(0 To 4095) As Long
    m_lCodeSize = 0
    ReDim m_aFrames(0 To 1023) As UcsFrameType
    m_lFrame = 0
    m_uFault = uEmpty
End Sub

Private Sub pvTerminate()
    Dim vElem           As Variant

    For Each vElem In m_cStrings
        g_uMem.Strings(vElem) = vbNullString
    Next
    Set m_cStrings = Nothing
    For Each vElem In m_cChunks
        Call VirtualFree(vElem, 0, MEM_RELEASE)
    Next
    Set m_cChunks = Nothing
    Call VirtualFree(m_lpStack, 0, MEM_RELEASE)
    m_lpStack = 0
    Erase m_aCode
    Erase m_aLoaded
    Erase m_aFrames
    UnmapMemory
End Sub

Private Function pvAllocSlots(ByVal lCount As Long) As Long
    Dim lSlots          As Long
    Dim lpChunk         As LongPtr

    If lCount > m_lChunkFree Then
        lSlots = LNG_CHUNK_SLOTS
        If lCount > lSlots Then
            lSlots = lCount
        End If
        lpChunk = VirtualAlloc(0, lSlots * LNG_SLOT_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_READWRITE)
        m_cChunks.Add CLng(lpChunk)
        m_lChunkNext = lpChunk \ 4
        m_lChunkFree = lSlots
    End If
    pvAllocSlots = m_lChunkNext
    m_lChunkNext = m_lChunkNext + lCount * LNG_SLOT
    m_lChunkFree = m_lChunkFree - lCount
End Function

'--- loading

Private Sub pvLoadProcedure(ByVal lProcedure As Long, uProcedure As UcsProcedure)
    Dim lStart          As Long
    Dim lConstants      As Long
    Dim lIdx            As Long

    lStart = m_lCodeSize
    lConstants = pvAllocSlots(uProcedure.ConstantCount)
    For lIdx = 0 To uProcedure.ConstantCount - 1
        pvStoreConstant lConstants + lIdx * LNG_SLOT, uProcedure.Constants(lIdx)
    Next
    '--- one more, so that reading the operand of the last instruction stays inside
    Do While m_lCodeSize + uProcedure.CodeSize + 1 > UBound(m_aCode)
        ReDim Preserve m_aCode(0 To 2 * UBound(m_aCode) + 1) As Long
    Loop
    lIdx = 0
    Do While lIdx < uProcedure.CodeSize
        m_aCode(lStart + lIdx) = uProcedure.Code(lIdx)
        Select Case GetOpcodeOperand(uProcedure.Code(lIdx))
        Case ucsOpdNone
            lIdx = lIdx - 1
        Case ucsOpdConst
            m_aCode(lStart + lIdx + 1) = lConstants + uProcedure.Code(lIdx + 1) * LNG_SLOT
        Case ucsOpdSlot
            m_aCode(lStart + lIdx + 1) = uProcedure.Code(lIdx + 1) * LNG_SLOT
        Case ucsOpdGlobal
            m_aCode(lStart + lIdx + 1) = m_lGlobals + uProcedure.Code(lIdx + 1) * LNG_SLOT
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
        .MaxStack = uProcedure.MaxStack
        ReDim .StringSlots(0 To .LocalCount) As Long
        For lIdx = 0 To .LocalCount - 1
            If uProcedure.Locals(lIdx).DataType = ucsTypStr And Not uProcedure.Locals(lIdx).IsByRef Then
                If lIdx <> .ResultSlot Then
                    .StringSlots(.StringCount) = lIdx * LNG_SLOT
                    .StringCount = .StringCount + 1
                End If
            End If
        Next
    End With
End Sub

Private Sub pvStoreConstant(ByVal lTop As Long, vValue As Variant)
    Select Case VarType(vValue)
    Case vbSingle
        g_uMem.Singles(lTop) = vValue
    Case vbDouble
        g_uMem.Doubles(lTop \ 2) = vValue
    Case vbCurrency
        g_uMem.Currencies(lTop \ 2) = vValue
    Case vbDate
        g_uMem.Dates(lTop \ 2) = vValue
    Case vbString
        g_uMem.Strings(lTop) = vValue
        m_cStrings.Add lTop
    End Select
End Sub

'--- calls

Private Function pvEnterProcedure(ByVal lProcedure As Long, ByVal lReturn As Long, lPos As Long, lBase As Long, lTop As Long) As UcsErrorEnum
    Dim lSlot           As Long
    Dim lEnd            As Long

    With m_aLoaded(lProcedure)
        lSlot = lTop + LNG_SLOT
        lTop = lTop + (.LocalCount - .ParamCount) * LNG_SLOT
        If lTop + .MaxStack * LNG_SLOT >= m_lStackLimit Or m_lFrame = LNG_MAX_FRAMES Then
            pvEnterProcedure = ucsErrOutOfStack
            Exit Function
        End If
        If m_lFrame = UBound(m_aFrames) Then
            ReDim Preserve m_aFrames(0 To 2 * m_lFrame + 1) As UcsFrameType
        End If
        m_lFrame = m_lFrame + 1
        m_aFrames(m_lFrame).Procedure = lProcedure
        m_aFrames(m_lFrame).ReturnPosition = lReturn
        m_aFrames(m_lFrame).Base = lBase
        lEnd = lTop
        lBase = lSlot - .ParamCount * LNG_SLOT
        lPos = .CodeStart
    End With
    Do While lSlot <= lEnd
        g_uMem.Longs(lSlot) = 0
        g_uMem.Longs(lSlot + 1) = 0
        lSlot = lSlot + LNG_SLOT
    Loop
End Function

Private Sub pvLeaveProcedure(lPos As Long, lBase As Long, lTop As Long)
    Dim lIdx            As Long
    Dim lResult         As Long

    With m_aLoaded(m_aFrames(m_lFrame).Procedure)
        For lIdx = 0 To .StringCount - 1
            g_uMem.Strings(lBase + .StringSlots(lIdx)) = vbNullString
        Next
        lTop = lBase - LNG_SLOT
        If .ResultSlot >= 0 Then
            lTop = lBase
            lResult = lBase + .ResultSlot * LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lResult)
            g_uMem.Longs(lTop + 1) = g_uMem.Longs(lResult + 1)
        End If
    End With
    lPos = m_aFrames(m_lFrame).ReturnPosition
    lBase = m_aFrames(m_lFrame).Base
    m_lFrame = m_lFrame - 1
End Sub

'--- the interpreter

Private Function pvRun(ByVal lStart As Long) As Boolean
    Dim lTop            As Long
    Dim eError          As UcsErrorEnum
    Dim lPos            As Long
    Dim lBase           As Long
    Dim lOperand        As Long
    Dim eOpcode         As UcsOpcodeEnum
    Dim lLeft           As Long
    Dim lRight          As Long
    Dim dblResult       As Double
    Dim bEnded          As Boolean

    lTop = m_lpStack \ 4 - LNG_SLOT
    eError = pvEnterProcedure(lStart, -1, lPos, lBase, lTop)
    Do While eError = ucsErrNone
        eOpcode = m_aCode(lPos)
        lOperand = m_aCode(lPos + 1)
        Select Case eOpcode
        '--- flow
        Case ucsOpcNop, ucsOpcStmt
            lPos = lPos + 1
        Case ucsOpcJump
            lPos = lOperand
        Case ucsOpcJumpIf
            If g_uMem.Ints(lTop * 2) <> 0 Then
                lPos = lOperand
            Else
                lPos = lPos + 2
            End If
            lTop = lTop - LNG_SLOT
        Case ucsOpcJumpIfNot
            If g_uMem.Ints(lTop * 2) = 0 Then
                lPos = lOperand
            Else
                lPos = lPos + 2
            End If
            lTop = lTop - LNG_SLOT
        Case ucsOpcCall
            eError = pvEnterProcedure(lOperand, lPos + 2, lPos, lBase, lTop)
        Case ucsOpcRet
            pvLeaveProcedure lPos, lBase, lTop
            If m_lFrame = 0 Then
                Exit Do
            End If
        Case ucsOpcEnd
            bEnded = True
            Exit Do
        Case ucsOpcCallBuiltin
            eError = pvCallBuiltin(lOperand, lTop)
            If eError = ucsErrNone Then
                lPos = lPos + 2
            End If
        '--- addresses
        Case ucsOpcPushLocalRef
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = (lBase + lOperand) * 4
            lPos = lPos + 2
        Case ucsOpcPushGlobalRef
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = lOperand * 4
            lPos = lPos + 2
        Case ucsOpcPushParamRef
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = g_uMem.Longs(lBase + lOperand)
            lPos = lPos + 2
        '--- constants and variables of up to 4 bytes
        Case ucsOpcPushBool, ucsOpcPushByte, ucsOpcPushInt, ucsOpcPushLong
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = lOperand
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
        Case ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate, ucsOpcLoadGlobalDbl, ucsOpcLoadGlobalCur, ucsOpcLoadGlobalDate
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
            g_uMem.Longs(lTop) = 0
            g_uMem.Strings(lTop) = g_uMem.Strings(lOperand)
            lPos = lPos + 2
        Case ucsOpcLoadLocalStr
            lTop = lTop + LNG_SLOT
            g_uMem.Longs(lTop) = 0
            g_uMem.Strings(lTop) = g_uMem.Strings(lBase + lOperand)
            lPos = lPos + 2
        Case ucsOpcStoreLocalStr
            g_uMem.Strings(lBase + lOperand) = vbNullString
            g_uMem.Longs(lBase + lOperand) = g_uMem.Longs(lTop)
            lTop = lTop - LNG_SLOT
            lPos = lPos + 2
        Case ucsOpcStoreGlobalStr
            g_uMem.Strings(lOperand) = vbNullString
            g_uMem.Longs(lOperand) = g_uMem.Longs(lTop)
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
        '--- Long
        Case ucsOpcAddLong
            lLeft = g_uMem.Longs(lTop - LNG_SLOT)
            lRight = g_uMem.Longs(lTop)
            If lRight >= 0 Then
                If lLeft > &H7FFFFFFF - lRight Then
                    eError = ucsErrOverflow
                End If
            ElseIf lLeft < &H80000000 - lRight Then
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
                If lLeft < &H80000000 + lRight Then
                    eError = ucsErrOverflow
                End If
            ElseIf lLeft > &H7FFFFFFF + lRight Then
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
        Case Else
            eError = pvExecuteOther(eOpcode, lOperand, lBase, lTop, lPos)
        End Select
    Loop
    m_uFault.Number = eError
    If m_lFrame > 0 Then
        m_uFault.Procedure = m_aFrames(m_lFrame).Procedure
        m_uFault.Position = lPos - m_aLoaded(m_uFault.Procedure).CodeStart
        Do While m_lFrame > 0
            pvLeaveProcedure lPos, lBase, lTop
        Loop
    End If
    pvRun = (eError = ucsErrNone And Not bEnded)
End Function

'--- the less frequent instructions, decoded by family and type
Private Function pvExecuteOther(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lBase As Long, lTop As Long, lPos As Long) As UcsErrorEnum
    Dim eFamily         As UcsOpcodeEnum
    Dim eType           As UcsDataTypeEnum
    Dim eError          As UcsErrorEnum

    eFamily = eOpcode And &HFF0
    eType = eOpcode And &HF
    Select Case eFamily
    Case ucsOpcPopLong And &HFF0
        lTop = lTop - LNG_SLOT
        lPos = lPos + 1
    Case ucsOpcLoadRefLong And &HFF0
        lTop = lTop + LNG_SLOT
        pvLoadValue eType, g_uMem.Longs(lBase + lOperand), lTop
        lPos = lPos + 2
    Case ucsOpcStoreRefLong And &HFF0
        pvStoreValue eType, g_uMem.Longs(lBase + lOperand), lTop
        lTop = lTop - LNG_SLOT
        lPos = lPos + 2
    Case ucsOpcConvLong And &HFF0
        eError = ConvertSlot(lOperand, eType, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 2
        End If
    Case ucsOpcNegLong And &HFF0
        eError = NegateSlot(eType, lTop)
        If eError = ucsErrNone Then
            lPos = lPos + 1
        End If
    Case ucsOpcNotLong And &HFF0
        g_uMem.Longs(lTop) = Not g_uMem.Longs(lTop)
        lPos = lPos + 1
    Case ucsOpcAndLong And &HFF0
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) And g_uMem.Longs(lTop + LNG_SLOT)
        lPos = lPos + 1
    Case ucsOpcOrLong And &HFF0
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Or g_uMem.Longs(lTop + LNG_SLOT)
        lPos = lPos + 1
    Case ucsOpcXorLong And &HFF0
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Xor g_uMem.Longs(lTop + LNG_SLOT)
        lPos = lPos + 1
    Case ucsOpcEqvLong And &HFF0
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Eqv g_uMem.Longs(lTop + LNG_SLOT)
        lPos = lPos + 1
    Case ucsOpcImpLong And &HFF0
        lTop = lTop - LNG_SLOT
        g_uMem.Longs(lTop) = g_uMem.Longs(lTop) Imp g_uMem.Longs(lTop + LNG_SLOT)
        lPos = lPos + 1
    Case ucsOpcEqLong And &HFF0, ucsOpcNeLong And &HFF0, ucsOpcLtLong And &HFF0, ucsOpcLeLong And &HFF0, ucsOpcGtLong And &HFF0, ucsOpcGeLong And &HFF0
        pvCompare eFamily, eType, lTop
        lPos = lPos + 1
    Case Else
        eError = CalculateSlots(eFamily, eType, lTop - LNG_SLOT, lTop)
        If eError = ucsErrNone Then
            lTop = lTop - LNG_SLOT
            lPos = lPos + 1
        End If
    End Select
    pvExecuteOther = eError
End Function

Private Sub pvCompare(ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, lTop As Long)
    Dim lOrder          As Long
    Dim bResult         As Boolean

    lTop = lTop - LNG_SLOT
    lOrder = CompareSlots(eType, lTop, lTop + LNG_SLOT)
    If eType = ucsTypStr Then
        g_uMem.Strings(lTop) = vbNullString
        g_uMem.Strings(lTop + LNG_SLOT) = vbNullString
    End If
    Select Case eFamily
    Case ucsOpcEqLong And &HFF0
        bResult = (lOrder = 0)
    Case ucsOpcNeLong And &HFF0
        bResult = (lOrder <> 0)
    Case ucsOpcLtLong And &HFF0
        bResult = (lOrder < 0)
    Case ucsOpcLeLong And &HFF0
        bResult = (lOrder <= 0)
    Case ucsOpcGtLong And &HFF0
        bResult = (lOrder > 0)
    Case ucsOpcGeLong And &HFF0
        bResult = (lOrder >= 0)
    End Select
    g_uMem.Longs(lTop) = bResult
End Sub

Private Sub pvLoadValue(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal lTop As Long)
    Select Case eType
    Case ucsTypByte
        g_uMem.Bytes(lTop * 4) = g_uMem.Bytes(lpValue)
    Case ucsTypBool, ucsTypInt
        g_uMem.Ints(lTop * 2) = g_uMem.Ints(lpValue \ 2)
    Case ucsTypLong, ucsTypSng
        g_uMem.Longs(lTop) = g_uMem.Longs(lpValue \ 4)
    Case ucsTypStr
        g_uMem.Longs(lTop) = 0
        g_uMem.Strings(lTop) = g_uMem.Strings(lpValue \ 4)
    Case Else
        g_uMem.Longs(lTop) = g_uMem.Longs(lpValue \ 4)
        g_uMem.Longs(lTop + 1) = g_uMem.Longs(lpValue \ 4 + 1)
    End Select
End Sub

Private Sub pvStoreValue(ByVal eType As UcsDataTypeEnum, ByVal lpValue As LongPtr, ByVal lTop As Long)
    Select Case eType
    Case ucsTypByte
        g_uMem.Bytes(lpValue) = g_uMem.Bytes(lTop * 4)
    Case ucsTypBool, ucsTypInt
        g_uMem.Ints(lpValue \ 2) = g_uMem.Ints(lTop * 2)
    Case ucsTypLong, ucsTypSng
        g_uMem.Longs(lpValue \ 4) = g_uMem.Longs(lTop)
    Case ucsTypStr
        g_uMem.Strings(lpValue \ 4) = vbNullString
        g_uMem.Longs(lpValue \ 4) = g_uMem.Longs(lTop)
    Case Else
        g_uMem.Longs(lpValue \ 4) = g_uMem.Longs(lTop)
        g_uMem.Longs(lpValue \ 4 + 1) = g_uMem.Longs(lTop + 1)
    End Select
End Sub

Private Function pvCallBuiltin(ByVal eBuiltin As UcsBuiltinEnum, lTop As Long) As UcsErrorEnum
    Dim sText           As String

    Select Case eBuiltin
    Case ucsBltConsoleReadLine
        If Not ReadInputLine(sText) Then
            pvCallBuiltin = ucsErrPastEndOfFile
            Exit Function
        End If
        lTop = lTop + LNG_SLOT
        g_uMem.Longs(lTop) = 0
        g_uMem.Strings(lTop) = sText
    Case Else
        sText = g_uMem.Strings(lTop)
        g_uMem.Strings(lTop) = vbNullString
        lTop = lTop - LNG_SLOT
        Select Case eBuiltin
        Case ucsBltConsoleWrite
            WriteOutput sText
        Case ucsBltConsoleWriteLine
            WriteOutput sText & vbCrLf
        Case ucsBltConsoleWriteError
            WriteErrorOutput sText & vbCrLf
        End Select
    End Select
End Function
