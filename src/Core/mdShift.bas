Attribute VB_Name = "mdShift"
'=========================================================================
'
' VeryBasic
'
' Finds the functions of a program that shift or rotate a whole number, or
' swap its bytes, for machine code that uses an instruction of the processor.
' VB6 has no such operators, so they are calculations with powers of two.
' A function runs here with bits that are not known, for each count of a shift
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsShiftEnum
    ucsShfNone
    ucsShfRotateLeft
    ucsShfRotateRight
    ucsShfLeft
    ucsShfRight
    ucsShfRightSigned
    ucsShfSwapBytes
End Enum

'--- what a variable of a module has to contain: the sign bit, in element I of an array 2 ^ I or 2 ^ (I + 1) - 1
Public Enum UcsTableEnum
    ucsTblNone
    ucsTblSign
    ucsTblPowers
    ucsTblMasks
End Enum

'--- CountParam is negative when the count is always First. The function is right for counts from First to Last
Public Type UcsShiftType
    Kind                As UcsShiftEnum
    ValueParam          As Long
    CountParam          As Long
    First               As Long
    Last                As Long
    Globals()           As Long
    GlobalCount         As Long
End Type

'--- Used is the number of elements that have to be right
Public Type UcsTableType
    Kind                As UcsTableEnum
    Used                As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_TOP                   As Long = 64
Private Const LNG_MAX_CODE              As Long = 600
Private Const LNG_MAX_STEPS             As Long = 1500
Private Const LNG_MAX_CHOICES           As Long = 4
Private Const LNG_MAX_CALLS             As Long = 3
Private Const LNG_MAX_TABLES            As Long = 4
Private Const LNG_MAX_VALUES            As Long = 64
Private Const LNG_EXACT_DOUBLE          As Long = 54
'--- bits
Private Const LNG_BIT_VALUE             As Long = 2
Private Const LNG_BIT_UNKNOWN           As Long = -1

'--- program
Private m_bUnchecked                As Boolean
Private m_aTables()                 As UcsTableType
'--- the values of a function
Private m_aStack()                  As UcsBitsType
Private m_lDepth                    As Long
Private m_aLocals()                 As UcsBitsType
Private m_lLocals                   As Long
Private m_lSteps                    As Long
Private m_lCalls                    As Long
'--- what it assumes
Private m_aGuesses()                As UcsGuessType
Private m_lGuesses                  As Long
Private m_aChoices(0 To LNG_MAX_CHOICES) As UcsChoiceType
Private m_lChoices                  As Long
Private m_lNewChoice                As Long

Private Enum UcsPlaceEnum
    ucsPlcNumber
    ucsPlcObject
    ucsPlcTable
    ucsPlcElement
End Enum

'--- a whole number with its sign in all bits above it. A bit is 0, 1, LNG_BIT_VALUE + 2 * N for bit N of the argument or one more
'--- than this for the opposite, so Xor 1 is Not
Private Type UcsBitsType
    Place               As UcsPlaceEnum
    Variable            As Long
    Element             As Long
    Bits(0 To LNG_TOP)  As Long
End Type

Private Type UcsGuessType
    Variable            As Long
    Kind                As UcsTableEnum
    Used                As Long
End Type

Private Type UcsChoiceType
    Bit                 As Long
    IsSet               As Boolean
End Type

'=========================================================================
' Functions
'=========================================================================

'--- an element of Shifts for each procedure and of Tables for each variable of a module, if something else than this
'--- module knows changes it then no function needs it
Public Function FindShifts(uProgram As UcsProgram, aShifts() As UcsShiftType, aTables() As UcsTableType, Optional ByVal Unchecked As Boolean, Optional ByVal HasTables As Boolean) As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim bOther          As Boolean

    m_bUnchecked = Unchecked
    ReDim aShifts(0 To uProgram.ProcedureCount) As UcsShiftType
    ReDim m_aTables(0 To uProgram.GlobalCount) As UcsTableType
    ReDim m_aStack(0 To LNG_MAX_VALUES) As UcsBitsType
    ReDim m_aLocals(0 To LNG_MAX_VALUES) As UcsBitsType
    ReDim m_aGuesses(0 To LNG_MAX_TABLES) As UcsGuessType
    For lIdx = 1 To uProgram.ProcedureCount
        If pvIsCandidate(uProgram, uProgram.Procedures(lIdx)) Then
            pvFindShift uProgram, lIdx, aShifts(lIdx)
        End If
    Next
    pvCheckTables uProgram
    If Not HasTables Then
        ReDim m_aTables(0 To uProgram.GlobalCount) As UcsTableType
    End If
    For lIdx = 1 To uProgram.ProcedureCount
        bOther = False
        For lJdx = 0 To aShifts(lIdx).GlobalCount - 1
            bOther = bOther Or (m_aTables(aShifts(lIdx).Globals(lJdx)).Kind = ucsTblNone)
        Next
        If bOther Then
            aShifts(lIdx).Kind = ucsShfNone
        End If
        FindShifts = FindShifts - (aShifts(lIdx).Kind <> ucsShfNone)
    Next
    aTables = m_aTables
    Erase m_aTables
    Erase m_aStack
    Erase m_aLocals
End Function

Private Function pvIsCandidate(uProgram As UcsProgram, uProcedure As UcsProcedure) As Boolean
    Dim eType           As UcsDataTypeEnum

    If uProcedure.ResultSlot >= 0 And uProcedure.ParamCount >= 1 And uProcedure.ParamCount <= 3 And uProcedure.CodeSize > 0 And uProcedure.CodeSize <= LNG_MAX_CODE Then
        eType = uProcedure.Locals(uProcedure.ResultSlot).DataType
        If eType = ucsTypLong Or eType = ucsTypPtr Then
            pvIsCandidate = pvHasValue(uProcedure, 0, eType)
            If uProcedure.ParamCount > 1 Then
                pvIsCandidate = pvIsCandidate Or pvHasValue(uProcedure, 1, eType)
            End If
        End If
    End If
End Function

Private Function pvHasValue(uProcedure As UcsProcedure, ByVal lParam As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    pvHasValue = (uProcedure.Locals(lParam).DataType = eType)
End Function

Private Function pvIsCount(uProcedure As UcsProcedure, ByVal lParam As Long) As Boolean
    pvIsCount = (uProcedure.Locals(lParam).DataType = ucsTypLong Or uProcedure.Locals(lParam).DataType = ucsTypInt Or uProcedure.Locals(lParam).DataType = ucsTypByte)
End Function

'--- the first parameter of a method is the object
Private Sub pvFindShift(uProgram As UcsProgram, ByVal lProcedure As Long, uShift As UcsShiftType)
    Dim lFirst          As Long
    Dim eType           As UcsDataTypeEnum

    With uProgram.Procedures(lProcedure)
        eType = .Locals(.ResultSlot).DataType
        If GetTypeKind(uProgram.Types, .Locals(0).DataType) = ucsKndClass And Not .Locals(0).IsByRef Then
            lFirst = 1
        End If
        Select Case .ParamCount - lFirst
        Case 1
            If pvHasValue(uProgram.Procedures(lProcedure), lFirst, eType) Then
                pvTryTables uProgram, lProcedure, lFirst, -1, uShift
            End If
        Case 2
            If pvHasValue(uProgram.Procedures(lProcedure), lFirst, eType) And pvIsCount(uProgram.Procedures(lProcedure), lFirst + 1) Then
                pvTryTables uProgram, lProcedure, lFirst, lFirst + 1, uShift
            End If
            If uShift.Kind = ucsShfNone And pvHasValue(uProgram.Procedures(lProcedure), lFirst + 1, eType) And pvIsCount(uProgram.Procedures(lProcedure), lFirst) Then
                pvTryTables uProgram, lProcedure, lFirst + 1, lFirst, uShift
            End If
        End Select
    End With
End Sub

'--- the first run finds the tables. They have powers of two or masks, all combinations are possible
Private Sub pvTryTables(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lValue As Long, ByVal lCount As Long, uShift As UcsShiftType)
    Dim lCode           As Long
    Dim lIdx            As Long
    Dim lArrays         As Long
    Dim lTop            As Long
    Dim uResult         As UcsBitsType

    m_lGuesses = 0
    lTop = pvGetWidth(uProgram.Procedures(lProcedure).Locals(lValue).DataType)
    Do
        lArrays = 0
        For lIdx = 0 To m_lGuesses - 1
            If m_aGuesses(lIdx).Kind <> ucsTblSign Then
                m_aGuesses(lIdx).Kind = IIf((lCode And 2 ^ lArrays) <> 0, ucsTblMasks, ucsTblPowers)
                lArrays = lArrays + 1
            End If
            m_aGuesses(lIdx).Used = 0
        Next
        m_lChoices = 0
        If lCode >= 2 ^ lArrays And lCode > 0 Then
            Exit Do
        End If
        If pvSolve(uProgram, lProcedure, lValue, lCount, lTop \ 2, 0, uResult) Then
            pvTryCounts uProgram, lProcedure, lValue, lCount, lTop, uShift
            If uShift.Kind <> ucsShfNone Then
                If pvKeepTables() Then
                    uShift.GlobalCount = m_lGuesses
                    ReDim uShift.Globals(0 To m_lGuesses) As Long
                    For lIdx = 0 To m_lGuesses - 1
                        uShift.Globals(lIdx) = m_aGuesses(lIdx).Variable
                    Next
                Else
                    uShift.Kind = ucsShfNone
                End If
                Exit Do
            End If
        End If
        lCode = lCode + 1
    Loop While m_lGuesses > 0
End Sub

'--- False if another function needs other values in the same table
Private Function pvKeepTables() As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To m_lGuesses - 1
        With m_aTables(m_aGuesses(lIdx).Variable)
            If .Kind <> ucsTblNone And .Kind <> m_aGuesses(lIdx).Kind Then
                Exit Function
            End If
        End With
    Next
    For lIdx = 0 To m_lGuesses - 1
        With m_aTables(m_aGuesses(lIdx).Variable)
            .Kind = m_aGuesses(lIdx).Kind
            If .Used < m_aGuesses(lIdx).Used Then
                .Used = m_aGuesses(lIdx).Used
            End If
        End With
    Next
    pvKeepTables = True
End Function

'--- finds the operation that is right for most of the counts, one after the other
Private Sub pvTryCounts(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lValue As Long, ByVal lCount As Long, ByVal lTop As Long, uShift As UcsShiftType)
    Dim aRight()        As Boolean
    Dim uResult         As UcsBitsType
    Dim lIdx            As Long
    Dim eKind           As UcsShiftEnum
    Dim lFirst          As Long
    Dim lBest           As Long

    uShift.ValueParam = lValue
    uShift.CountParam = lCount
    If lCount < 0 Then
        If pvSolve(uProgram, lProcedure, lValue, lCount, 0, 0, uResult) Then
            For eKind = ucsShfRotateLeft To ucsShfSwapBytes
                For lIdx = 1 To lTop - 1
                    If pvIsShift(uResult, eKind, lIdx, lTop) Then
                        uShift.Kind = eKind
                        uShift.First = lIdx
                        uShift.Last = lIdx
                        Exit Sub
                    End If
                Next
            Next
        End If
        Exit Sub
    End If
    ReDim aRight(ucsShfRotateLeft To ucsShfRightSigned, 0 To lTop) As Boolean
    For lIdx = 0 To lTop - 1
        If pvSolve(uProgram, lProcedure, lValue, lCount, lIdx, 0, uResult) Then
            For eKind = ucsShfRotateLeft To ucsShfRightSigned
                aRight(eKind, lIdx) = pvIsShift(uResult, eKind, lIdx, lTop)
            Next
        End If
    Next
    For eKind = ucsShfRotateLeft To ucsShfRightSigned
        lFirst = 0
        For lIdx = 0 To lTop
            If Not aRight(eKind, lIdx) Then
                If lIdx - lFirst > lBest Then
                    lBest = lIdx - lFirst
                    uShift.Kind = eKind
                    uShift.First = lFirst
                    uShift.Last = lIdx - 1
                End If
                lFirst = lIdx + 1
            End If
        Next
    Next
    If lBest < lTop \ 2 Then
        uShift.Kind = ucsShfNone
    End If
End Sub

Private Function pvIsShift(uResult As UcsBitsType, ByVal eKind As UcsShiftEnum, ByVal lCount As Long, ByVal lTop As Long) As Boolean
    Dim lIdx            As Long
    Dim lFrom           As Long
    Dim lBit            As Long

    For lIdx = 0 To lTop - 1
        Select Case eKind
        Case ucsShfRotateLeft
            lFrom = (lIdx - lCount + lTop) Mod lTop
        Case ucsShfRotateRight
            lFrom = (lIdx + lCount) Mod lTop
        Case ucsShfLeft
            lFrom = lIdx - lCount
        Case ucsShfRight
            lFrom = lIdx + lCount
        Case ucsShfRightSigned
            lFrom = IIf(lIdx + lCount < lTop, lIdx + lCount, lTop - 1)
        Case ucsShfSwapBytes
            lFrom = lTop - 8 - (lIdx And Not 7) + (lIdx And 7)
        End Select
        lBit = 0
        If lFrom >= 0 And lFrom < lTop Then
            lBit = LNG_BIT_VALUE + 2 * lFrom
        End If
        If uResult.Bits(lIdx) <> lBit Then
            Exit Function
        End If
    Next
    pvIsShift = True
End Function

'--- a condition that depends on one bit of the argument has both results, and each bit of them has to be a bit again
Private Function pvSolve(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lValue As Long, ByVal lCount As Long, ByVal lNumber As Long, ByVal lLevel As Long, uResult As UcsBitsType) As Boolean
    Dim lBit            As Long
    Dim uOther          As UcsBitsType

    m_lChoices = lLevel
    If pvStart(uProgram, lProcedure, lValue, lCount, lNumber, uResult) Then
        pvSolve = True
    ElseIf m_lNewChoice > 0 And lLevel < LNG_MAX_CHOICES Then
        lBit = m_lNewChoice
        m_aChoices(lLevel).Bit = lBit
        m_aChoices(lLevel).IsSet = True
        If pvSolve(uProgram, lProcedure, lValue, lCount, lNumber, lLevel + 1, uResult) Then
            m_aChoices(lLevel).Bit = lBit
            m_aChoices(lLevel).IsSet = False
            If pvSolve(uProgram, lProcedure, lValue, lCount, lNumber, lLevel + 1, uOther) Then
                pvSolve = pvMergeBits(lBit, uResult, uOther)
            End If
        End If
    End If
End Function

Private Function pvMergeBits(ByVal lBit As Long, uSet As UcsBitsType, uClear As UcsBitsType) As Boolean
    Dim lIdx            As Long
    Dim lFirst          As Long
    Dim lSecond         As Long

    For lIdx = 0 To LNG_TOP
        lFirst = uSet.Bits(lIdx)
        lSecond = uClear.Bits(lIdx)
        If (lFirst Or 1) = (lBit Or 1) Then
            lFirst = -(lFirst = lBit)
        End If
        If (lSecond Or 1) = (lBit Or 1) Then
            lSecond = -(lSecond <> lBit)
        End If
        If lFirst = lSecond Then
            uSet.Bits(lIdx) = lFirst
        ElseIf lFirst = 1 And lSecond = 0 Then
            uSet.Bits(lIdx) = lBit
        ElseIf lFirst = 0 And lSecond = 1 Then
            uSet.Bits(lIdx) = lBit Xor 1
        Else
            Exit Function
        End If
    Next
    pvMergeBits = True
End Function

'--- one run of the function. False if its result is not known, m_lNewChoice is then the bit that it depends on
Private Function pvStart(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lValue As Long, ByVal lCount As Long, ByVal lNumber As Long, uResult As UcsBitsType) As Boolean
    Dim lIdx            As Long
    Dim lTop            As Long
    Dim lBit            As Long

    m_lDepth = 0
    m_lLocals = 0
    m_lSteps = 0
    m_lCalls = 0
    m_lNewChoice = 0
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            pvPushLong 0
            If lIdx = lValue Then
                lTop = pvGetWidth(.Locals(lIdx).DataType) - 1
                For lBit = 0 To LNG_TOP
                    m_aStack(m_lDepth - 1).Bits(lBit) = pvGetChosen(LNG_BIT_VALUE + 2 * IIf(lBit < lTop, lBit, lTop))
                Next
            ElseIf lIdx = lCount Then
                m_lDepth = m_lDepth - 1
                pvPushLong lNumber
            Else
                m_aStack(m_lDepth - 1).Place = ucsPlcObject
            End If
        Next
    End With
    If pvRun(uProgram, lProcedure) Then
        uResult = m_aStack(0)
        pvStart = True
    End If
End Function

'--- the arguments on the stack are replaced by the result
Private Function pvRun(uProgram As UcsProgram, ByVal lProcedure As Long) As Boolean
    Dim lBase           As Long
    Dim lPos            As Long
    Dim lNext           As Long
    Dim lIdx            As Long

    With uProgram.Procedures(lProcedure)
        If .ParamCount > m_lDepth Or .ResultSlot < 0 Or .CodeSize = 0 Or .CodeSize > LNG_MAX_CODE Or m_lCalls >= LNG_MAX_CALLS Or m_lLocals + .LocalCount > LNG_MAX_VALUES Then
            Exit Function
        End If
        m_lCalls = m_lCalls + 1
        lBase = m_lLocals
        m_lLocals = m_lLocals + .LocalCount
        For lIdx = .LocalCount - 1 To 0 Step -1
            If lIdx >= .ParamCount Then
                pvSetLong m_aLocals(lBase + lIdx), 0
            Else
                m_lDepth = m_lDepth - 1
                m_aLocals(lBase + lIdx) = m_aStack(m_lDepth)
            End If
        Next
        Do While .Code(lPos) <> ucsOpcRet
            m_lSteps = m_lSteps + 1
            lNext = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            If m_lSteps > LNG_MAX_STEPS Or m_lDepth > LNG_MAX_VALUES - 4 Then
                Exit Function
            End If
            Select Case .Code(lPos)
            Case ucsOpcNop, ucsOpcStmt
                '--- nothing
            Case ucsOpcJump
                lNext = .Code(lPos + 1)
            Case ucsOpcJumpIf, ucsOpcJumpIfNot
                m_lDepth = m_lDepth - 1
                Select Case pvChoose(m_aStack(m_lDepth).Bits(0))
                Case LNG_BIT_UNKNOWN
                    Exit Function
                Case 1
                    If .Code(lPos) = ucsOpcJumpIf Then
                        lNext = .Code(lPos + 1)
                    End If
                Case Else
                    If .Code(lPos) = ucsOpcJumpIfNot Then
                        lNext = .Code(lPos + 1)
                    End If
                End Select
            Case ucsOpcCall, ucsOpcCallMethod
                If Not pvRun(uProgram, .Code(lPos + 1)) Then
                    Exit Function
                End If
            Case Else
                If Not pvExecute(uProgram, uProgram.Procedures(lProcedure), lPos, lBase) Then
                    Exit Function
                End If
            End Select
            lPos = lNext
        Loop
        m_aStack(m_lDepth) = m_aLocals(lBase + .ResultSlot)
        m_lDepth = m_lDepth + 1
        m_lLocals = lBase
        m_lCalls = m_lCalls - 1
    End With
    pvRun = True
End Function

'--- the value of a condition. One that is not known is the next to choose
Private Function pvChoose(ByVal lBit As Long) As Long
    pvChoose = pvGetChosen(lBit)
    If pvChoose > 1 Then
        m_lNewChoice = lBit
        pvChoose = LNG_BIT_UNKNOWN
    End If
End Function

'--- a bit of the argument has a value when a condition before this one has used it
Private Function pvGetChosen(ByVal lBit As Long) As Long
    Dim lIdx            As Long

    pvGetChosen = lBit
    If lBit > 1 Then
        For lIdx = 0 To m_lChoices - 1
            If (m_aChoices(lIdx).Bit Or 1) = (lBit Or 1) Then
                pvGetChosen = -(m_aChoices(lIdx).IsSet = (m_aChoices(lIdx).Bit = lBit))
                Exit For
            End If
        Next
    End If
End Function

Private Function pvExecute(uProgram As UcsProgram, uProcedure As UcsProcedure, ByVal lPos As Long, ByVal lBase As Long) As Boolean
    Dim eOpcode         As UcsOpcodeEnum
    Dim lOperand        As Long
    Dim eType           As UcsDataTypeEnum
    Dim lLow            As Long
    Dim lHigh           As Long

    eOpcode = uProcedure.Code(lPos)
    eType = eOpcode And LNG_OPCODE_TYPE
    If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
        lOperand = uProcedure.Code(lPos + 1)
    End If
    Select Case eOpcode
    Case ucsOpcPushGlobalRef
        If pvIsTable(uProgram, lOperand) Then
            pvPushLong 0
            m_aStack(m_lDepth - 1).Place = ucsPlcTable
            m_aStack(m_lDepth - 1).Variable = lOperand
            pvExecute = True
        End If
        Exit Function
    Case ucsOpcElementRef, ucsOpcFixedRef
        pvExecute = pvFindElement(uProgram)
        Exit Function
    Case ucsOpcPushWide
        GetWideParts uProcedure.Constants(lOperand), lLow, lHigh
        pvPushLong lHigh
        pvMoveBits m_aStack(m_lDepth - 1), 32
        pvSetLow m_aStack(m_lDepth - 1), lLow
        pvExecute = True
        Exit Function
    Case ucsOpcPushDbl
        If uProcedure.Constants(lOperand) = Int(uProcedure.Constants(lOperand)) And Abs(uProcedure.Constants(lOperand)) < 2 ^ 31 Then
            pvPushLong CLng(uProcedure.Constants(lOperand))
            pvExecute = True
        End If
        Exit Function
    Case ucsOpcLoadLocalObj
        If m_aLocals(lBase + lOperand).Place = ucsPlcObject Then
            m_aStack(m_lDepth) = m_aLocals(lBase + lOperand)
            m_lDepth = m_lDepth + 1
            pvExecute = True
        End If
        Exit Function
    End Select
    If eType > ucsTypPtr And eType <> ucsTypDbl Then
        Exit Function
    End If
    Select Case eOpcode And LNG_OPCODE_FAMILY
    Case ucsOpcPushLong And LNG_OPCODE_FAMILY
        pvPushLong lOperand
        pvExecute = True
    Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY, ucsOpcLoadRefLong And LNG_OPCODE_FAMILY
        If m_aLocals(lBase + lOperand).Place = ucsPlcNumber Then
            m_aStack(m_lDepth) = m_aLocals(lBase + lOperand)
            m_lDepth = m_lDepth + 1
            pvExecute = True
        End If
    Case ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY
        m_lDepth = m_lDepth - 1
        m_aLocals(lBase + lOperand) = m_aStack(m_lDepth)
        pvExecute = (m_aStack(m_lDepth).Place = ucsPlcNumber)
    Case ucsOpcLoadGlobalLong And LNG_OPCODE_FAMILY
        If eType = ucsTypLong Or eType = ucsTypPtr Then
            If pvFindGuess(lOperand, ucsTblSign, 1) > 0 Then
                pvPushLong &H80000000
                If eType = ucsTypPtr Then
                    pvMoveBits m_aStack(m_lDepth - 1), 32
                End If
                pvExecute = True
            End If
        End If
    Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY
        pvExecute = pvLoadElement(pvGetWidth(eType))
    Case ucsOpcPopLong And LNG_OPCODE_FAMILY
        m_lDepth = m_lDepth - 1
        pvExecute = True
    Case ucsOpcConvLong And LNG_OPCODE_FAMILY
        If (lOperand <= ucsTypPtr Or lOperand = ucsTypDbl) And m_aStack(m_lDepth - 1).Place = ucsPlcNumber Then
            If eType = ucsTypBool Then
                pvExecute = pvFillBits(m_aStack(m_lDepth - 1), pvGetNotZero(m_aStack(m_lDepth - 1)))
            Else
                pvExecute = pvFitBits(m_aStack(m_lDepth - 1), eType, IsStrict:=(lOperand = ucsTypDbl))
            End If
        End If
    Case ucsOpcNegLong And LNG_OPCODE_FAMILY
        m_aStack(m_lDepth) = m_aStack(m_lDepth - 1)
        pvSetLong m_aStack(m_lDepth - 1), 0
        If pvSubtract(m_aStack(m_lDepth - 1), m_aStack(m_lDepth)) Then
            pvExecute = pvFitBits(m_aStack(m_lDepth - 1), eType)
        End If
    Case ucsOpcNotLong And LNG_OPCODE_FAMILY
        For lLow = 0 To IIf(eType = ucsTypByte, 7, LNG_TOP)
            m_aStack(m_lDepth - 1).Bits(lLow) = m_aStack(m_lDepth - 1).Bits(lLow) Xor 1
        Next
        pvExecute = True
    Case Else
        If m_lDepth >= 2 Then
            m_lDepth = m_lDepth - 1
            If m_aStack(m_lDepth).Place = ucsPlcNumber And m_aStack(m_lDepth - 1).Place = ucsPlcNumber Then
                pvExecute = pvCalculate(eOpcode And LNG_OPCODE_FAMILY, eType, m_aStack(m_lDepth - 1), m_aStack(m_lDepth))
            End If
        End If
    End Select
End Function

'--- an array with one dimension and fixed bounds in a module
Private Function pvIsTable(uProgram As UcsProgram, ByVal lVariable As Long) As Boolean
    Dim eType           As UcsDataTypeEnum

    eType = uProgram.Globals(lVariable).DataType
    If GetTypeKind(uProgram.Types, eType) = ucsKndArray Then
        With uProgram.Types(eType)
            If .DimCount = 1 Then
                pvIsTable = (.ElementType = ucsTypLong Or .ElementType = ucsTypPtr) And .Bounds(0) = 0 And .Bounds(1) < LNG_TOP
            End If
        End With
    End If
End Function

Private Function pvFindElement(uProgram As UcsProgram) As Boolean
    Dim lIndex          As Long

    If m_lDepth < 2 Then
        Exit Function
    End If
    m_lDepth = m_lDepth - 1
    If m_aStack(m_lDepth).Place = ucsPlcNumber And m_aStack(m_lDepth - 1).Place = ucsPlcTable Then
        lIndex = pvGetNumber(m_aStack(m_lDepth))
        With uProgram.Types(uProgram.Globals(m_aStack(m_lDepth - 1).Variable).DataType)
            If lIndex >= 0 And lIndex <= .Bounds(1) Then
                m_aStack(m_lDepth - 1).Place = ucsPlcElement
                m_aStack(m_lDepth - 1).Element = lIndex
                pvFindElement = True
            End If
        End With
    End If
End Function

Private Function pvLoadElement(ByVal lWidth As Long) As Boolean
    Dim lIndex          As Long
    Dim lIdx            As Long

    With m_aStack(m_lDepth - 1)
        If .Place = ucsPlcElement And .Element < lWidth Then
            lIndex = .Element
            Select Case pvFindGuess(.Variable, ucsTblPowers, lIndex + 1)
            Case ucsTblPowers
                pvSetLong m_aStack(m_lDepth - 1), 1
                pvMoveBits m_aStack(m_lDepth - 1), lIndex
                pvLoadElement = True
            Case ucsTblMasks
                pvSetLong m_aStack(m_lDepth - 1), -1
                For lIdx = lIndex + 1 To LNG_TOP
                    .Bits(lIdx) = 0
                Next
                pvLoadElement = True
            End Select
            For lIdx = lWidth To LNG_TOP
                .Bits(lIdx) = .Bits(lWidth - 1)
            Next
        End If
    End With
End Function

'--- what the variable contains when the function is a shift, if it is one. Used is for its elements
Private Function pvFindGuess(ByVal lVariable As Long, ByVal eKind As UcsTableEnum, ByVal lUsed As Long) As UcsTableEnum
    Dim lIdx            As Long

    For lIdx = 0 To m_lGuesses - 1
        If m_aGuesses(lIdx).Variable = lVariable Then
            Exit For
        End If
    Next
    If lIdx = m_lGuesses Then
        If m_lGuesses = LNG_MAX_TABLES Then
            Exit Function
        End If
        m_aGuesses(lIdx).Variable = lVariable
        m_aGuesses(lIdx).Kind = eKind
        m_aGuesses(lIdx).Used = 0
        m_lGuesses = m_lGuesses + 1
    End If
    If m_aGuesses(lIdx).Used < lUsed Then
        m_aGuesses(lIdx).Used = lUsed
    End If
    pvFindGuess = m_aGuesses(lIdx).Kind
End Function

'--- calculations. The result replaces the left one

Private Function pvCalculate(ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, uLeft As UcsBitsType, uRight As UcsBitsType) As Boolean
    Dim lIdx            As Long
    Dim lBit            As Long

    Select Case eFamily
    Case ucsOpcAndLong And LNG_OPCODE_FAMILY, ucsOpcOrLong And LNG_OPCODE_FAMILY, ucsOpcXorLong And LNG_OPCODE_FAMILY
        For lIdx = 0 To LNG_TOP
            Select Case eFamily
            Case ucsOpcAndLong And LNG_OPCODE_FAMILY
                lBit = pvAndBits(uLeft.Bits(lIdx), uRight.Bits(lIdx))
            Case ucsOpcOrLong And LNG_OPCODE_FAMILY
                lBit = pvOrBits(uLeft.Bits(lIdx), uRight.Bits(lIdx))
            Case Else
                lBit = pvAddBits(uLeft.Bits(lIdx), uRight.Bits(lIdx), 0)
            End Select
            If lBit = LNG_BIT_UNKNOWN Then
                Exit Function
            End If
            uLeft.Bits(lIdx) = lBit
        Next
        pvCalculate = True
    Case ucsOpcAddLong And LNG_OPCODE_FAMILY
        If pvAdd(uLeft, uRight, 0) Then
            pvCalculate = pvFitBits(uLeft, eType)
        End If
    Case ucsOpcSubLong And LNG_OPCODE_FAMILY
        If pvSubtract(uLeft, uRight) Then
            pvCalculate = pvFitBits(uLeft, eType)
        End If
    Case ucsOpcMulLong And LNG_OPCODE_FAMILY
        pvCalculate = pvMultiply(uLeft, uRight, eType)
    Case ucsOpcIDivLong And LNG_OPCODE_FAMILY, ucsOpcDivDbl And LNG_OPCODE_FAMILY
        pvCalculate = pvDivide(uLeft, uRight, bExact:=(eFamily = (ucsOpcDivDbl And LNG_OPCODE_FAMILY)))
    Case ucsOpcPowDbl And LNG_OPCODE_FAMILY
        lBit = pvGetNumber(uRight)
        If pvGetNumber(uLeft) = 2 And lBit >= 0 And lBit < LNG_TOP Then
            pvSetLong uLeft, 1
            pvMoveBits uLeft, lBit
            pvCalculate = True
        End If
    Case ucsOpcEqLong And LNG_OPCODE_FAMILY, ucsOpcNeLong And LNG_OPCODE_FAMILY
        For lIdx = 0 To LNG_TOP
            lBit = pvAddBits(uLeft.Bits(lIdx), uRight.Bits(lIdx), 0)
            If lBit = LNG_BIT_UNKNOWN Then
                Exit Function
            End If
            uLeft.Bits(lIdx) = lBit
        Next
        pvCalculate = pvFillBits(uLeft, pvGetNotZero(uLeft), IsOpposite:=(eFamily = (ucsOpcEqLong And LNG_OPCODE_FAMILY)))
    Case ucsOpcLtLong And LNG_OPCODE_FAMILY, ucsOpcGeLong And LNG_OPCODE_FAMILY
        If pvSubtract(uLeft, uRight) Then
            pvCalculate = pvFillBits(uLeft, uLeft.Bits(LNG_TOP), IsOpposite:=(eFamily = (ucsOpcGeLong And LNG_OPCODE_FAMILY)))
        End If
    Case ucsOpcGtLong And LNG_OPCODE_FAMILY, ucsOpcLeLong And LNG_OPCODE_FAMILY
        If pvSubtract(uRight, uLeft) Then
            pvCalculate = pvFillBits(uLeft, uRight.Bits(LNG_TOP), IsOpposite:=(eFamily = (ucsOpcLeLong And LNG_OPCODE_FAMILY)))
        End If
    End Select
End Function

Private Function pvAndBits(ByVal lLeft As Long, ByVal lRight As Long) As Long
    If lLeft = 0 Or lRight = 0 Or lLeft = (lRight Xor 1) Then
        pvAndBits = 0
    ElseIf lLeft = 1 Or lLeft = lRight Then
        pvAndBits = lRight
    ElseIf lRight = 1 Then
        pvAndBits = lLeft
    Else
        pvAndBits = LNG_BIT_UNKNOWN
    End If
End Function

Private Function pvOrBits(ByVal lLeft As Long, ByVal lRight As Long) As Long
    pvOrBits = pvAndBits(lLeft Xor 1, lRight Xor 1)
    If pvOrBits <> LNG_BIT_UNKNOWN Then
        pvOrBits = pvOrBits Xor 1
    End If
End Function

'--- the lower bit of the sum
Private Function pvAddBits(ByVal lLeft As Long, ByVal lRight As Long, ByVal lCarry As Long) As Long
    If lLeft = lRight Then
        pvAddBits = lCarry
    ElseIf lLeft = lCarry Then
        pvAddBits = lRight
    ElseIf lRight = lCarry Then
        pvAddBits = lLeft
    ElseIf lLeft = (lRight Xor 1) Then
        pvAddBits = lCarry Xor 1
    ElseIf lLeft = (lCarry Xor 1) Then
        pvAddBits = lRight Xor 1
    ElseIf lRight = (lCarry Xor 1) Then
        pvAddBits = lLeft Xor 1
    Else
        pvAddBits = LNG_BIT_UNKNOWN
    End If
End Function

Private Function pvGetCarry(ByVal lLeft As Long, ByVal lRight As Long, ByVal lCarry As Long) As Long
    If lLeft = lRight Or lLeft = lCarry Then
        pvGetCarry = lLeft
    ElseIf lRight = lCarry Then
        pvGetCarry = lRight
    ElseIf lLeft = (lRight Xor 1) Then
        pvGetCarry = lCarry
    ElseIf lLeft = (lCarry Xor 1) Then
        pvGetCarry = lRight
    ElseIf lRight = (lCarry Xor 1) Then
        pvGetCarry = lLeft
    Else
        pvGetCarry = LNG_BIT_UNKNOWN
    End If
End Function

Private Function pvAdd(uLeft As UcsBitsType, uRight As UcsBitsType, ByVal lCarry As Long) As Boolean
    Dim lIdx            As Long
    Dim lBit            As Long

    For lIdx = 0 To LNG_TOP
        lBit = pvAddBits(uLeft.Bits(lIdx), uRight.Bits(lIdx), lCarry)
        lCarry = pvGetCarry(uLeft.Bits(lIdx), uRight.Bits(lIdx), lCarry)
        If lBit = LNG_BIT_UNKNOWN Or (lCarry = LNG_BIT_UNKNOWN And lIdx < LNG_TOP) Then
            Exit Function
        End If
        uLeft.Bits(lIdx) = lBit
    Next
    pvAdd = True
End Function

Private Function pvSubtract(uLeft As UcsBitsType, uRight As UcsBitsType) As Boolean
    Dim uOpposite       As UcsBitsType
    Dim lIdx            As Long

    For lIdx = 0 To LNG_TOP
        uOpposite.Bits(lIdx) = uRight.Bits(lIdx) Xor 1
    Next
    pvSubtract = pvAdd(uLeft, uOpposite, 1)
End Function

'--- by a power of two. The smallest number is good only for 0 and 1
Private Function pvMultiply(uLeft As UcsBitsType, uRight As UcsBitsType, ByVal eType As UcsDataTypeEnum) As Boolean
    Dim lShift          As Long
    Dim uTemp           As UcsBitsType
    Dim lIdx            As Long

    If pvGetPower(uRight) = LNG_BIT_UNKNOWN Then
        uTemp = uLeft
        uLeft = uRight
        uRight = uTemp
    End If
    lShift = pvGetPower(uRight)
    If lShift = LNG_BIT_UNKNOWN Then
        If pvGetNotZero(uRight) = 0 Or pvGetNotZero(uLeft) = 0 Then
            pvSetLong uLeft, 0
            pvMultiply = True
        End If
        Exit Function
    End If
    If uRight.Bits(LNG_TOP) = 1 Then
        For lIdx = 1 To LNG_TOP
            If uLeft.Bits(lIdx) <> 0 And (Not m_bUnchecked Or lShift <> pvGetWidth(eType) - 1) Then
                Exit Function
            End If
        Next
        For lIdx = 1 To LNG_TOP
            uLeft.Bits(lIdx) = uLeft.Bits(0)
        Next
    End If
    For lIdx = LNG_TOP - lShift To LNG_TOP - 1
        If uLeft.Bits(lIdx) <> uLeft.Bits(LNG_TOP) And (Not m_bUnchecked Or eType = ucsTypDbl) Then
            Exit Function
        End If
    Next
    pvMoveBits uLeft, lShift
    pvMultiply = pvFitBits(uLeft, eType)
End Function

'--- the result is rounded to zero, which is a shift only when there is nothing to round or the number is not negative
Private Function pvDivide(uLeft As UcsBitsType, uRight As UcsBitsType, ByVal bExact As Boolean) As Boolean
    Dim lShift          As Long
    Dim lIdx            As Long
    Dim bRest           As Boolean

    lShift = pvGetPower(uRight)
    If lShift = LNG_BIT_UNKNOWN Then
        Exit Function
    End If
    For lIdx = 0 To lShift - 1
        bRest = bRest Or (uLeft.Bits(lIdx) <> 0)
    Next
    If bRest And (bExact Or uLeft.Bits(LNG_TOP) <> 0) Then
        Exit Function
    End If
    If uRight.Bits(LNG_TOP) = 1 Then
        '--- the number is smaller than the divisor
        For lIdx = lShift To LNG_TOP
            If uLeft.Bits(lIdx) <> 0 Then
                Exit Function
            End If
        Next
    End If
    For lIdx = 0 To LNG_TOP
        uLeft.Bits(lIdx) = uLeft.Bits(IIf(lIdx + lShift < LNG_TOP, lIdx + lShift, LNG_TOP))
    Next
    pvDivide = True
End Function

'--- bits

Private Function pvGetWidth(ByVal eType As UcsDataTypeEnum) As Long
    Select Case eType
    Case ucsTypBool, ucsTypInt
        pvGetWidth = 16
    Case ucsTypByte
        pvGetWidth = 8
    Case ucsTypLong
        pvGetWidth = 32
    Case ucsTypPtr
        pvGetWidth = 64
    Case ucsTypDbl
        pvGetWidth = LNG_EXACT_DOUBLE
    End Select
End Function

'--- False if the number can be out of the range of the type, unless nobody checks this
Private Function pvFitBits(uValue As UcsBitsType, ByVal eType As UcsDataTypeEnum, Optional ByVal IsStrict As Boolean) As Boolean
    Dim lWidth          As Long
    Dim lSign           As Long
    Dim lIdx            As Long
    Dim bFits           As Boolean

    lWidth = pvGetWidth(eType)
    If eType <> ucsTypByte Then
        lSign = uValue.Bits(lWidth - 1)
    End If
    bFits = True
    For lIdx = lWidth To LNG_TOP
        bFits = bFits And (uValue.Bits(lIdx) = lSign)
    Next
    If eType = ucsTypDbl And Not bFits Then
        pvFitBits = (pvGetPower(uValue) >= 0)
    ElseIf bFits Then
        pvFitBits = True
    ElseIf m_bUnchecked And Not IsStrict Then
        For lIdx = lWidth To LNG_TOP
            uValue.Bits(lIdx) = lSign
        Next
        pvFitBits = True
    End If
End Function

Private Sub pvSetLong(uValue As UcsBitsType, ByVal lNumber As Long)
    Dim lIdx            As Long

    uValue.Place = ucsPlcNumber
    pvSetLow uValue, lNumber
    For lIdx = 32 To LNG_TOP
        uValue.Bits(lIdx) = -(lNumber < 0)
    Next
End Sub

Private Sub pvSetLow(uValue As UcsBitsType, ByVal lNumber As Long)
    Dim lIdx            As Long

    uValue.Bits(31) = -(lNumber < 0)
    lNumber = lNumber And &H7FFFFFFF
    For lIdx = 0 To 30
        uValue.Bits(lIdx) = lNumber And 1
        lNumber = lNumber \ 2
    Next
End Sub

Private Sub pvPushLong(ByVal lNumber As Long)
    pvSetLong m_aStack(m_lDepth), lNumber
    m_lDepth = m_lDepth + 1
End Sub

'--- to the left
Private Sub pvMoveBits(uValue As UcsBitsType, ByVal lCount As Long)
    Dim lIdx            As Long

    For lIdx = LNG_TOP To 0 Step -1
        If lIdx >= lCount Then
            uValue.Bits(lIdx) = uValue.Bits(lIdx - lCount)
        Else
            uValue.Bits(lIdx) = 0
        End If
    Next
End Sub

'--- True or False
Private Function pvFillBits(uValue As UcsBitsType, ByVal lBit As Long, Optional ByVal IsOpposite As Boolean) As Boolean
    Dim lIdx            As Long

    If lBit <> LNG_BIT_UNKNOWN Then
        For lIdx = 0 To LNG_TOP
            uValue.Bits(lIdx) = lBit Xor -IsOpposite
        Next
        pvFillBits = True
    End If
End Function

Private Function pvGetNotZero(uValue As UcsBitsType) As Long
    Dim lIdx            As Long

    For lIdx = 0 To LNG_TOP
        If uValue.Bits(lIdx) = 1 Then
            pvGetNotZero = 1
            Exit Function
        End If
    Next
    For lIdx = 0 To LNG_TOP
        pvGetNotZero = pvOrBits(pvGetNotZero, uValue.Bits(lIdx))
        If pvGetNotZero = LNG_BIT_UNKNOWN Then
            Exit For
        End If
    Next
End Function

'--- for a small number, a negative one is the same as one that is not known
Private Function pvGetNumber(uValue As UcsBitsType) As Long
    Dim lIdx            As Long

    For lIdx = 0 To LNG_TOP
        If uValue.Bits(lIdx) > 1 Or (lIdx > 29 And uValue.Bits(lIdx) <> 0) Then
            pvGetNumber = LNG_BIT_UNKNOWN
            Exit Function
        End If
        If uValue.Bits(lIdx) = 1 Then
            pvGetNumber = pvGetNumber + 2 ^ lIdx
        End If
    Next
End Function

'--- the exponent when the number is a power of two or the opposite of one
Private Function pvGetPower(uValue As UcsBitsType) As Long
    Dim lIdx            As Long

    pvGetPower = LNG_BIT_UNKNOWN
    For lIdx = 0 To LNG_TOP
        If uValue.Bits(lIdx) > 1 Then
            pvGetPower = LNG_BIT_UNKNOWN
            Exit Function
        End If
        If pvGetPower >= 0 And uValue.Bits(lIdx) <> uValue.Bits(LNG_TOP) Then
            pvGetPower = LNG_BIT_UNKNOWN
            Exit Function
        End If
        If pvGetPower < 0 And uValue.Bits(lIdx) = 1 Then
            pvGetPower = lIdx
        End If
    Next
End Function

'--- tables

'--- the program only reads and stores their elements, so machine code knows when they change
Private Sub pvCheckTables(uProgram As UcsProgram)
    Dim lProcedure      As Long
    Dim lPos            As Long

    For lProcedure = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lProcedure)
            lPos = 0
            Do While lPos < .CodeSize
                If .Code(lPos) = ucsOpcPushGlobalRef Then
                    If m_aTables(.Code(lPos + 1)).Kind <> ucsTblNone Then
                        If m_aTables(.Code(lPos + 1)).Kind = ucsTblSign Or Not pvIsElementUse(uProgram, lProcedure, lPos) Then
                            m_aTables(.Code(lPos + 1)).Kind = ucsTblNone
                        End If
                    End If
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
End Sub

'--- follows the address up to the instruction that takes it
Private Function pvIsElementUse(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lPos As Long) As Boolean
    Dim lDepth          As Long
    Dim bElement        As Boolean
    Dim eOpcode         As UcsOpcodeEnum
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum

    With uProgram.Procedures(lProcedure)
        lPos = lPos + 2
        Do While lPos < .CodeSize
            eOpcode = .Code(lPos)
            Select Case eOpcode
            Case ucsOpcJump, ucsOpcJumpIf, ucsOpcJumpIfNot, ucsOpcRet, ucsOpcStmt
                Exit Function
            End Select
            GetStackEffect uProgram, lProcedure, lPos, lPops, ePush
            If lPops > lDepth Then
                If eOpcode = ucsOpcElementRef And Not bElement Then
                    bElement = True
                    lDepth = lDepth - lPops
                Else
                    pvIsElementUse = bElement And lDepth = 0 And (eOpcode = ucsOpcLoadIndLong Or eOpcode = ucsOpcLoadIndPtr Or eOpcode = ucsOpcStoreIndLong Or eOpcode = ucsOpcStoreIndPtr)
                    If Not bElement And eOpcode = ucsOpcCallBuiltin Then
                        pvIsElementUse = (.Code(lPos + 1) = ucsBltLBound Or .Code(lPos + 1) = ucsBltUBound)
                    End If
                    Exit Function
                End If
            Else
                lDepth = lDepth - lPops
            End If
            If ePush <> ucsTypNone And Not (bElement And lDepth < 0) Then
                lDepth = lDepth + 1
            End If
            If lDepth < 0 Then
                lDepth = 0
            End If
            lPos = lPos + 2 + (GetOpcodeOperand(eOpcode) = ucsOpdNone)
        Loop
    End With
End Function
