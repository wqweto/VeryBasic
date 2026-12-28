Attribute VB_Name = "mdNativeCode"
'=========================================================================
'
' VeryBasic
'
' Makes C code from the bytecode of a program. Numbers are in C variables,
' other values stay in slots and the functions of the VM work with them
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_HEADER                As String = "native.h"
Public Const STR_NATIVE_START           As String = "vb_start"

Private Const LNG_MAX_EXPRESSION        As Long = 200

'--- InSlots is for a procedure that gets its arguments in slots, because the VM has to release some of them
Private Type UcsNativeInfo
    HasCode             As Boolean
    InSlots             As Boolean
    CodeStart           As Long
End Type

'--- a String is borrowed when it still belongs to a variable. Then its slot has 0, and it is copied only when needed
Private Enum UcsOwnerEnum
    ucsOwnSlot
    ucsOwnBorrowed
    ucsOwnMaybe
End Enum

'--- a value on the stack. Text is an expression without side effects, empty for a value in a slot. It has variables of
'--- the procedure and, when HasTemp is set, the temporary variable of the same place. Condition is the text of a Bool
'--- as C needs it, Owner is only for a String
Private Type UcsStackEntry
    DataType            As UcsDataTypeEnum
    Text                As String
    Condition           As String
    HasTemp             As Boolean
    Owner               As UcsOwnerEnum
End Type

Private m_aInfo()                   As UcsNativeInfo
Private m_aOffsets()                As Long
'--- the current procedure
Private m_lProcedure                As Long
Private m_lLocals                   As Long
Private m_lNext                     As Long
Private m_aTexts()                  As Boolean
Private m_cTexts                    As Collection
Private m_cBody                     As Collection
Private m_cTemps                    As Collection
Private m_aConstants()              As Long
Private m_lConstants                As Long
Private m_aStack()                  As UcsStackEntry
Private m_lDepth                    As Long
Private m_aTargets()                As Boolean
Private m_aStates()                 As String
Private m_aInMemory()               As Boolean
Private m_bReachable                As Boolean
Private m_bUsesSlots                As Boolean
Private m_bHasOwned                 As Boolean
Private m_bHasCalls                 As Boolean
Private m_bHasHandler               As Boolean
Private m_bHasFailures              As Boolean
Private m_bHasEnd                   As Boolean
Private m_bUsesMe                   As Boolean

'=========================================================================
' Functions
'=========================================================================

'--- the C code for a program that is ready to be built, line by line. The result is the number of its functions
Public Function GenerateNativeCode(uProgram As UcsProgram, cLines As Collection, Optional ByVal Unchecked As Boolean) As Long
    Dim sText           As String
    Dim lIdx            As Long
    Dim lSize           As Long

    pvReadProcedures uProgram
    If Unchecked Then
        cLines.Add "#define VB_UNCHECKED"
    End If
    GetLibraryText STR_HEADER, sText
    cLines.Add sText
    ReDim m_aOffsets(0 To uProgram.GlobalCount) As Long
    For lIdx = 0 To uProgram.GlobalCount - 1
        m_aOffsets(lIdx) = lSize
        lSize = lSize + GetGlobalSlots(uProgram.Types, uProgram.Globals(lIdx).DataType) * LNG_SLOT_SIZE
    Next
    cLines.Add "static VB_ALIGN vb_i4 vb_globals[" & (lSize \ 4 + 4) & "];"
    cLines.Add "#define G(n) ((vb_ptr)vb_globals + n)"
    cLines.Add vbNullString
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            cLines.Add pvGetPrototype(uProgram, lIdx) & ";"
        End If
    Next
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            pvGenerateProcedure uProgram, lIdx, cLines
            GenerateNativeCode = GenerateNativeCode + 1
        End If
    Next
    pvGenerateEntries uProgram, cLines
    Set m_cBody = Nothing
    Set m_cTemps = Nothing
End Function

Private Sub pvReadProcedures(uProgram As UcsProgram)
    Dim lIdx            As Long
    Dim lStart          As Long
    Dim lParam          As Long

    ReDim m_aInfo(0 To uProgram.ProcedureCount) As UcsNativeInfo
    For lIdx = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lIdx)
            m_aInfo(lIdx).CodeStart = lStart
            lStart = lStart + .CodeSize
            m_aInfo(lIdx).HasCode = (.CodeSize > 0)
            For lParam = 0 To .ParamCount - 1
                If Not .Locals(lParam).IsByRef And Not pvIsNumber(GetSlotType(uProgram.Types, .Locals(lParam).DataType)) Then
                    m_aInfo(lIdx).InSlots = True
                End If
            Next
            If .ResultSlot >= 0 Then
                If Not pvIsNumber(GetSlotType(uProgram.Types, .Locals(.ResultSlot).DataType)) Then
                    m_aInfo(lIdx).InSlots = True
                End If
            End If
        End With
    Next
End Sub

'--- all types that C has too
Private Function pvIsNumber(ByVal eType As UcsDataTypeEnum) As Boolean
    pvIsNumber = (eType >= ucsTypBool And eType <= ucsTypDate)
End Function

Private Function pvGetSlotType(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lSlot As Long) As UcsDataTypeEnum
    With uProgram.Procedures(lProcedure).Locals(lSlot)
        If .IsByRef Then
            pvGetSlotType = ucsTypPtr
        Else
            pvGetSlotType = GetSlotType(uProgram.Types, .DataType)
        End If
    End With
End Function

'--- the type of a C variable
Private Function pvGetTypeText(ByVal eType As UcsDataTypeEnum) As String
    pvGetTypeText = Split("vb_i4 vb_i4 vb_i4 vb_i4 vb_ptr vb_r4 vb_r8 vb_i8 vb_r8")(eType)
End Function

'--- reads or writes a variable in memory. The rest of a slot has any value after the VM writes a smaller one
Private Function pvGetAccess(ByVal eType As UcsDataTypeEnum) As String
    pvGetAccess = Split("I2 U1 I2 I4 I4 R4 R8 I8 R8")(eType)
End Function

Private Function pvGetSlotAccess(ByVal eType As UcsDataTypeEnum) As String
    pvGetSlotAccess = Split("I4 I4 I4 I4 I4 R4 R8 I8 R8")(eType)
End Function

Private Function pvGetTempName(ByVal eType As UcsDataTypeEnum, ByVal lDepth As Long) As String
    pvGetTempName = Mid$("iiiiafdcd", eType + 1, 1) & lDepth
End Function

Private Function pvGetPrototype(uProgram As UcsProgram, ByVal lProcedure As Long) As String
    Dim lIdx            As Long

    If m_aInfo(lProcedure).InSlots Then
        pvGetPrototype = "static vb_i4 p" & lProcedure & "(vb_ptr b)"
        Exit Function
    End If
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            pvGetPrototype = pvGetPrototype & ", " & pvGetTypeText(pvGetSlotType(uProgram, lProcedure, lIdx)) & " l" & lIdx
        Next
        If .ResultSlot >= 0 Then
            pvGetPrototype = pvGetPrototype & ", " & pvGetTypeText(pvGetSlotType(uProgram, lProcedure, .ResultSlot)) & " *r"
        End If
    End With
    If LenB(pvGetPrototype) = 0 Then
        pvGetPrototype = ", void"
    End If
    pvGetPrototype = "static vb_i4 p" & lProcedure & "(" & Mid$(pvGetPrototype, 3) & ")"
End Function

'--- the functions that the VM calls, with the address of the arguments, and the table with them
Private Sub pvGenerateEntries(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long
    Dim lParam          As Long
    Dim sArguments      As String
    Dim eType           As UcsDataTypeEnum
    Dim cNames          As Collection

    Set cNames = New Collection
    For lIdx = 1 To uProgram.ProcedureCount
        If Not m_aInfo(lIdx).HasCode Then
            cNames.Add "    0,"
        Else
            cNames.Add "    (vb_ptr)e" & lIdx & ","
            If m_aInfo(lIdx).InSlots Then
                cLines.Add "static vb_i4 VB_ENTRY e" & lIdx & "(vb_ptr b) { return p" & lIdx & "(b); }"
            Else
                sArguments = vbNullString
                With uProgram.Procedures(lIdx)
                    For lParam = 0 To .ParamCount - 1
                        sArguments = sArguments & ", " & pvGetAccess(pvGetSlotType(uProgram, lIdx, lParam)) & "(b + " & lParam * LNG_SLOT_SIZE & ")"
                    Next
                    If .ResultSlot >= 0 Then
                        eType = pvGetSlotType(uProgram, lIdx, .ResultSlot)
                        cLines.Add "static vb_i4 VB_ENTRY e" & lIdx & "(vb_ptr b) { " & pvGetTypeText(eType) & " r = 0; vb_i4 e = p" & lIdx & "(" & Mid$(sArguments & ", &r", 3) & "); " & pvGetSlotAccess(eType) & "(b) = r; return e; }"
                    Else
                        cLines.Add "static vb_i4 VB_ENTRY e" & lIdx & "(vb_ptr b) { return p" & lIdx & "(" & Mid$(sArguments, 3) & "); }"
                    End If
                End With
            End If
        End If
    Next
    cLines.Add vbNullString
    cLines.Add "static const vb_ptr vb_entries[] = {"
    cLines.Add "    0,"
    cLines.Add ConcatCollection(cNames, vbCrLf)
    cLines.Add "};"
    cLines.Add vbNullString
    cLines.Add "vb_i4 VB_ENTRY " & STR_NATIVE_START & "(vb_vm *v)"
    cLines.Add "{"
    cLines.Add "    vm = *v;"
    cLines.Add "    v->state = vb_state;"
    cLines.Add "    v->globals = (vb_ptr *)vb_globals;"
    cLines.Add "    v->entries = (vb_ptr *)vb_entries;"
    cLines.Add "    v->object = (vb_ptr)&vb_object;"
    cLines.Add "    return 0;"
    cLines.Add "}"
    cLines.Add vbNullString
End Sub

Private Sub pvGenerateProcedure(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim lStatement      As Long
    Dim lSize           As Long

    m_lProcedure = lProcedure
    m_lLocals = uProgram.Procedures(lProcedure).LocalCount
    ReDim m_aTexts(0 To uProgram.Procedures(lProcedure).ConstantCount) As Boolean
    Set m_cTexts = New Collection
    Set m_cBody = New Collection
    Set m_cTemps = New Collection
    m_lConstants = 0
    ReDim m_aConstants(0 To 15) As Long
    m_lDepth = 0
    m_bReachable = True
    m_bUsesSlots = m_aInfo(lProcedure).InSlots
    m_bHasOwned = False
    m_bHasCalls = False
    m_bHasHandler = False
    m_bHasFailures = False
    m_bHasEnd = False
    m_bUsesMe = False
    pvReadTargets uProgram.Procedures(lProcedure)
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .LocalCount - 1
            If Not pvIsNumber(pvGetSlotType(uProgram, lProcedure, lIdx)) Then
                m_aInMemory(lIdx) = True
            End If
        Next
        ReDim m_aStack(0 To .MaxStack + 1) As UcsStackEntry
        lStatement = 1
        Do While lPos < .CodeSize
            If m_aTargets(lPos) Then
                pvStartLabel lPos
            End If
            If lStatement <= .StatementCount Then
                If .Statements(lStatement).Position = lPos Then
                    If m_bReachable Then
                        m_cBody.Add "    /* line " & .Statements(lStatement).Line & " */"
                    End If
                    lStatement = lStatement + 1
                End If
            End If
            m_lNext = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            If m_bReachable Then
                pvGenerateInstruction uProgram, lPos
            End If
            lPos = m_lNext
        Loop
        '--- a handler can be the only way to the slots
        m_bUsesSlots = m_bUsesSlots Or m_bHasHandler
        For lIdx = 0 To .LocalCount - 1
            m_bUsesSlots = m_bUsesSlots Or m_aInMemory(lIdx)
        Next
        lSize = (.LocalCount + .MaxStack + 1) * LNG_SLOT_SIZE
    End With
    cLines.Add vbNullString
    If m_cTexts.Count > 0 Then
        cLines.Add ConcatCollection(m_cTexts, vbCrLf)
    End If
    cLines.Add "/* " & pvGetPlainText(uProgram.Procedures(lProcedure).Name) & " */"
    cLines.Add pvGetPrototype(uProgram, lProcedure)
    cLines.Add "{"
    pvGenerateStart uProgram, lProcedure, lSize, cLines
    If m_cBody.Count > 0 Then
        cLines.Add ConcatCollection(m_cBody, vbCrLf)
    End If
    pvGenerateEnd uProgram, lProcedure, cLines
    cLines.Add "}"
End Sub

'--- a comment in C code
Private Function pvGetPlainText(sText As String) As String
    Dim lIdx            As Long

    pvGetPlainText = sText
    For lIdx = 1 To Len(sText)
        If Not Mid$(sText, lIdx, 1) Like "[A-Za-z0-9_. ]" Then
            Mid$(pvGetPlainText, lIdx, 1) = "?"
        End If
    Next
End Function

'--- positions that need a label, and variables whose address or slot is used
Private Sub pvReadTargets(uProcedure As UcsProcedure)
    Dim lPos            As Long
    Dim bAll            As Boolean
    Dim lIdx            As Long

    ReDim m_aTargets(0 To uProcedure.CodeSize) As Boolean
    ReDim m_aStates(0 To uProcedure.CodeSize) As String
    ReDim m_aInMemory(0 To uProcedure.LocalCount + 4) As Boolean
    Do While lPos < uProcedure.CodeSize
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdTarget
            m_aTargets(uProcedure.Code(lPos + 1)) = True
        Case ucsOpdSlot
            Select Case uProcedure.Code(lPos) And &HFF0
            Case ucsOpcLoadLocalLong And &HFF0, ucsOpcStoreLocalLong And &HFF0, ucsOpcLoadRefLong And &HFF0, ucsOpcStoreRefLong And &HFF0
                '--- numbers can use a C variable, for the others the VM looks at the slot
                If Not pvIsNumber(uProcedure.Code(lPos) And &HF) Then
                    m_aInMemory(uProcedure.Code(lPos + 1)) = True
                End If
            Case Else
                If uProcedure.Code(lPos) <> ucsOpcPushParamRef Then
                    m_aInMemory(uProcedure.Code(lPos + 1)) = True
                End If
                If uProcedure.Code(lPos) = ucsOpcEachStart Or uProcedure.Code(lPos) = ucsOpcEachNext Then
                    m_aInMemory(uProcedure.Code(lPos + 1) + 1) = True
                    m_aInMemory(uProcedure.Code(lPos + 1) + 2) = True
                End If
            End Select
        End Select
        Select Case uProcedure.Code(lPos)
        Case ucsOpcOnError
            m_bHasHandler = True
        Case ucsOpcOnErrorNext, ucsOpcResume, ucsOpcResumeNext, ucsOpcResumeAt
            m_bHasHandler = True
            bAll = True
        Case ucsOpcNextEvent
            pvKeepInMemory
        Case ucsOpcCallNative
            If Not pvIsDirectCall(CStr(uProcedure.Constants(uProcedure.Code(lPos + 1)))) Then
                pvKeepInMemory
            End If
        End Select
        lPos = lPos + 2 + (GetOpcodeOperand(uProcedure.Code(lPos)) = ucsOpdNone)
    Loop
    If bAll Then
        For lIdx = 1 To uProcedure.StatementCount
            m_aTargets(uProcedure.Statements(lIdx).Position) = True
        Next
    End If
End Sub

'--- the VM uses all variables of the procedure
Private Sub pvKeepInMemory()
    Dim lIdx            As Long

    For lIdx = 0 To UBound(m_aInMemory) - 5
        m_aInMemory(lIdx) = True
    Next
End Sub

'--- every way to a label leaves the stack in the same temporary variables
Private Sub pvStartLabel(ByVal lPos As Long)
    Dim aTypes()        As String
    Dim lIdx            As Long

    If m_bReachable Then
        pvSettleStack
    Else
        m_lDepth = 0
        If LenB(m_aStates(lPos)) <> 0 Then
            aTypes = Split(m_aStates(lPos), " ")
            For lIdx = 0 To UBound(aTypes)
                pvPushTemp CLng(aTypes(lIdx))
            Next
        End If
    End If
    m_bReachable = True
    m_cBody.Add "L" & lPos & ":;"
End Sub

Private Sub pvSettleStack()
    Dim lIdx            As Long

    For lIdx = 0 To m_lDepth - 1
        pvUseTemp lIdx
    Next
End Sub

Private Sub pvJumpTo(ByVal lPos As Long, sCondition As String)
    Dim lIdx            As Long
    Dim sState          As String

    For lIdx = 0 To m_lDepth - 1
        sState = sState & " " & m_aStack(lIdx).DataType
    Next
    m_aStates(lPos) = Mid$(sState, 2)
    pvAdd sCondition & "goto L" & lPos & ";"
End Sub

Private Sub pvAdd(sText As String)
    m_cBody.Add "    " & sText
End Sub

'--- values on the stack

'--- moves the value to the temporary variable of its place
Private Sub pvUseTemp(ByVal lIndex As Long)
    Dim sName           As String

    pvOwnText lIndex
    With m_aStack(lIndex)
        If pvIsNumber(.DataType) Then
            sName = pvGetTempName(.DataType, lIndex)
            If .Text <> sName Then
                pvNeedTemp .DataType, sName
                pvAdd sName & " = " & .Text & ";"
                .Text = sName
            End If
            .Condition = vbNullString
            .HasTemp = True
        End If
    End With
End Sub

Private Sub pvNeedTemp(ByVal eType As UcsDataTypeEnum, sName As String)
    Dim vElem           As Variant
    Dim sLine           As String

    sLine = pvGetTypeText(eType) & " " & sName
    For Each vElem In m_cTemps
        If vElem = sLine Then
            Exit Sub
        End If
    Next
    m_cTemps.Add sLine
End Sub

'--- the name of the variable for a value that the next line sets. A value of another type is in its slot
Private Function pvPushTemp(ByVal eType As UcsDataTypeEnum) As String
    Dim uEmpty          As UcsStackEntry

    If m_lDepth > UBound(m_aStack) Then
        ReDim Preserve m_aStack(0 To 2 * m_lDepth) As UcsStackEntry
    End If
    m_aStack(m_lDepth) = uEmpty
    With m_aStack(m_lDepth)
        .DataType = eType
        If pvIsNumber(eType) Then
            .Text = pvGetTempName(eType, m_lDepth)
            .HasTemp = True
            pvNeedTemp eType, .Text
            pvPushTemp = .Text
        Else
            m_bUsesSlots = True
            m_bHasOwned = True
        End If
    End With
    m_lDepth = m_lDepth + 1
End Function

'--- an expression. HasTemp is for one that uses the temporary variable of this place, HasOther for one of another place
Private Sub pvPush(ByVal eType As UcsDataTypeEnum, sText As String, Optional Condition As String, Optional ByVal HasTemp As Boolean, Optional ByVal HasOther As Boolean)
    Dim uEmpty          As UcsStackEntry

    If m_lDepth > UBound(m_aStack) Then
        ReDim Preserve m_aStack(0 To 2 * m_lDepth) As UcsStackEntry
    End If
    m_aStack(m_lDepth) = uEmpty
    With m_aStack(m_lDepth)
        .DataType = eType
        .Text = sText
        .Condition = Condition
        .HasTemp = HasTemp
    End With
    m_lDepth = m_lDepth + 1
    If HasOther Or Len(sText) > LNG_MAX_EXPRESSION Then
        pvUseTemp m_lDepth - 1
    End If
End Sub

Private Function pvPop() As UcsStackEntry
    m_lDepth = m_lDepth - 1
    pvPop = m_aStack(m_lDepth)
End Function

'--- values that use a variable are read before it changes
Private Sub pvChangeVariable(sName As String)
    Dim lIdx            As Long

    For lIdx = 0 To m_lDepth - 1
        If m_aStack(lIdx).Text & " " Like "*" & sName & "[!0-9]*" Then
            pvUseTemp lIdx
        End If
    Next
End Sub

'--- the address of a variable
Private Function pvGetLocal(ByVal lSlot As Long) As String
    m_bUsesSlots = True
    pvGetLocal = "b + " & lSlot * LNG_SLOT_SIZE
End Function

'--- the address of a value on the stack
Private Function pvGetPlace(ByVal lIndex As Long) As String
    pvGetPlace = pvGetLocal(m_lLocals + lIndex)
End Function

'--- places for the VM, numbers are only in C variables
Private Sub pvSpill(ByVal lFirst As Long)
    Dim lIdx            As Long

    For lIdx = lFirst To m_lDepth - 1
        If pvIsNumber(m_aStack(lIdx).DataType) Then
            pvAdd pvGetSlotAccess(m_aStack(lIdx).DataType) & "(" & pvGetPlace(lIdx) & ") = " & m_aStack(lIdx).Text & ";"
        Else
            pvOwnText lIdx
        End If
    Next
End Sub

'--- texts

Private Sub pvPushText(sText As String, ByVal eOwner As UcsOwnerEnum, Optional ByVal HasTemp As Boolean)
    pvPushTemp ucsTypStr
    With m_aStack(m_lDepth - 1)
        .Text = sText
        .Owner = eOwner
        .HasTemp = HasTemp
        If eOwner = ucsOwnBorrowed Then
            pvAdd "I4(" & pvGetPlace(m_lDepth - 1) & ") = 0;"
        End If
    End With
End Sub

'--- the address of the first character
Private Function pvGetText(ByVal lIndex As Long) As String
    pvGetText = m_aStack(lIndex).Text
    If m_aStack(lIndex).Owner = ucsOwnSlot Then
        pvGetText = "I4(" & pvGetPlace(lIndex) & ")"
    End If
End Function

'--- the value gets a slot of its own before the variable changes
Private Sub pvOwnText(ByVal lIndex As Long)
    Dim sSlot           As String

    With m_aStack(lIndex)
        If .DataType = ucsTypStr And .Owner <> ucsOwnSlot Then
            sSlot = "I4(" & pvGetPlace(lIndex) & ")"
            pvAdd IIf(.Owner = ucsOwnMaybe, "if (" & sSlot & " == 0) ", vbNullString) & sSlot & " = vb_copy(" & .Text & ");"
            .Text = vbNullString
            .Owner = ucsOwnSlot
            .HasTemp = False
        End If
    End With
End Sub

Private Sub pvOwnTexts(ByVal lCount As Long)
    Dim lIdx            As Long

    For lIdx = 0 To lCount - 1
        pvOwnText lIdx
    Next
End Sub

'--- after the last use of a value that has left the stack
Private Sub pvReleaseText(ByVal lIndex As Long)
    If m_aStack(lIndex).DataType = ucsTypStr And m_aStack(lIndex).Owner <> ucsOwnBorrowed Then
        pvAdd "RELEASE_TEXT(" & pvGetPlace(lIndex) & ")"
    End If
End Sub

'--- a constant looks like a String in memory, but is part of the C code
Private Function pvGetConstantText(uProcedure As UcsProcedure, ByVal lConstant As Long) As String
    Dim sText           As String
    Dim lIdx            As Long
    Dim aValues()       As String

    If IsNull(uProcedure.Constants(lConstant)) Then
        pvGetConstantText = "0"
        Exit Function
    End If
    pvGetConstantText = "t" & m_lProcedure & "_" & lConstant
    If Not m_aTexts(lConstant) Then
        m_aTexts(lConstant) = True
        sText = uProcedure.Constants(lConstant)
        ReDim aValues(0 To Len(sText)) As String
        For lIdx = 1 To Len(sText)
            aValues(lIdx - 1) = AscW(Mid$(sText, lIdx, 1)) And &HFFFF&
        Next
        aValues(Len(sText)) = "0"
        m_cTexts.Add "static const struct { vb_i4 n; vb_u2 s[" & Len(sText) + 1 & "]; } " & pvGetConstantText & " = { " & LenB(sText) & ", { " & Join(aValues, ", ") & " } };"
    End If
    pvGetConstantText = "(vb_ptr)" & pvGetConstantText & ".s"
End Function

'--- the result of the VM or of another procedure is in the slot at the top
Private Sub pvPushSlot(ByVal eType As UcsDataTypeEnum)
    Dim sName           As String

    If eType <> ucsTypNone Then
        sName = pvPushTemp(eType)
        If LenB(sName) <> 0 Then
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetPlace(m_lDepth - 1) & ");"
        End If
    End If
End Sub

'--- the VM executes the instruction. A harmless one does not change variables of type String
Private Sub pvExecute(uProgram As UcsProgram, ByVal lPos As Long, Optional ByVal Harmless As Boolean)
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum

    pvGetEffect uProgram, m_lProcedure, lPos, lPops, ePush
    If Not Harmless Then
        pvOwnTexts m_lDepth - lPops
    End If
    pvSpill m_lDepth - lPops
    m_bUsesSlots = True
    m_bHasCalls = True
    m_bHasFailures = True
    pvAdd "CHECK(" & lPos & ", vm.execute(" & (m_aInfo(m_lProcedure).CodeStart + lPos) & ", VB_TOP(b) + " & (uProgram.Procedures(m_lProcedure).LocalCount + m_lDepth - 1) * (LNG_SLOT_SIZE \ 4) & ", VB_TOP(b)))"
    m_lDepth = m_lDepth - lPops
    pvPushSlot ePush
End Sub

'--- the VM executes the instruction only when the C code cannot do it. Then all values are still on the stack
Private Sub pvExecuteElse(uProgram As UcsProgram, ByVal lPos As Long, sCondition As String, Optional ByVal Harmless As Boolean, Optional Finish As String)
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lIdx            As Long

    pvGetEffect uProgram, m_lProcedure, lPos, lPops, ePush
    If Not Harmless Then
        pvOwnTexts m_lDepth - lPops
    End If
    pvAdd "if (" & sCondition & ") {"
    For lIdx = m_lDepth - lPops To m_lDepth - 1
        pvReleaseText lIdx
    Next
    If LenB(Finish) <> 0 Then
        pvAdd Finish
    End If
    pvAdd "} else {"
    pvExecute uProgram, lPos, Harmless:=True
    pvAdd "}"
End Sub

'--- the variable that a number gets when the instruction takes some values away
Private Function pvGetResultTemp(ByVal eType As UcsDataTypeEnum, ByVal lPops As Long) As String
    pvGetResultTemp = pvGetTempName(eType, m_lDepth - lPops)
    pvNeedTemp eType, pvGetResultTemp
End Function

'--- how many values the instruction takes, and the type of the slot with its result
Private Sub pvGetEffect(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lPos As Long, lPops As Long, ePush As UcsDataTypeEnum)
    Dim eOpcode         As UcsOpcodeEnum
    Dim lOperand        As Long

    eOpcode = uProgram.Procedures(lProcedure).Code(lPos)
    If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
        lOperand = uProgram.Procedures(lProcedure).Code(lPos + 1)
    End If
    lPops = GetOpcodePops(eOpcode)
    ePush = GetOpcodePush(eOpcode)
    Select Case eOpcode
    Case ucsOpcCall, ucsOpcCallMethod, ucsOpcCallVirtual
        lPops = uProgram.Procedures(lOperand).ParamCount
        ePush = GetResultType(uProgram.Procedures(lOperand))
    Case ucsOpcCallBuiltin
        GetBuiltinStack lOperand, lPops, ePush
    Case ucsOpcElementRef
        lPops = lOperand + 1
        ePush = ucsTypPtr
    Case ucsOpcFixedRef
        lPops = uProgram.Types(lOperand).DimCount + 1
        ePush = ucsTypPtr
    Case ucsOpcReDim, ucsOpcReDimPreserve
        '--- the number of dimensions is the constant pushed by the instruction before
        lPops = 2 * (uProgram.Procedures(lProcedure).Code(lPos - 1) And &HFF) + 2
        ePush = ucsTypNone
    Case ucsOpcMakeArray
        lPops = lOperand
        ePush = ucsTypArr
    Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore
        lPops = CLng(Split(uProgram.Procedures(lProcedure).Constants(lOperand), ",")(1)) + 1
        ePush = IIf(eOpcode = ucsOpcLateStore, ucsTypNone, ucsTypVar)
    End Select
    If ePush <> ucsTypNone Then
        ePush = GetSlotType(uProgram.Types, ePush)
    End If
End Sub

'--- instructions

Private Sub pvGenerateInstruction(uProgram As UcsProgram, ByVal lPos As Long)
    Dim eOpcode         As UcsOpcodeEnum
    Dim lOperand        As Long
    Dim uTop            As UcsStackEntry
    Dim sName           As String

    With uProgram.Procedures(m_lProcedure)
        eOpcode = .Code(lPos)
        If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
            lOperand = .Code(lPos + 1)
        End If
    End With
    Select Case eOpcode
    Case ucsOpcNop, ucsOpcStmt
        '--- nothing
    Case ucsOpcJump
        pvSettleStack
        pvJumpTo lOperand, vbNullString
        m_bReachable = False
    Case ucsOpcJumpIf, ucsOpcJumpIfNot
        uTop = pvPop()
        pvSettleStack
        If LenB(uTop.Condition) = 0 Then
            uTop.Condition = uTop.Text & " != 0"
        End If
        If eOpcode = ucsOpcJumpIf Then
            pvJumpTo lOperand, "if (" & uTop.Condition & ") "
        Else
            pvJumpTo lOperand, "if (!(" & uTop.Condition & ")) "
        End If
    Case ucsOpcRet
        pvAdd "goto done;"
        m_bReachable = False
    Case ucsOpcEnd, ucsOpcStop
        pvAdd "e = VB_END;"
        pvAdd "goto leave;"
        m_bHasEnd = True
        m_bReachable = False
    Case ucsOpcCall, ucsOpcCallMethod
        pvGenerateCall uProgram, lPos, lOperand, eOpcode = ucsOpcCallMethod
    Case ucsOpcOnError, ucsOpcOnErrorNext, ucsOpcOnErrorOff, ucsOpcSetLine, ucsOpcResume, ucsOpcResumeNext, ucsOpcResumeAt
        pvGenerateHandling eOpcode, lOperand, lPos
    '--- addresses
    Case ucsOpcPushLocalRef
        pvPush ucsTypPtr, "(" & pvGetLocal(lOperand) & ")"
    Case ucsOpcPushGlobalRef
        pvPush ucsTypPtr, "G(" & m_aOffsets(lOperand) & ")"
    Case ucsOpcPushParamRef
        If uProgram.Procedures(m_lProcedure).Locals(lOperand).IsByRef And Not m_aInMemory(lOperand) Then
            pvPush ucsTypPtr, "l" & lOperand
        Else
            sName = pvPushTemp(ucsTypPtr)
            pvAdd sName & " = I4(" & pvGetLocal(lOperand) & ");"
        End If
    Case ucsOpcFieldRef
        uTop = pvPop()
        pvPush ucsTypPtr, "(" & uTop.Text & " + " & pvGetFieldOffset(uProgram, lOperand) & ")", HasTemp:=uTop.HasTemp
    Case ucsOpcMeFieldRef
        m_bUsesMe = True
        pvPush ucsTypPtr, "(me + " & (pvGetFieldOffset(uProgram, lOperand) + LNG_OBJECT_HEADER) & ")"
    Case ucsOpcObjectFieldRef, ucsOpcCheckRef
        pvUseTemp m_lDepth - 1
        uTop = pvPop()
        m_bHasFailures = True
        pvAdd "if (" & uTop.Text & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
        If eOpcode = ucsOpcCheckRef Then
            pvPush ucsTypPtr, uTop.Text, HasTemp:=True
        Else
            pvPush ucsTypPtr, "(" & uTop.Text & " + " & (pvGetFieldOffset(uProgram, lOperand) + LNG_OBJECT_HEADER) & ")", HasTemp:=True
        End If
    Case ucsOpcPushNothing
        pvPushTemp ucsTypObj
        pvAdd "I4(" & pvGetPlace(m_lDepth - 1) & ") = 0;"
    Case ucsOpcElementRef, ucsOpcFixedRef
        pvGenerateElement uProgram, eOpcode, lOperand, lPos
    Case ucsOpcCopyRecord
        If IsOwnedType(uProgram.Types, lOperand) Then
            pvExecute uProgram, lPos
        Else
            m_lDepth = m_lDepth - 2
            pvAdd "COPY_BYTES(" & m_aStack(m_lDepth + 1).Text & ", " & m_aStack(m_lDepth).Text & ", " & GetTypeSize(uProgram.Types, lOperand) & ");"
        End If
    Case ucsOpcEnsureObject
        pvUseTemp m_lDepth - 1
        pvExecuteElse uProgram, lPos, "I4(" & m_aStack(m_lDepth - 1).Text & ") != 0"
    '--- texts and Variants
    Case ucsOpcPushStr
        pvPushText pvGetConstantText(uProgram.Procedures(m_lProcedure), lOperand), ucsOwnBorrowed
    Case ucsOpcConcat
        pvGenerateConcat lPos
    Case ucsOpcAppend
        pvGenerateAppend lPos
    Case ucsOpcPushSpecial
        pvPushTemp ucsTypVar
        pvAdd "I4(" & pvGetPlace(m_lDepth - 1) & ") = " & Choose(lOperand + 1, 0, 1, 10) & ";"
        If lOperand = 2 Then
            '--- DISP_E_PARAMNOTFOUND
            pvAdd "I4(" & pvGetPlace(m_lDepth - 1) & " + 8) = " & pvGetLong(&H80020004) & ";"
        End If
    Case ucsOpcRefToVar
        uTop = pvPop()
        pvPushTemp ucsTypVar
        pvAdd "REFER_VAR(" & pvGetPlace(m_lDepth - 1) & ", " & GetReferenceKind(uProgram.Types, lOperand) & ", " & uTop.Text & ")"
    Case ucsOpcVarAddress
        sName = pvPushTemp(ucsTypPtr)
        pvAdd sName & " = vb_target(" & pvGetLocal(lOperand) & ");"
    Case ucsOpcValueVar
        pvExecuteElse uProgram, lPos, "VB_VALUE(VT(" & pvGetPlace(m_lDepth - 1) & "))"
    Case ucsOpcCallLate, ucsOpcLateIndex
        pvGenerateLateCall uProgram, lOperand, lPos
    Case ucsOpcNextEvent
        pvExecuteWhole uProgram, lPos
    Case ucsOpcCallNative
        pvGenerateNativeCall uProgram, lOperand, lPos
    Case ucsOpcEachNext
        sName = pvGetResultTemp(ucsTypBool, 0)
        pvExecuteElse uProgram, lPos, "vb_next(" & pvGetLocal(lOperand) & ", &" & sName & ")"
        pvFinishObjects
    Case ucsOpcTestVar
        sName = pvGetResultTemp(ucsTypBool, 1)
        pvExecuteElse uProgram, lPos, "vb_var_bool(" & pvGetPlace(m_lDepth - 1) & ", &" & sName & ")"
    Case ucsOpcCallBuiltin
        If Not pvGenerateBuiltin(uProgram, lOperand, lPos) Then
            pvExecute uProgram, lPos
        End If
    Case ucsOpcMoveDown
        pvMoveDown m_lDepth - 1 - lOperand
    Case ucsOpcClearLocal, ucsOpcStoreRecord
        pvGenerateRelease uProgram, lOperand, eOpcode = ucsOpcStoreRecord
    Case ucsOpcPushSng, ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate
        pvPush eOpcode And &HF, pvGetConstant(uProgram.Procedures(m_lProcedure).Constants(lOperand))
    Case Else
        If pvGenerateFamily(uProgram, eOpcode, lOperand, lPos) Then
            '--- done
        ElseIf Not pvGenerateOwned(uProgram, eOpcode, lOperand, lPos) Then
            pvExecute uProgram, lPos
        End If
    End Select
End Sub

'--- a member of a Collection is called directly. When it fails nothing has changed, and the VM finds the same error
Private Sub pvGenerateLateCall(uProgram As UcsProgram, ByVal lOperand As Long, ByVal lPos As Long)
    Dim eMember         As UcsCollectionEnum
    Dim lCount          As Long

    eMember = GetCollectionMember(CStr(uProgram.Procedures(m_lProcedure).Constants(lOperand)), lCount)
    If eMember = ucsColNone Then
        pvExecute uProgram, lPos
    Else
        pvExecuteElse uProgram, lPos, "vb_collection(" & pvGetPlace(m_lDepth - 1 - lCount) & ", " & Choose(eMember, 7, 8, 9, 10) & ", " & lCount & ")"
        pvFinishObjects
    End If
End Sub

Private Sub pvExecuteWhole(uProgram As UcsProgram, ByVal lPos As Long)
    m_bUsesSlots = True
    m_bHasCalls = True
    m_bHasFailures = True
    pvAdd "CHECK(" & lPos & ", vm.execute_whole(" & m_lProcedure & ", " & lPos & ", VB_TOP(b) + " & (uProgram.Procedures(m_lProcedure).LocalCount - 1) * (LNG_SLOT_SIZE \ 4) & ", VB_TOP(b)))"
End Sub

'--- True for a Declare whose arguments C can pass, see mdNative for the text
Private Function pvIsDirectCall(sText As String) As Boolean
    Dim aParts()        As String

    aParts = Split(sText, "|")
    If Not aParts(1) Like "*[VPE]*" Then
        pvIsDirectCall = (InStr(aParts(0), "A") = 0 Or Not aParts(1) Like "*[TU]*")
    End If
End Function

'--- the type of an argument or a result in the C declaration
Private Function pvGetNativeType(sKind As String, Optional ByVal IsResult As Boolean) As String
    Select Case sKind
    Case "S"
        pvGetNativeType = "vb_r4"
    Case "R", "D"
        pvGetNativeType = "vb_r8"
    Case "C"
        pvGetNativeType = "vb_i8"
    Case "-"
        pvGetNativeType = "void"
    Case Else
        pvGetNativeType = "vb_i4"
        If IsResult And (sKind = "O" Or sKind = "I") Then
            pvGetNativeType = "vb_i2"
        ElseIf IsResult And sKind = "B" Then
            pvGetNativeType = "vb_u1"
        End If
    End Select
End Function

'--- the VM does the first call. It finds the function and sees when the arguments or the convention are wrong
Private Sub pvGenerateNativeCall(uProgram As UcsProgram, ByVal lOperand As Long, ByVal lPos As Long)
    Dim aParts()        As String
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sKind           As String
    Dim sTypes          As String
    Dim sArguments      As String
    Dim sResult         As String
    Dim lResult         As Long
    Dim cSpills         As Collection
    Dim vElem           As Variant

    If Not pvIsDirectCall(CStr(uProgram.Procedures(m_lProcedure).Constants(lOperand))) Then
        pvExecuteWhole uProgram, lPos
        Exit Sub
    End If
    aParts = Split(uProgram.Procedures(m_lProcedure).Constants(lOperand), "|")
    Set cSpills = New Collection
    For lIdx = 0 To Len(aParts(1)) - 2
        sKind = Mid$(aParts(1), lIdx + 1, 1)
        sTypes = sTypes & ", " & pvGetNativeType(sKind)
        eType = pvGetSlotType(uProgram, m_lProcedure, lIdx)
        If m_aInMemory(lIdx) Then
            sArguments = sArguments & ", I4(" & pvGetLocal(lIdx) & ")"
        ElseIf sKind = "T" Then
            sArguments = sArguments & ", I4(l" & lIdx & ")"
        Else
            sArguments = sArguments & ", l" & lIdx
        End If
        If Not m_aInMemory(lIdx) Then
            cSpills.Add pvGetSlotAccess(eType) & "(" & pvGetLocal(lIdx) & ") = l" & lIdx & ";"
        End If
    Next
    If LenB(sTypes) = 0 Then
        sTypes = ", void"
    End If
    lResult = uProgram.Procedures(m_lProcedure).ResultSlot
    sKind = Right$(aParts(1), 1)
    If lResult >= 0 Then
        sResult = "l" & lResult & " = "
        If m_aInMemory(lResult) Then
            sResult = "I4(" & pvGetLocal(lResult) & ") = "
        End If
    End If
    m_cTemps.Add "static " & pvGetNativeType(sKind, IsResult:=True) & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *f)(" & Mid$(sTypes, 3) & ")"
    pvAdd "if (f != 0) {"
    pvAdd sResult & "f(" & Mid$(sArguments, 3) & ");"
    pvAdd "CHECK_CALL(" & lPos & ")"
    pvAdd "} else {"
    For Each vElem In cSpills
        pvAdd CStr(vElem)
    Next
    pvExecuteWhole uProgram, lPos
    If lResult >= 0 Then
        If Not m_aInMemory(lResult) Then
            pvAdd sResult & pvGetAccess(pvGetSlotType(uProgram, m_lProcedure, lResult)) & "(" & pvGetLocal(lResult) & ");"
        End If
    End If
    pvAdd "f = (" & pvGetNativeType(sKind, IsResult:=True) & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *)(" & Mid$(sTypes, 3) & "))vm.function(" & m_lProcedure & ", " & lPos & ");"
    pvAdd "}"
End Sub

'--- the address of an array element
Private Sub pvGenerateElement(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long)
    Dim lDims           As Long
    Dim lFirst          As Long
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sBase           As String
    Dim sName           As String

    m_bHasFailures = True
    If eOpcode = ucsOpcFixedRef Then
        lDims = uProgram.Types(lOperand).DimCount
    Else
        lDims = lOperand
    End If
    lFirst = m_lDepth - lDims
    sBase = m_aStack(lFirst - 1).Text
    m_lDepth = lFirst - 1
    sName = pvPushTemp(ucsTypPtr)
    pvAdd "{ vb_u4 x, n = 0;"
    If eOpcode = ucsOpcFixedRef Then
        With uProgram.Types(lOperand)
            For lIdx = lDims - 1 To 0 Step -1
                lCount = .Bounds(2 * lIdx + 1) - .Bounds(2 * lIdx) + 1
                pvAdd "x = (vb_u4)" & m_aStack(lFirst + lIdx).Text & " - (vb_u4)" & pvGetLong(.Bounds(2 * lIdx)) & "; if (VB_OUTSIDE(x >= " & lCount & "u)) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = " & IIf(lIdx = lDims - 1, vbNullString, "n * " & lCount & " + ") & "x;"
            Next
            pvAdd sName & " = " & sBase & " + n * " & GetTypeSize(uProgram.Types, .ElementType) & "; }"
        End With
    Else
        pvAdd "vb_ptr v = I4(" & sBase & "); if (v == 0 || VT(v) != " & lDims & ") FAIL(" & lPos & ", VB_ERR_SUBSCRIPT)"
        For lIdx = 0 To lDims - 1
            pvAdd "x = (vb_u4)" & m_aStack(lFirst + lDims - 1 - lIdx).Text & " - (vb_u4)I4(v + " & 20 + 8 * lIdx & "); if (VB_OUTSIDE(x >= (vb_u4)I4(v + " & 16 + 8 * lIdx & "))) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = " & IIf(lIdx = 0, vbNullString, "n * I4(v + " & 16 + 8 * lIdx & ") + ") & "x;"
        Next
        pvAdd sName & " = I4(v + 12) + n * I4(v + 4); }"
    End If
End Sub

'--- a text that is not used by anyone else grows, which is faster than a new one
Private Sub pvGenerateConcat(ByVal lPos As Long)
    Dim lLeft           As Long

    lLeft = m_lDepth - 2
    m_bHasFailures = True
    If m_aStack(lLeft).Owner = ucsOwnSlot Then
        pvAdd "CHECK(" & lPos & ", vb_append(" & pvGetPlace(lLeft) & ", " & pvGetText(lLeft + 1) & "))"
    ElseIf m_aStack(lLeft).Owner = ucsOwnMaybe Then
        pvAdd "{ vb_ptr w = I4(" & pvGetPlace(lLeft) & "); CHECK(" & lPos & ", vb_concat(" & pvGetPlace(lLeft) & ", " & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ")) if (w != 0) vm.free_text(w); }"
    Else
        pvAdd "CHECK(" & lPos & ", vb_concat(" & pvGetPlace(lLeft) & ", " & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & "))"
    End If
    pvReleaseText lLeft + 1
    m_lDepth = lLeft
    pvPushTemp ucsTypStr
End Sub

'--- a text at the end of a variable, whose address is on top
Private Sub pvGenerateAppend(ByVal lPos As Long)
    Dim lValue          As Long

    lValue = m_lDepth - 2
    pvOwnTexts lValue
    m_bHasFailures = True
    pvAdd "CHECK(" & lPos & ", vb_append(" & m_aStack(lValue + 1).Text & ", " & pvGetText(lValue) & "))"
    pvReleaseText lValue
    m_lDepth = lValue
End Sub

'--- functions that the C code can do. The conditions leave rare cases and most errors to the VM
Private Function pvGenerateBuiltin(uProgram As UcsProgram, ByVal eBuiltin As UcsBuiltinEnum, ByVal lPos As Long) As Boolean
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lFirst          As Long
    Dim sLine           As String
    Dim sName           As String

    pvGenerateBuiltin = True
    GetBuiltinStack eBuiltin, lPops, ePush
    lFirst = m_lDepth - lPops
    Select Case eBuiltin
    Case ucsBltLen, ucsBltLenB
        sName = pvGetResultTemp(ucsTypLong, 1)
        pvAdd "{ vb_ptr v = " & pvGetText(lFirst) & "; " & sName & " = VB_SIZE(v)" & IIf(eBuiltin = ucsBltLen, " >> 1", vbNullString) & "; }"
        pvReleaseText lFirst
        m_lDepth = lFirst
        pvPushTemp ucsTypLong
    Case ucsBltAsc, ucsBltAscW
        sName = pvGetResultTemp(ucsTypInt, 1)
        pvAdd "{ vb_ptr v = " & pvGetText(lFirst) & "; " & sName & " = VB_SIZE(v) > 1 ? I2(v) : 0; }"
        If eBuiltin = ucsBltAsc Then
            pvExecuteElse uProgram, lPos, sName & " > 0 && " & sName & " < 128", Harmless:=True
        Else
            pvExecuteElse uProgram, lPos, sName & " != 0", Harmless:=True
        End If
    Case ucsBltLeft, ucsBltRight, ucsBltMid
        sName = pvGetTempName(ucsTypPtr, lFirst)
        pvNeedTemp ucsTypPtr, sName
        pvNeedShort lFirst
        m_bHasFailures = True
        sLine = Choose(1 - (eBuiltin = ucsBltRight) - 2 * (eBuiltin = ucsBltMid), "LEFT", "RIGHT", "MID") & "_TEXT(" & sName & ", x" & lFirst & ", " & pvGetPlace(lFirst) & ", " & pvGetText(lFirst) & ", " & m_aStack(lFirst + 1).Text
        If eBuiltin = ucsBltMid Then
            sLine = sLine & ", " & m_aStack(lFirst + 2).Text
        End If
        sLine = sLine & ", " & lPos & ")"
        If m_aStack(lFirst).Owner <> ucsOwnBorrowed Then
            sLine = "{ vb_ptr w = I4(" & pvGetPlace(lFirst) & "); " & sLine & " if (w != 0) vm.free_text(w); }"
        End If
        pvAdd sLine
        m_lDepth = lFirst
        pvPushText sName, ucsOwnMaybe, HasTemp:=True
    Case ucsBltChrW
        sName = pvGetTempName(ucsTypPtr, lFirst)
        pvNeedTemp ucsTypPtr, sName
        pvNeedShort lFirst
        m_bHasFailures = True
        pvAdd "{ vb_i4 v = " & m_aStack(lFirst).Text & "; if (v < -32768 || v > 65535) FAIL(" & lPos & ", VB_ERR_CALL) CHARACTER(" & sName & ", x" & lFirst & ", v) }"
        m_lDepth = lFirst
        pvPushText sName, ucsOwnBorrowed, HasTemp:=True
    Case ucsBltChr
        sName = pvGetTempName(ucsTypPtr, lFirst)
        pvNeedTemp ucsTypPtr, sName
        pvNeedShort lFirst
        pvAdd "if ((vb_u4)" & m_aStack(lFirst).Text & " < 128) { I4(" & pvGetPlace(lFirst) & ") = 0; CHARACTER(" & sName & ", x" & lFirst & ", " & m_aStack(lFirst).Text & ") } else {"
        pvExecute uProgram, lPos, Harmless:=True
        pvAdd sName & " = " & pvGetText(lFirst) & "; }"
        m_lDepth = lFirst
        pvPushText sName, ucsOwnMaybe, HasTemp:=True
    Case ucsBltInStr
        If m_aStack(lFirst + 3).Text <> "0" Then
            pvGenerateBuiltin = False
            Exit Function
        End If
        sName = pvGetResultTemp(ucsTypLong, lPops)
        m_bHasFailures = True
        pvAdd "{ vb_i4 v = " & m_aStack(lFirst).Text & "; if (v < 1) FAIL(" & lPos & ", VB_ERR_CALL) " & sName & " = vb_find(v, " & pvGetText(lFirst + 1) & ", " & pvGetText(lFirst + 2) & "); }"
        pvReleaseText lFirst + 1
        pvReleaseText lFirst + 2
        m_lDepth = lFirst
        pvPushTemp ucsTypLong
    Case ucsBltVarType, ucsBltIsNull, ucsBltIsEmpty, ucsBltIsArray
        sName = pvGetResultTemp(ePush, 1)
        sLine = Choose(1 - (eBuiltin = ucsBltIsNull) - 2 * (eBuiltin = ucsBltIsEmpty) - 3 * (eBuiltin = ucsBltIsArray), sName, "-(" & sName & " == 1)", "-(" & sName & " == 0)", "-((" & sName & " & 0x2000) != 0)")
        pvExecuteElse uProgram, lPos, "vb_var_type(" & pvGetPlace(lFirst) & ", &" & sName & ")", Finish:=sName & " = " & sLine & ";"
    Case ucsBltStrPtr, ucsBltVarPtr
        sName = pvGetResultTemp(ucsTypLong, 1)
        pvAdd sName & " = " & IIf(eBuiltin = ucsBltStrPtr, "I4(" & m_aStack(lFirst).Text & ")", m_aStack(lFirst).Text) & ";"
        m_lDepth = lFirst
        pvPushTemp ucsTypLong
    Case ucsBltLBound, ucsBltUBound
        sName = pvGetResultTemp(ucsTypLong, lPops)
        m_bHasFailures = True
        pvAdd "{ vb_ptr v = I4(" & m_aStack(lFirst).Text & "); vb_i4 n = " & m_aStack(lFirst + 1).Text & "; if (v == 0 || n < 1 || n > VT(v)) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) v += 16 + 8 * (VT(v) - n); " & sName & " = I4(v + 4)" & IIf(eBuiltin = ucsBltUBound, " + I4(v) - 1", vbNullString) & "; }"
        m_lDepth = lFirst
        pvPushTemp ucsTypLong
    Case Else
        pvGenerateBuiltin = False
    End Select
End Function

'--- the memory for a short text that is on the stack
Private Sub pvNeedShort(ByVal lIndex As Long)
    Dim vElem           As Variant

    For Each vElem In m_cTemps
        If vElem = "vb_short x" & lIndex Then
            Exit Sub
        End If
    Next
    m_cTemps.Add "vb_short x" & lIndex
End Sub

'--- instructions for a String, an object or a Variant. False if the VM has to do it
Private Function pvGenerateOwned(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long) As Boolean
    Dim eFamily         As UcsOpcodeEnum
    Dim eType           As UcsDataTypeEnum

    eFamily = eOpcode And &HFF0
    eType = eOpcode And &HF
    If eFamily = 0 Or eFamily > (ucsOpcStoreIndLong And &HFF0) Or eFamily = (ucsOpcOnError And &HFF0) Then
        Exit Function
    ElseIf eType = ucsTypArr And eFamily <> (ucsOpcPopLong And &HFF0) Then
        Exit Function
    End If
    Select Case eFamily
    Case ucsOpcPopLong And &HFF0
        pvGenerateOwned = pvGeneratePop(lPos, eType)
    Case ucsOpcLoadLocalLong And &HFF0
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, pvGetLocal(lOperand))
    Case ucsOpcLoadGlobalLong And &HFF0
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, "G(" & m_aOffsets(lOperand) & ")")
    Case ucsOpcLoadRefLong And &HFF0
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, pvGetPointer(lOperand))
    Case ucsOpcLoadIndLong And &HFF0
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, m_aStack(m_lDepth - 1).Text, IsIndirect:=True)
    Case ucsOpcStoreLocalLong And &HFF0
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, pvGetLocal(lOperand))
    Case ucsOpcStoreGlobalLong And &HFF0
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, "G(" & m_aOffsets(lOperand) & ")")
    Case ucsOpcStoreRefLong And &HFF0
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, pvGetPointer(lOperand))
    Case ucsOpcStoreIndLong And &HFF0
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, m_aStack(m_lDepth - 1).Text, IsIndirect:=True)
    Case ucsOpcConvLong And &HFF0
        pvGenerateOwned = pvConvertOwned(uProgram, lPos, lOperand, eType)
    Case Else
        If eType = ucsTypStr Then
            pvGenerateOwned = pvCompareTexts(eFamily)
        ElseIf eType = ucsTypVar Then
            pvGenerateOwned = pvCalculateVariants(uProgram, eFamily, lPos)
        End If
    End Select
End Function

Private Function pvGeneratePop(ByVal lPos As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    If eType <> ucsTypArr Then
        pvGeneratePop = True
        m_lDepth = m_lDepth - 1
        Select Case eType
        Case ucsTypStr
            pvReleaseText m_lDepth
        Case ucsTypObj
            pvAdd "RELEASE_OBJECT(" & pvGetPlace(m_lDepth) & ")"
            pvFinishObjects
        Case ucsTypVar
            pvAdd "RELEASE_VAR(" & pvGetPlace(m_lDepth) & ")"
            pvFinishObjects
        End Select
    End If
End Function

'--- the last reference to an object can be gone
Private Sub pvFinishObjects()
    m_bHasFailures = True
    m_bHasCalls = True
    m_bUsesSlots = True
    pvOwnTexts m_lDepth
    pvAdd "if (VB_PENDING()) CHECK(" & m_lNext & ", vm.finish())"
End Sub

Private Function pvGenerateLoad(uProgram As UcsProgram, ByVal lPos As Long, ByVal eType As UcsDataTypeEnum, ByVal sAddress As String, Optional ByVal IsIndirect As Boolean) As Boolean
    Dim lPlace          As Long
    Dim bTemp           As Boolean

    pvGenerateLoad = True
    lPlace = m_lDepth + IsIndirect
    If IsIndirect Then
        bTemp = m_aStack(lPlace).HasTemp
    End If
    Select Case eType
    Case ucsTypStr
        m_lDepth = lPlace
        pvPushText "I4(" & sAddress & ")", ucsOwnBorrowed, HasTemp:=bTemp
    Case ucsTypObj
        m_lDepth = lPlace
        pvPushTemp ucsTypObj
        pvAdd "LOAD_OBJECT(" & pvGetPlace(lPlace) & ", " & sAddress & ")"
    Case ucsTypVar
        pvExecuteElse uProgram, lPos, "vb_load_var(" & pvGetPlace(lPlace) & ", " & sAddress & ")", Harmless:=True
    Case Else
        pvGenerateLoad = False
    End Select
End Function

Private Function pvGenerateStore(uProgram As UcsProgram, ByVal lPos As Long, ByVal eType As UcsDataTypeEnum, ByVal sAddress As String, Optional ByVal IsIndirect As Boolean) As Boolean
    Dim lPlace          As Long

    lPlace = m_lDepth - 1 + IsIndirect
    pvGenerateStore = True
    Select Case eType
    Case ucsTypStr
        pvOwnTexts lPlace
        If m_aStack(lPlace).Owner = ucsOwnMaybe Then
            pvOwnText lPlace
        End If
        If m_aStack(lPlace).Owner = ucsOwnBorrowed Then
            pvAdd "vb_store_text(" & sAddress & ", " & pvGetText(lPlace) & ");"
        Else
            pvAdd "MOVE_TEXT(" & sAddress & ", " & pvGetPlace(lPlace) & ")"
        End If
        m_lDepth = lPlace
    Case ucsTypObj
        pvAdd "STORE_OBJECT(" & sAddress & ", " & pvGetPlace(lPlace) & ")"
        m_lDepth = lPlace
        pvFinishObjects
    Case ucsTypVar
        pvExecuteElse uProgram, lPos, "vb_store_var(" & sAddress & ", " & pvGetPlace(lPlace) & ")"
        pvFinishObjects
    Case Else
        pvGenerateStore = False
    End Select
End Function

Private Function pvCompareTexts(ByVal eFamily As UcsOpcodeEnum) As Boolean
    Dim lLeft           As Long
    Dim sName           As String
    Dim sOperator       As String

    sOperator = pvGetComparison(eFamily)
    If LenB(sOperator) <> 0 Then
        pvCompareTexts = True
        lLeft = m_lDepth - 2
        sName = pvGetResultTemp(ucsTypBool, 2)
        If eFamily = (ucsOpcEqLong And &HFF0) Or eFamily = (ucsOpcNeLong And &HFF0) Then
            pvAdd sName & " = " & IIf(eFamily = (ucsOpcEqLong And &HFF0), "-", "~-") & "vb_same(" & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ");"
        Else
            pvAdd sName & " = -(vb_compare(" & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ")" & sOperator & "0);"
        End If
        pvReleaseText lLeft
        pvReleaseText lLeft + 1
        m_lDepth = lLeft
        pvPushTemp ucsTypBool
    End If
End Function

Private Function pvGetComparison(ByVal eFamily As UcsOpcodeEnum) As String
    Select Case eFamily
    Case ucsOpcEqLong And &HFF0
        pvGetComparison = " == "
    Case ucsOpcNeLong And &HFF0
        pvGetComparison = " != "
    Case ucsOpcLtLong And &HFF0
        pvGetComparison = " < "
    Case ucsOpcLeLong And &HFF0
        pvGetComparison = " <= "
    Case ucsOpcGtLong And &HFF0
        pvGetComparison = " > "
    Case ucsOpcGeLong And &HFF0
        pvGetComparison = " >= "
    End Select
End Function

Private Function pvCalculateVariants(uProgram As UcsProgram, ByVal eFamily As UcsOpcodeEnum, ByVal lPos As Long) As Boolean
    Dim lLeft           As Long
    Dim sPlaces         As String
    Dim sOperator       As String
    Dim sName           As String
    Dim lTest           As Long

    lLeft = m_lDepth - 2
    If eFamily = (ucsOpcNegVar And &HFF0) Or eFamily = (ucsOpcNotVar And &HFF0) Then
        Exit Function
    End If
    sPlaces = pvGetPlace(lLeft) & ", " & pvGetPlace(lLeft + 1)
    sOperator = pvGetComparison(eFamily)
    If LenB(sOperator) <> 0 Then
        '--- mostly the result is needed for a jump only
        lTest = lPos + 1
        sName = pvGetResultTemp(ucsTypBool, 2)
        pvCalculateVariants = True
        If uProgram.Procedures(m_lProcedure).Code(lTest) = ucsOpcTestVar And Not m_aTargets(lTest) Then
            pvOwnTexts lLeft
            pvAdd "if (vb_compare_var(" & sPlaces & ", &" & sName & ")) " & sName & " = -(" & sName & sOperator & "0); else {"
            pvExecute uProgram, lPos, Harmless:=True
            pvExecute uProgram, lTest, Harmless:=True
            pvAdd "}"
            m_lNext = lTest + 1
        Else
            pvAdd "if (vb_compare_var(" & sPlaces & ", &" & sName & ")) VAR_BOOL(" & pvGetPlace(lLeft) & ", -(" & sName & sOperator & "0)) else {"
            pvExecute uProgram, lPos
            pvAdd "}"
        End If
        Exit Function
    End If
    Select Case eFamily
    Case ucsOpcAddVar And &HFF0
        sOperator = "calculate_var('+'"
    Case ucsOpcSubVar And &HFF0
        sOperator = "calculate_var('-'"
    Case ucsOpcMulVar And &HFF0
        sOperator = "calculate_var('*'"
    Case ucsOpcDivVar And &HFF0
        sOperator = "calculate_var('/'"
    Case ucsOpcIDivVar And &HFF0
        sOperator = "combine_var('\\'"
    Case ucsOpcModVar And &HFF0
        sOperator = "combine_var('%'"
    Case ucsOpcAndVar And &HFF0
        sOperator = "combine_var('&'"
    Case ucsOpcOrVar And &HFF0
        sOperator = "combine_var('|'"
    Case ucsOpcXorVar And &HFF0
        sOperator = "combine_var('^'"
    Case Else
        Exit Function
    End Select
    pvExecuteElse uProgram, lPos, "vb_" & sOperator & ", " & sPlaces & ")"
    pvCalculateVariants = True
End Function

'--- conversions from or to a String, an object or a Variant
Private Function pvConvertOwned(uProgram As UcsProgram, ByVal lPos As Long, ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum) As Boolean
    Dim lPlace          As Long
    Dim sSlot           As String
    Dim sName           As String
    Dim eSlot           As UcsDataTypeEnum

    pvConvertOwned = True
    lPlace = m_lDepth - 1
    sSlot = pvGetPlace(lPlace)
    eSlot = GetSlotType(uProgram.Types, eFrom)
    If eFrom = eTo Then
        Exit Function
    ElseIf eTo = ucsTypVar And pvIsNumber(eFrom) Then
        pvAdd pvGetSlotAccess(eFrom) & "(" & sSlot & " + 8) = " & m_aStack(lPlace).Text & ";"
        pvAdd "I4(" & sSlot & ") = " & GetVariantKind(eFrom) & ";"
    ElseIf eTo = ucsTypVar And (eSlot = ucsTypStr Or eSlot = ucsTypObj) Then
        pvOwnText lPlace
        pvAdd "I4(" & sSlot & " + 8) = I4(" & sSlot & "); I4(" & sSlot & ") = " & GetVariantKind(eSlot) & ";"
    ElseIf eTo = ucsTypStr And (eFrom = ucsTypLong Or eFrom = ucsTypInt Or eFrom = ucsTypByte) Then
        sName = pvGetTempName(ucsTypPtr, lPlace)
        pvNeedTemp ucsTypPtr, sName
        pvNeedShort lPlace
        pvAdd sName & " = vb_format_i4(&x" & lPlace & ", " & m_aStack(lPlace).Text & ");"
        m_lDepth = lPlace
        pvPushText sName, ucsOwnBorrowed, HasTemp:=True
        Exit Function
    ElseIf eFrom = ucsTypVar And (eTo = ucsTypLong Or eTo = ucsTypInt Or eTo = ucsTypByte Or eTo = ucsTypBool Or eTo = ucsTypDbl) Then
        sName = pvGetResultTemp(eTo, 1)
        pvExecuteElse uProgram, lPos, "vb_var_" & Choose(eTo + 1, "bool", "u1", "i2", "i4", vbNullString, vbNullString, "r8") & "(" & sSlot & ", &" & sName & ")"
        Exit Function
    ElseIf eFrom = ucsTypVar And (eTo = ucsTypStr Or eTo = ucsTypObj) Then
        pvExecuteElse uProgram, lPos, "VT(" & sSlot & ") == " & GetVariantKind(eTo) & " && ((I4(" & sSlot & ") = I4(" & sSlot & " + 8)), 1)"
        Exit Function
    Else
        pvConvertOwned = False
        Exit Function
    End If
    '--- now a Variant
    m_lDepth = lPlace
    pvPushTemp ucsTypVar
End Function

'--- the last value goes to a place that PushNothing has left for it
Private Sub pvMoveDown(ByVal lIndex As Long)
    Dim uTop            As UcsStackEntry
    Dim lDepth          As Long
    Dim sName           As String

    pvOwnText m_lDepth - 1
    uTop = pvPop()
    lDepth = m_lDepth
    m_lDepth = lIndex
    If pvIsNumber(uTop.DataType) Then
        sName = pvPushTemp(uTop.DataType)
        pvAdd sName & " = " & uTop.Text & ";"
    Else
        m_aStack(lIndex).DataType = uTop.DataType
        pvAdd "MOVE(" & pvGetPlace(lIndex) & ", " & pvGetPlace(lDepth) & ")"
    End If
    m_lDepth = lDepth
End Sub

'--- a local variable becomes empty, or gets the UDT from the stack
Private Sub pvGenerateRelease(uProgram As UcsProgram, ByVal lSlot As Long, ByVal bStore As Boolean)
    Dim eType           As UcsDataTypeEnum
    Dim sSlot           As String

    eType = uProgram.Procedures(m_lProcedure).Locals(lSlot).DataType
    If Not HasOwnedValue(eType) Then
        Exit Sub
    End If
    sSlot = pvGetLocal(lSlot)
    pvOwnTexts m_lDepth
    pvAdd pvGetRelease(uProgram, eType, sSlot)
    If bStore Then
        m_lDepth = m_lDepth - 1
        pvAdd "I4(" & sSlot & ") = I4(" & pvGetPlace(m_lDepth) & ");"
    Else
        pvAdd "CLEAR(" & sSlot & ")"
    End If
    pvFinishObjects
End Sub

'--- releases the value in a slot
Private Function pvGetRelease(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum, sSlot As String) As String
    Select Case GetSlotType(uProgram.Types, eType)
    Case ucsTypStr
        pvGetRelease = "RELEASE_TEXT(" & sSlot & ")"
    Case ucsTypObj
        pvGetRelease = "RELEASE_OBJECT(" & sSlot & ")"
    Case ucsTypVar
        pvGetRelease = "RELEASE_VAR(" & sSlot & ")"
    Case Else
        pvGetRelease = "RELEASE(" & eType & ", " & sSlot & ")"
    End Select
End Function

Private Function pvGetFieldOffset(uProgram As UcsProgram, ByVal lField As Long) As Long
    pvGetFieldOffset = uProgram.Types(lField \ LNG_TYPE_FACTOR).Fields(lField Mod LNG_TYPE_FACTOR).Offset
End Function

'--- instructions that have a member for each type. False if the VM has to do it
Private Function pvGenerateFamily(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long) As Boolean
    Dim eFamily         As UcsOpcodeEnum
    Dim eType           As UcsDataTypeEnum
    Dim uTop            As UcsStackEntry
    Dim sName           As String

    eFamily = eOpcode And &HFF0
    eType = eOpcode And &HF
    If eFamily = 0 Or eFamily > (ucsOpcStoreIndLong And &HFF0) Or eFamily = (ucsOpcOnError And &HFF0) Or Not pvIsNumber(eType) Then
        Exit Function
    End If
    pvGenerateFamily = True
    With uProgram.Procedures(m_lProcedure)
        Select Case eFamily
        Case ucsOpcPushLong And &HFF0
            pvPush eType, pvGetLong(lOperand)
        Case ucsOpcPopLong And &HFF0
            m_lDepth = m_lDepth - 1
        Case ucsOpcLoadLocalLong And &HFF0
            If m_aInMemory(lOperand) Then
                sName = pvPushTemp(eType)
                pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetLocal(lOperand) & ");"
            Else
                pvPush eType, "l" & lOperand
            End If
        Case ucsOpcStoreLocalLong And &HFF0
            uTop = pvPop()
            If m_aInMemory(lOperand) Then
                pvAdd pvGetSlotAccess(eType) & "(" & pvGetLocal(lOperand) & ") = " & uTop.Text & ";"
            Else
                pvChangeVariable "l" & lOperand
                pvAdd "l" & lOperand & " = " & uTop.Text & ";"
            End If
        Case ucsOpcLoadGlobalLong And &HFF0
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(G(" & m_aOffsets(lOperand) & "));"
        Case ucsOpcStoreGlobalLong And &HFF0
            uTop = pvPop()
            pvAdd pvGetSlotAccess(eType) & "(G(" & m_aOffsets(lOperand) & ")) = " & uTop.Text & ";"
        Case ucsOpcLoadRefLong And &HFF0
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetPointer(lOperand) & ");"
        Case ucsOpcStoreRefLong And &HFF0
            uTop = pvPop()
            pvAdd pvGetAccess(eType) & "(" & pvGetPointer(lOperand) & ") = " & uTop.Text & ";"
        Case ucsOpcLoadIndLong And &HFF0
            uTop = pvPop()
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & uTop.Text & ");"
        Case ucsOpcStoreIndLong And &HFF0
            uTop = pvPop()
            m_lDepth = m_lDepth - 1
            pvAdd pvGetAccess(eType) & "(" & uTop.Text & ") = " & m_aStack(m_lDepth).Text & ";"
        Case ucsOpcConvLong And &HFF0
            If pvIsNumber(lOperand) Then
                pvGenerateConversion lOperand, eType, lPos
            Else
                pvGenerateFamily = False
            End If
        Case Else
            pvGenerateCalculation eOpcode, eFamily, eType, lPos
        End Select
    End With
End Function

'--- the address in a parameter
Private Function pvGetPointer(ByVal lSlot As Long) As String
    If m_aInMemory(lSlot) Then
        pvGetPointer = "I4(" & pvGetLocal(lSlot) & ")"
    Else
        pvGetPointer = "l" & lSlot
    End If
End Function

'--- numbers

Private Function pvGetLong(ByVal lValue As Long) As String
    If lValue = &H80000000 Then
        pvGetLong = "(-2147483647 - 1)"
    ElseIf lValue < 0 Then
        pvGetLong = "(" & lValue & ")"
    Else
        pvGetLong = lValue
    End If
End Function

'--- whole numbers as text, the bits of all others
Private Function pvGetConstant(vValue As Variant) As String
    Dim dblValue        As Double
    Dim lCount          As Long
    Dim cyValue         As Currency

    If VarType(vValue) <> vbCurrency Then
        dblValue = vValue
        If dblValue = Int(dblValue) And Abs(dblValue) < 1000000000# Then
            pvGetConstant = "(" & CLng(dblValue) & ".0" & IIf(VarType(vValue) = vbSingle, "f", vbNullString) & ")"
            Exit Function
        End If
    End If
    lCount = IIf(VarType(vValue) = vbSingle, 1, 2)
    If m_lConstants + 1 > UBound(m_aConstants) Then
        ReDim Preserve m_aConstants(0 To 2 * m_lConstants + 1) As Long
    End If
    If VarType(vValue) = vbCurrency Then
        cyValue = vValue
        Call CopyMemory(VarPtr(m_aConstants(m_lConstants)), VarPtr(cyValue), 8)
    Else
        pvCopyNumber dblValue, lCount
    End If
    pvGetConstant = Split("R4 R8 I8")(IIf(VarType(vValue) = vbCurrency, 2, lCount - 1)) & "(k + " & m_lConstants & ")"
    m_lConstants = m_lConstants + lCount
End Function

Private Sub pvCopyNumber(ByVal dblValue As Double, ByVal lCount As Long)
    Dim sngValue        As Single

    If lCount = 1 Then
        sngValue = dblValue
        Call CopyMemory(VarPtr(m_aConstants(m_lConstants)), VarPtr(sngValue), 4)
    Else
        Call CopyMemory(VarPtr(m_aConstants(m_lConstants)), VarPtr(dblValue), 8)
    End If
End Sub

'--- one or two numbers of the same type
Private Sub pvGenerateCalculation(ByVal eOpcode As UcsOpcodeEnum, ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, ByVal lPos As Long)
    Dim uRight          As UcsStackEntry
    Dim uLeft           As UcsStackEntry
    Dim sOperator       As String
    Dim sName           As String
    Dim sText           As String

    uRight = pvPop()
    If eFamily = (ucsOpcNotLong And &HFF0) Then
        If LenB(uRight.Condition) <> 0 Then
            pvPushCondition "!(" & uRight.Condition & ")", HasTemp:=uRight.HasTemp, HasOther:=False
        Else
            pvPush eType, IIf(eType = ucsTypByte, "(255 ^ ", "(~") & uRight.Text & ")", HasTemp:=uRight.HasTemp
        End If
        Exit Sub
    ElseIf eFamily = (ucsOpcNegLong And &HFF0) Then
        If eType = ucsTypSng Or eType = ucsTypDbl Or eType = ucsTypDate Then
            pvPush eType, "(-" & uRight.Text & ")", HasTemp:=uRight.HasTemp
            Exit Sub
        End If
        sName = pvPushTemp(eType)
        m_bHasFailures = True
        If eType = ucsTypLong Then
            pvAdd "NEG_I4(" & sName & ", " & uRight.Text & ", " & lPos & ")"
        ElseIf eType = ucsTypCur Then
            pvAdd "SUB_I8(" & sName & ", 0, " & uRight.Text & ", " & lPos & ")"
        Else
            pvAdd "NARROW_I2(" & sName & ", -" & uRight.Text & ", " & lPos & ")"
        End If
        Exit Sub
    End If
    uLeft = pvPop()
    Select Case eFamily
    Case ucsOpcEqLong And &HFF0
        sOperator = " == "
    Case ucsOpcNeLong And &HFF0
        sOperator = " != "
    Case ucsOpcLtLong And &HFF0
        sOperator = " < "
    Case ucsOpcLeLong And &HFF0
        sOperator = " <= "
    Case ucsOpcGtLong And &HFF0
        sOperator = " > "
    Case ucsOpcGeLong And &HFF0
        sOperator = " >= "
    End Select
    If LenB(sOperator) <> 0 Then
        pvPushCondition uLeft.Text & sOperator & uRight.Text, HasTemp:=uLeft.HasTemp, HasOther:=uRight.HasTemp
        Exit Sub
    End If
    Select Case eFamily
    Case ucsOpcAndLong And &HFF0
        sText = "(" & uLeft.Text & " & " & uRight.Text & ")"
        sOperator = " & "
    Case ucsOpcOrLong And &HFF0
        sText = "(" & uLeft.Text & " | " & uRight.Text & ")"
        sOperator = " | "
    Case ucsOpcXorLong And &HFF0
        sText = "(" & uLeft.Text & " ^ " & uRight.Text & ")"
    Case ucsOpcEqvLong And &HFF0
        sText = "(~(" & uLeft.Text & " ^ " & uRight.Text & "))"
    Case ucsOpcImpLong And &HFF0
        sText = "(~" & uLeft.Text & " | " & uRight.Text & ")"
    End Select
    If LenB(sText) <> 0 Then
        If LenB(sOperator) <> 0 And LenB(uLeft.Condition) <> 0 And LenB(uRight.Condition) <> 0 Then
            pvPushCondition "(" & uLeft.Condition & ")" & sOperator & "(" & uRight.Condition & ")", HasTemp:=uLeft.HasTemp, HasOther:=uRight.HasTemp
        Else
            If eType = ucsTypByte Then
                sText = "(" & sText & " & 255)"
            End If
            pvPush eType, sText, HasTemp:=uLeft.HasTemp, HasOther:=uRight.HasTemp
        End If
        Exit Sub
    End If
    sName = pvPushTemp(eType)
    m_bHasFailures = True
    pvAdd pvGetArithmetic(eOpcode, eFamily, eType, sName, uLeft.Text, uRight.Text, lPos)
End Sub

Private Sub pvPushCondition(sCondition As String, ByVal HasTemp As Boolean, ByVal HasOther As Boolean)
    pvPush ucsTypBool, "(-(" & sCondition & "))", Condition:=sCondition, HasTemp:=HasTemp, HasOther:=HasOther
End Sub

'--- a line that checks the result
Private Function pvGetArithmetic(ByVal eOpcode As UcsOpcodeEnum, ByVal eFamily As UcsOpcodeEnum, ByVal eType As UcsDataTypeEnum, sName As String, sLeft As String, sRight As String, ByVal lPos As Long) As String
    Dim lIdx            As Long
    Dim sOperator       As String
    Dim sMacro          As String

    lIdx = (eFamily - (ucsOpcAddLong And &HFF0)) \ 16
    sOperator = Mid$("+-*/", lIdx + 1, 1)
    Select Case eType
    Case ucsTypLong
        sMacro = Split("ADD SUB MUL - IDIV MOD")(lIdx) & "_I4(%1, %2, %3, %4)"
    Case ucsTypInt, ucsTypByte
        Select Case eFamily
        Case ucsOpcIDivInt And &HFF0
            sMacro = "DIV_SMALL(%1, %2, %3, %4)"
            If eType = ucsTypInt Then
                sMacro = sMacro & " NARROW_I2(%1, %1, %4)"
            End If
        Case ucsOpcModInt And &HFF0
            sMacro = "MOD_SMALL(%1, %2, %3, %4)"
        Case Else
            sMacro = IIf(eType = ucsTypInt, "NARROW_I2", "NARROW_U1") & "(%1, %2 " & sOperator & " %3, %4)"
        End Select
    Case ucsTypCur
        sMacro = Split("ADD_I8(%1, %2, %3, %4)|SUB_I8(%1, %2, %3, %4)|MUL_I8(%1, %2, %3, %5, %4)", "|")(lIdx)
    Case ucsTypSng
        If eFamily = (ucsOpcDivSng And &HFF0) Then
            sMacro = "DIV_R4(%1, %2, %3, %4)"
        ElseIf eFamily = (ucsOpcPowSng And &HFF0) Then
            sMacro = "e = VB_ERR_OVERFLOW;"
        Else
            sMacro = "CALC_R4(%1, %2, " & sOperator & ", %3, %5, %4)"
        End If
    Case Else
        If eFamily = (ucsOpcPowDbl And &HFF0) Then
            sMacro = "POW_R8(%1, %2, %3, %5, %4)"
        Else
            sMacro = "CALC_R8(%1, %2, " & sOperator & ", %3, %5, %4)"
        End If
    End Select
    pvGetArithmetic = Replace(Replace(Replace(Replace(Replace(sMacro, "%5", eOpcode), "%4", lPos), "%3", sRight), "%2", sLeft), "%1", sName)
End Function

Private Sub pvGenerateConversion(ByVal eFrom As UcsDataTypeEnum, ByVal eTo As UcsDataTypeEnum, ByVal lPos As Long)
    Dim uTop            As UcsStackEntry
    Dim bWhole          As Boolean
    Dim sText           As String
    Dim sMacro          As String
    Dim sName           As String

    uTop = pvPop()
    bWhole = (eFrom <= ucsTypPtr)
    Select Case eTo
    Case ucsTypBool
        If eFrom = ucsTypBool Then
            sText = uTop.Text
        Else
            pvPushCondition uTop.Text & " != 0", HasTemp:=uTop.HasTemp, HasOther:=False
            Exit Sub
        End If
    Case ucsTypByte
        If eFrom = ucsTypBool Then
            sText = "(" & uTop.Text & " & 255)"
        ElseIf eFrom = ucsTypByte Then
            sText = uTop.Text
        ElseIf bWhole Then
            sMacro = "NARROW_U1(%1, %2, %4)"
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "ROUND_I4(%1, %2, -0.5, 255.5, %4)"
        End If
    Case ucsTypInt
        If eFrom < ucsTypLong Then
            sText = uTop.Text
        ElseIf bWhole Then
            sMacro = "NARROW_I2(%1, %2, %4)"
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "ROUND_I4(%1, %2, -32768.5, 32767.5, %4)"
        End If
    Case ucsTypLong, ucsTypPtr
        If bWhole Then
            sText = uTop.Text
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "ROUND_I4(%1, %2, -2147483648.5, 2147483647.5, %4)"
        End If
    Case ucsTypSng
        If bWhole Then
            sText = "((vb_r4)" & uTop.Text & ")"
        ElseIf eFrom = ucsTypSng Then
            sText = uTop.Text
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "NARROW_R4(%1, %2, %4)"
        End If
    Case ucsTypDbl
        If bWhole Or eFrom = ucsTypSng Then
            sText = "((vb_r8)" & uTop.Text & ")"
        ElseIf eFrom <> ucsTypCur Then
            sText = uTop.Text
        End If
    Case ucsTypCur
        If bWhole Then
            sText = "VB_MUL(" & uTop.Text & ", 10000)"
        ElseIf eFrom = ucsTypCur Then
            sText = uTop.Text
        End If
    Case ucsTypDate
        If eFrom < ucsTypLong Then
            sText = "((vb_r8)" & uTop.Text & ")"
        ElseIf eFrom = ucsTypDate Then
            sText = uTop.Text
        End If
    End Select
    If LenB(sText) <> 0 Then
        pvPush eTo, sText, HasTemp:=uTop.HasTemp
        Exit Sub
    End If
    If LenB(sMacro) = 0 Then
        sMacro = "CONVERT(%1, %2, " & eFrom & ", " & eTo & ", %4, " & pvGetSlotAccess(eFrom) & ", " & pvGetAccess(eTo) & ")"
    End If
    sName = pvPushTemp(eTo)
    m_bHasFailures = True
    pvAdd Replace(Replace(Replace(sMacro, "%4", lPos), "%2", uTop.Text), "%1", sName)
End Sub

'--- calls

Private Sub pvGenerateCall(uProgram As UcsProgram, ByVal lPos As Long, ByVal lCallee As Long, ByVal bMethod As Boolean)
    Dim lFirst          As Long
    Dim eResult         As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim sArguments      As String
    Dim sName           As String

    m_bHasCalls = True
    m_bHasFailures = True
    lFirst = m_lDepth - uProgram.Procedures(lCallee).ParamCount
    If bMethod Then
        pvAdd "if (I4(" & pvGetPlace(lFirst) & ") == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
    End If
    If Not m_aInfo(lCallee).HasCode Then
        pvExecute uProgram, lPos
        Exit Sub
    End If
    pvOwnTexts lFirst
    eResult = ucsTypNone
    If uProgram.Procedures(lCallee).ResultSlot >= 0 Then
        eResult = pvGetSlotType(uProgram, lCallee, uProgram.Procedures(lCallee).ResultSlot)
    End If
    If m_aInfo(lCallee).InSlots Then
        pvSpill lFirst
        pvAdd "CHECK(" & lPos & ", p" & lCallee & "(" & pvGetPlace(lFirst) & "))"
        m_lDepth = lFirst
        pvPushSlot eResult
        Exit Sub
    End If
    For lIdx = lFirst To m_lDepth - 1
        sArguments = sArguments & ", " & m_aStack(lIdx).Text
    Next
    m_lDepth = lFirst
    If eResult = ucsTypNone Then
        pvAdd "CHECK(" & lPos & ", p" & lCallee & "(" & Mid$(sArguments, 3) & "))"
    Else
        '--- a variable whose address is not used can stay in a register
        sName = pvPushTemp(eResult)
        pvAdd "{ " & pvGetTypeText(eResult) & " r; CHECK(" & lPos & ", p" & lCallee & "(" & Mid$(sArguments & ", &r", 3) & ")) " & sName & " = r; }"
    End If
End Sub

'--- On Error and Resume. h is where errors continue, hs is set while one is handled at the statement ep
Private Sub pvGenerateHandling(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long)
    Select Case eOpcode
    Case ucsOpcSetLine
        If m_bHasHandler Then
            pvAdd "ln = " & lOperand & ";"
        End If
    Case ucsOpcOnError, ucsOpcOnErrorNext, ucsOpcOnErrorOff
        If m_bHasHandler Then
            pvAdd "h = " & IIf(eOpcode = ucsOpcOnError, CStr(lOperand), IIf(eOpcode = ucsOpcOnErrorNext, "VB_NEXT", "0")) & ";"
        End If
        pvAdd "vm.clear();"
    Case Else
        m_bHasFailures = True
        pvAdd "if (!hs) FAIL(" & lPos & ", VB_ERR_RESUME)"
        pvAdd "hs = 0;"
        pvAdd "vm.clear();"
        If eOpcode = ucsOpcResumeAt Then
            pvJumpTo lOperand, vbNullString
        Else
            pvAdd "p = " & IIf(eOpcode = ucsOpcResume, "ep", "vm.next(" & m_lProcedure & ", ep)") & ";"
            pvAdd "goto again;"
        End If
        m_bReachable = False
    End Select
End Sub

'--- the parts around the instructions

Private Sub pvGenerateStart(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lSize As Long, cLines As Collection)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim vElem           As Variant
    Dim bSlots          As Boolean
    Dim cValues         As Collection

    bSlots = m_aInfo(lProcedure).InSlots
    If m_lConstants > 0 Then
        Set cValues = New Collection
        For lIdx = 0 To m_lConstants - 1
            cValues.Add pvGetLong(m_aConstants(lIdx))
        Next
        cLines.Add "    static VB_ALIGN const vb_i4 k[] = { " & ConcatCollection(cValues, ", ") & " };"
    End If
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .LocalCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lIdx)
            If m_aInMemory(lIdx) Then
                m_bUsesSlots = True
            ElseIf Not m_aInMemory(lIdx) And lIdx >= .ParamCount Then
                cLines.Add "    " & pvGetTypeText(eType) & " l" & lIdx & " = 0;"
            ElseIf Not m_aInMemory(lIdx) And bSlots Then
                cLines.Add "    " & pvGetTypeText(eType) & " l" & lIdx & " = " & pvGetAccess(eType) & "(b + " & lIdx * LNG_SLOT_SIZE & ");"
            End If
        Next
        For Each vElem In m_cTemps
            cLines.Add "    " & vElem & ";"
        Next
        If m_bUsesMe Then
            cLines.Add "    vb_ptr me = I4(b);"
        End If
        cLines.Add "    vb_i4 e = 0, p = 0;"
        If m_bHasHandler Then
            cLines.Add "    vb_i4 h = 0, hs = 0, ep = 0, ln = 0;"
        End If
        If m_bUsesSlots Then
            cLines.Add "    vb_ptr t = vb_top;"
            If Not bSlots Then
                cLines.Add "    vb_ptr b = t;"
            End If
        End If
        If m_bHasCalls Or m_bUsesSlots Then
            cLines.Add "    vb_i4 s;"
            If m_bUsesSlots Then
                cLines.Add "    if ((vb_u4)&s < (vb_u4)vm.limit || b + " & lSize & " > vm.stack_end) return VB_ERR_STACK;"
                cLines.Add "    vb_top = b + " & lSize & ";"
            Else
                cLines.Add "    if ((vb_u4)&s < (vb_u4)vm.limit) return VB_ERR_STACK;"
            End If
        End If
        For lIdx = 0 To .LocalCount - 1
            If m_aInMemory(lIdx) Then
                eType = pvGetSlotType(uProgram, lProcedure, lIdx)
                If lIdx < .ParamCount Then
                    If Not bSlots Then
                        cLines.Add "    " & pvGetSlotAccess(eType) & "(b + " & lIdx * LNG_SLOT_SIZE & ") = l" & lIdx & ";"
                    End If
                Else
                    cLines.Add "    CLEAR(b + " & lIdx * LNG_SLOT_SIZE & ")"
                    If Not .Locals(lIdx).IsByRef Then
                        If pvNeedsMemory(uProgram.Types, .Locals(lIdx).DataType) Then
                            cLines.Add "    I4(b + " & lIdx * LNG_SLOT_SIZE & ") = vm.allocate(" & .Locals(lIdx).DataType & ");"
                        End If
                    End If
                End If
            End If
        Next
    End With
End Sub

Private Function pvNeedsMemory(aTypes() As UcsTypeInfo, ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetTypeKind(aTypes, eType)
    Case ucsKndRecord, ucsKndFixedString
        pvNeedsMemory = True
    Case ucsKndArray
        pvNeedsMemory = (aTypes(eType).DimCount > 0)
    End Select
End Function

Private Sub pvGenerateEnd(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim cRelease        As Collection
    Dim lIdx            As Long
    Dim lResult         As Long
    Dim eResult         As UcsDataTypeEnum
    Dim lCount          As Long
    Dim bSlots          As Boolean
    Dim sRelease        As String

    '--- the arguments are released after the variables
    Set cRelease = New Collection
    bSlots = m_aInfo(lProcedure).InSlots
    With uProgram.Procedures(lProcedure)
        lResult = .ResultSlot
        For lIdx = .ParamCount To .LocalCount - 1
            pvAddRelease uProgram, .Locals(lIdx), lIdx, lResult, cRelease
        Next
        For lIdx = 0 To .ParamCount - 1
            pvAddRelease uProgram, .Locals(lIdx), lIdx, lResult, cRelease
        Next
        If lResult >= 0 Then
            eResult = pvGetSlotType(uProgram, lProcedure, lResult)
            If HasOwnedValue(.Locals(lResult).DataType) Then
                sRelease = pvGetRelease(uProgram, .Locals(lResult).DataType, "b + " & lResult * LNG_SLOT_SIZE)
            End If
        End If
    End With
    cLines.Add "done:;"
    For lIdx = 1 To cRelease.Count
        cLines.Add "    " & cRelease.Item(lIdx)
    Next
    If lResult >= 0 Then
        If bSlots And m_aInMemory(lResult) Then
            If lResult > 0 Then
                lCount = IIf(eResult = ucsTypVar, 1, 0)
                For lIdx = 0 To lCount
                    cLines.Add "    I8(b + " & lIdx * 8 & ") = I8(b + " & (lResult * LNG_SLOT_SIZE + lIdx * 8) & ");"
                Next
            End If
        ElseIf bSlots Then
            cLines.Add "    " & pvGetSlotAccess(eResult) & "(b) = l" & lResult & ";"
        ElseIf m_aInMemory(lResult) Then
            cLines.Add "    *r = " & pvGetAccess(eResult) & "(b + " & lResult * LNG_SLOT_SIZE & ");"
        Else
            cLines.Add "    *r = l" & lResult & ";"
        End If
    End If
    If m_bHasHandler Then
        cLines.Add "    if (hs) vm.clear();"
    End If
    If m_bUsesSlots Then
        cLines.Add "    vb_top = t;"
        cLines.Add "    if (VB_PENDING() && (e = vm.finish()) != 0) {"
        If LenB(sRelease) <> 0 Then
            cLines.Add "        " & Replace(sRelease, "b + " & lResult * LNG_SLOT_SIZE & ")", "b)")
        End If
        If bSlots Then
            cLines.Add "        vb_drop = b;"
        End If
        cLines.Add "        return e;"
        cLines.Add "    }"
    End If
    cLines.Add "    return 0;"
    If m_bHasFailures Then
        pvGenerateFailure uProgram, lProcedure, cRelease, sRelease, cLines
    End If
    If m_bHasFailures Or m_bHasEnd Then
        cLines.Add "leave:;"
        If m_bUsesSlots Then
            cLines.Add "    vb_top = t;"
        End If
        cLines.Add "    return e;"
    End If
    If m_bHasHandler Then
        cLines.Add "again:;"
        cLines.Add "    switch (p) {"
        For lIdx = 0 To uProgram.Procedures(lProcedure).CodeSize - 1
            If m_aTargets(lIdx) Then
                cLines.Add "    case " & lIdx & ": goto L" & lIdx & ";"
            End If
        Next
        cLines.Add "    }"
        cLines.Add "    goto done;"
    End If
End Sub

Private Sub pvAddRelease(uProgram As UcsProgram, uVariable As UcsVariable, ByVal lSlot As Long, ByVal lResult As Long, cRelease As Collection)
    If HasOwnedValue(uVariable.DataType) And Not uVariable.IsByRef And lSlot <> lResult Then
        cRelease.Add pvGetRelease(uProgram, uVariable.DataType, "b + " & lSlot * LNG_SLOT_SIZE)
    End If
End Sub

'--- after an error e at the position p
Private Sub pvGenerateFailure(uProgram As UcsProgram, ByVal lProcedure As Long, cRelease As Collection, sRelease As String, cLines As Collection)
    Dim vElem           As Variant

    cLines.Add "fail:;"
    cLines.Add "    if (e == VB_END) goto leave;"
    If m_bHasOwned Then
        cLines.Add "    vm.drop(" & lProcedure & ", p, VB_TOP(b));"
    End If
    If m_bHasHandler Then
        cLines.Add "    if (h != 0 && !hs) {"
        cLines.Add "        ep = vm.handle(" & lProcedure & ", p, VB_TOP(b), e, ln);"
        cLines.Add "        if (h == VB_NEXT) p = vm.next(" & lProcedure & ", ep); else { p = h; hs = 1; }"
        cLines.Add "        if (VB_PENDING()) vm.finish();"
        cLines.Add "        goto again;"
        cLines.Add "    }"
    End If
    cLines.Add "    vm.fault(" & lProcedure & ", p);"
    For Each vElem In cRelease
        cLines.Add "    " & vElem
    Next
    If LenB(sRelease) <> 0 Then
        cLines.Add "    " & sRelease
    End If
    If m_aInfo(lProcedure).InSlots Then
        cLines.Add "    vb_drop = b;"
    End If
End Sub
