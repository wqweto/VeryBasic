Attribute VB_Name = "mdNativeCode"
'=========================================================================
'
' VeryBasic
'
' Makes C code from the bytecode of a program. Numbers are in C variables,
' other values stay in slots and the functions of the VM work with them. The
' runtime itself is made with functions of own.h instead of a VM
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

'--- files and names
Private Const STR_HEADER                As String = "native.h"
Private Const STR_OWN_HEADER            As String = "own.h"
Private Const STR_PROGRAM_HEADER        As String = "program.h"
Private Const STR_OWN_LIBRARY           As String = "own"
Private Const STR_MEMORY                As String = "g_uMem"
Private Const STR_REGISTER              As String = "OwnRegister"
Private Const STR_REPORT                As String = "OwnReportFault"
Private Const STR_GET_VALUE             As String = "OwnGetValue"
Private Const STR_PUT_VALUE             As String = "OwnPutValue"
Private Const STR_FIND_FUNCTION         As String = "OwnFindFunction"
Private Const STR_TO_ANSI               As String = "OwnRecordToAnsi"
Private Const STR_FROM_ANSI             As String = "OwnAnsiToRecord"
Private Const STR_ERROR_TEXT            As String = "OwnErrDescription"
Public Const STR_NATIVE_START           As String = "vb_start"
'--- expressions
Private Const LNG_MAX_EXPRESSION        As Long = 200
'--- Select Case
Private Const LNG_MIN_SWITCH            As Long = 4
Private Const LNG_MAX_RANGE             As Long = 256
'--- own functions
Private Const LNG_OWN_ARGUMENTS         As Long = 8
Private Const LNG_OWN_STACK             As Long = &H1000000
Private Const LNG_POOL_SIZE             As Long = 1024
Private Const LNG_MAX_CHECKED           As Long = 40

'--- program
Private m_aInfo()                   As UcsNativeInfo
Private m_aOffsets()                As Long
Private m_lSlotSize                 As Long
Private m_lObjectHeader             As Long
Private m_bOwn                      As Boolean
Private m_bDirect                   As Boolean
'--- names and tables of a program without a VM
Private m_aNames()                  As String
Private m_lOtherNames               As Long
Private m_lPoolSize                 As Long
Private m_lPools                    As Long
Private m_lLastPool                 As Long
Private m_cNameLines                As Collection
Private m_aShared()                 As UcsSharedClassType
Private m_lShared                   As Long
Private m_aLibraryTexts(0 To 2)     As String
Private m_aIsListed()               As Boolean
'--- memory operands
Private m_cMemory                   As Collection
Private m_eMemory                   As UcsDataTypeEnum
Private m_sMemory                   As String
'--- current procedure
Private m_lProcedure                As Long
Private m_lLocals                   As Long
Private m_lNext                     As Long
Private m_lLock                     As Long
Private m_bReachable                As Boolean
Private m_aTargets()                As Boolean
Private m_aReferences()             As Long
Private m_aInSwitch()               As Boolean
'--- its values
Private m_aStack()                  As UcsStackEntry
Private m_lDepth                    As Long
Private m_aStates()                 As String
Private m_aInMemory()               As Boolean
Private m_aDrops()                  As String
'--- its text
Private m_cBody                     As Collection
Private m_cTemps                    As Collection
Private m_aTexts()                  As Boolean
Private m_cTexts                    As Collection
Private m_aConstants()              As Long
Private m_lConstants                As Long
'--- what it needs
Private m_bUsesSlots                As Boolean
Private m_bUsesMe                   As Boolean
Private m_bHasOwned                 As Boolean
Private m_bHasCalls                 As Boolean
Private m_bHasHandler               As Boolean
Private m_bHasFailures              As Boolean
Private m_bHasEnd                   As Boolean

'--- InSlots is for a procedure that gets its arguments in slots, because the VM has to release some of them
Private Type UcsNativeInfo
    HasCode             As Boolean
    InSlots             As Boolean
    IsCallback          As Boolean
    IsBound             As Boolean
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

'=========================================================================
' Functions
'=========================================================================

'--- the C code for a program that is ready to be built, line by line. The result is the number of its functions
Public Function GenerateNativeCode(uProgram As UcsProgram, cLines As Collection, Optional ByVal Unchecked As Boolean, Optional ByVal IsRuntime As Boolean, Optional ByVal IsDirect As Boolean, Optional ByVal IsWindowed As Boolean, Optional ByVal IsLibrary As Boolean, Optional ByVal HasMemory As Boolean, Optional ByVal PoolSize As Long) As Long
    Dim sText           As String
    Dim lIdx            As Long
    Dim lSize           As Long

    m_bOwn = IsRuntime Or IsDirect
    m_bDirect = IsDirect
    m_lPoolSize = IIf(PoolSize > 0, PoolSize, LNG_POOL_SIZE)
    m_lSlotSize = GetSlotSize()
    '--- LNG_OBJECT_HEADER of the target
    m_lObjectHeader = 16 + 2 * GetPointerSize()
    pvReadProcedures uProgram
    If Unchecked Then
        cLines.Add "#define VB_UNCHECKED"
    End If
    If m_bDirect Then
        cLines.Add "#define VB_DIRECT"
    End If
    If m_bDirect And IsLibrary Then
        cLines.Add "#define VB_LIBRARY"
    ElseIf m_bDirect Then
        m_lShared = 0
    End If
    GetLibraryText STR_HEADER, sText
    cLines.Add sText
    If m_bOwn Then
        GetLibraryText STR_OWN_HEADER, sText
        cLines.Add sText
    End If
    If m_bDirect Then
        GetLibraryText STR_PROGRAM_HEADER, sText
        cLines.Add sText
    End If
    ReDim m_aOffsets(0 To uProgram.GlobalCount) As Long
    For lIdx = 0 To uProgram.GlobalCount - 1
        m_aOffsets(lIdx) = lSize
        lSize = lSize + GetGlobalSlots(uProgram.Types, uProgram.Globals(lIdx).DataType) * m_lSlotSize
    Next
    pvReadMemory uProgram, IsRuntime Or IsDirect Or HasMemory
    cLines.Add "static VB_ALIGN vb_i4 vb_globals[" & (lSize \ 4 + 4) & "];"
    cLines.Add "#define G(n) ((vb_ptr)vb_globals + n)"
    cLines.Add vbNullString
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            cLines.Add pvGetPrototype(uProgram, lIdx) & ";"
        End If
        If m_aInfo(lIdx).IsCallback Then
            cLines.Add pvGetCallback(uProgram, lIdx) & ";"
        End If
    Next
    If m_bDirect Then
        pvAddTables uProgram, cLines
    End If
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            pvGenerateProcedure uProgram, lIdx, cLines
            GenerateNativeCode = GenerateNativeCode + 1
        End If
    Next
    If m_bDirect Then
        pvAddPlaces uProgram, cLines
        pvGenerateProgramStart uProgram, IsWindowed Or IsLibrary, cLines
        If IsLibrary Then
            pvGenerateLibraryStart uProgram, cLines
        End If
    ElseIf m_bOwn Then
        pvGenerateRuntimeStart uProgram, IsLibrary, cLines
    Else
        pvGenerateEntries uProgram, cLines
    End If
    Set m_cBody = Nothing
    Set m_cTemps = Nothing
End Function

Private Sub pvReadProcedures(uProgram As UcsProgram)
    Dim lIdx            As Long
    Dim lStart          As Long
    Dim lParam          As Long
    Dim lPos            As Long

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
            lPos = 0
            Do While lPos < .CodeSize And m_bOwn
                If .Code(lPos) = ucsOpcProcAddress Then
                    m_aInfo(.Code(lPos + 1)).IsCallback = True
                ElseIf .Code(lPos) = ucsOpcMethodAddress Then
                    pvBindProcedure uProgram, .Code(lPos + 1)
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
End Sub

'--- the class of the object chooses the procedure, when others implement this one
Private Sub pvBindProcedure(uProgram As UcsProgram, ByVal lProcedure As Long)
    Dim eType           As UcsDataTypeEnum
    Dim lIdx            As Long

    m_aInfo(lProcedure).IsBound = True
    For eType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(eType).Kind = ucsKndClass Then
            For lIdx = 1 To uProgram.Types(eType).MethodCount
                If uProgram.Types(eType).Methods(lIdx).Target = lProcedure Then
                    m_aInfo(uProgram.Types(eType).Methods(lIdx).Procedure).IsBound = True
                End If
            Next
        End If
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
    pvGetAccess = Split("I2 U1 I2 I4 P R4 R8 I8 R8")(eType)
End Function

Private Function pvGetSlotAccess(ByVal eType As UcsDataTypeEnum) As String
    pvGetSlotAccess = Split("I4 I4 I4 I4 P R4 R8 I8 R8")(eType)
End Function

'--- a text or an object is an address
Private Function pvGetValueAccess(ByVal eType As UcsDataTypeEnum) As String
    If pvIsNumber(eType) Then
        pvGetValueAccess = pvGetSlotAccess(eType)
    Else
        pvGetValueAccess = "P"
    End If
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

'--- the functions that the VM calls, and the table with them
Private Sub pvGenerateEntries(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long
    Dim cNames          As Collection

    Set cNames = New Collection
    For lIdx = 1 To uProgram.ProcedureCount
        If Not m_aInfo(lIdx).HasCode Then
            cNames.Add "    0,"
        Else
            cNames.Add "    (vb_ptr)e" & lIdx & ","
            pvAddEntry uProgram, lIdx, cLines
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

'--- a procedure with its arguments and its result in slots
Private Sub pvAddEntry(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lParam          As Long
    Dim sArguments      As String
    Dim eType           As UcsDataTypeEnum

    If m_aInfo(lProcedure).InSlots Then
        cLines.Add "static vb_i4 VB_ENTRY e" & lProcedure & "(vb_ptr b) { return p" & lProcedure & "(b); }"
        Exit Sub
    End If
    With uProgram.Procedures(lProcedure)
        For lParam = 0 To .ParamCount - 1
            sArguments = sArguments & ", " & pvGetAccess(pvGetSlotType(uProgram, lProcedure, lParam)) & "(b + " & lParam * m_lSlotSize & ")"
        Next
        If .ResultSlot >= 0 Then
            eType = pvGetSlotType(uProgram, lProcedure, .ResultSlot)
            cLines.Add "static vb_i4 VB_ENTRY e" & lProcedure & "(vb_ptr b) { " & pvGetTypeText(eType) & " r = 0; vb_i4 e = p" & lProcedure & "(" & Mid$(sArguments & ", &r", 3) & "); " & pvGetSlotAccess(eType) & "(b) = r; return e; }"
        Else
            cLines.Add "static vb_i4 VB_ENTRY e" & lProcedure & "(vb_ptr b) { return p" & lProcedure & "(" & Mid$(sArguments, 3) & "); }"
        End If
    End With
End Sub

'--- the runtime calls functions of its own source, whose arguments are above the stack
Private Sub pvGenerateProcedure(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim lStatement      As Long
    Dim sState          As String
    Dim bFailures       As Boolean
    Dim lSize           As Long

    m_lProcedure = lProcedure
    m_lLock = 0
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
        ReDim m_aDrops(0 To .CodeSize) As String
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
                sState = pvGetStackState()
                bFailures = m_bHasFailures
                m_bHasFailures = False
                If Not pvGenerateSwitch(uProgram.Procedures(lProcedure), lPos) Then
                    pvGenerateInstruction uProgram, lPos
                End If
                If m_bHasFailures Then
                    m_aDrops(lPos) = sState
                End If
                m_bHasFailures = m_bHasFailures Or bFailures
            End If
            lPos = m_lNext
        Loop
        '--- a handler can be the only way to the slots
        m_bUsesSlots = m_bUsesSlots Or m_bHasHandler
        For lIdx = 0 To .LocalCount - 1
            m_bUsesSlots = m_bUsesSlots Or m_aInMemory(lIdx)
        Next
        lSize = (.LocalCount + .MaxStack + 1 + IIf(m_bOwn, LNG_OWN_ARGUMENTS, 0)) * m_lSlotSize
    End With
    cLines.Add vbNullString
    If m_bOwn And m_bHasHandler Then
        pvAddStatements uProgram.Procedures(lProcedure), lProcedure, cLines
    End If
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
    ReDim m_aReferences(0 To uProcedure.CodeSize) As Long
    ReDim m_aInSwitch(0 To uProcedure.CodeSize) As Boolean
    ReDim m_aStates(0 To uProcedure.CodeSize) As String
    ReDim m_aInMemory(0 To uProcedure.LocalCount + 4) As Boolean
    Do While lPos < uProcedure.CodeSize
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdTarget
            m_aTargets(uProcedure.Code(lPos + 1)) = True
            m_aReferences(uProcedure.Code(lPos + 1)) = m_aReferences(uProcedure.Code(lPos + 1)) + 1
        Case ucsOpdSlot
            Select Case uProcedure.Code(lPos) And LNG_OPCODE_FAMILY
            Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY, ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY, ucsOpcLoadRefLong And LNG_OPCODE_FAMILY, ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
                '--- numbers can use a C variable, for the others the VM looks at the slot
                If Not pvIsNumber(uProcedure.Code(lPos) And LNG_OPCODE_TYPE) Then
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
            m_aReferences(uProcedure.Statements(lIdx).Position) = m_aReferences(uProcedure.Statements(lIdx).Position) + 1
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
    pvGetLocal = "b + " & lSlot * m_lSlotSize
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
            pvAdd "P(" & pvGetPlace(m_lDepth - 1) & ") = 0;"
        End If
    End With
End Sub

'--- the address of the first character
Private Function pvGetText(ByVal lIndex As Long) As String
    pvGetText = m_aStack(lIndex).Text
    If m_aStack(lIndex).Owner = ucsOwnSlot Then
        pvGetText = "P(" & pvGetPlace(lIndex) & ")"
    End If
End Function

'--- the value gets a slot of its own before the variable changes
Private Sub pvOwnText(ByVal lIndex As Long)
    Dim sSlot           As String

    With m_aStack(lIndex)
        If .DataType = ucsTypStr And .Owner <> ucsOwnSlot Then
            sSlot = "P(" & pvGetPlace(lIndex) & ")"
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
    If IsNull(uProcedure.Constants(lConstant)) Then
        pvGetConstantText = "0"
        Exit Function
    End If
    pvGetConstantText = "t" & m_lProcedure & "_" & lConstant
    If Not m_aTexts(lConstant) Then
        m_aTexts(lConstant) = True
        pvAddTextConstant m_cTexts, pvGetConstantText, CStr(uProcedure.Constants(lConstant))
    End If
    pvGetConstantText = "(vb_ptr)" & pvGetConstantText & ".s"
End Function

'--- the address of a variable with an array that is part of the C code. In front of the array is the type of its elements, as
'--- Windows keeps it
Private Function pvGetConstantArray(uProcedure As UcsProcedure, ByVal lConstant As Long) As String
    Dim vArray          As Variant
    Dim lKind           As Long
    Dim lCount          As Long
    Dim lFirst          As Long
    Dim lSize           As Long
    Dim cValues         As Collection
    Dim lIdx            As Long
    Dim aData()         As Long
    Dim lpData          As LongPtr
    Dim sName           As String

    sName = "k" & m_lProcedure & "_" & lConstant
    pvGetConstantArray = "((vb_ptr)&" & sName & "p)"
    If m_aTexts(lConstant) Then
        Exit Function
    End If
    m_aTexts(lConstant) = True
    vArray = uProcedure.Constants(lConstant)
    lKind = VarType(vArray) And Not vbArray
    lFirst = LBound(vArray)
    lCount = UBound(vArray) - lFirst + 1
    Set cValues = New Collection
    If lKind = vbString Then
        lSize = GetPointerSize()
        For lIdx = lFirst To UBound(vArray)
            pvAddTextConstant m_cTexts, sName & "_" & lIdx - lFirst, CStr(vArray(lIdx))
            cValues.Add "(vb_ptr)" & sName & "_" & lIdx - lFirst & ".s"
        Next
        m_cTexts.Add "static const vb_ptr " & sName & "d[] = { " & ConcatCollection(cValues, ", ") & " };"
    Else
        lSize = Choose(lKind + 1, 0, 0, 2, 4, 4, 8, 8, 8, 0, 0, 0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 8)
        ReDim aData(0 To lCount * lSize \ 4) As Long
        lpData = pvGetArrayData(vArray)
        If lpData <> 0 Then
            Call CopyMemory(VarPtr(aData(0)), lpData, lCount * lSize)
        End If
        For lIdx = 0 To UBound(aData)
            cValues.Add pvGetLong(aData(lIdx))
        Next
        m_cTexts.Add "static const VB_ALIGN vb_i4 " & sName & "d[] = { " & ConcatCollection(cValues, ", ") & " };"
    End If
    '--- Windows writes in it while it copies the array
    m_cTexts.Add "static struct { vb_i4 pad[3]; vb_i4 kind; vb_u2 dims; vb_u2 flags; vb_i4 size; vb_i4 locks; vb_ptr data; vb_i4 count; vb_i4 first; } " & _
        sName & " = { { 0, 0, 0 }, " & lKind & ", 1, 0x92, " & lSize & ", 0, (vb_ptr)" & sName & "d, " & lCount & ", " & lFirst & " };"
    m_cTexts.Add "static const vb_ptr " & sName & "p = (vb_ptr)&" & sName & ".dims;"
End Function

'--- where the elements of an array in a Variant are
Private Function pvGetArrayData(vArray As Variant) As LongPtr
    Dim lpArray         As LongPtr

    Call CopyMemory(VarPtr(lpArray), VarPtr(vArray) + 8, LenB(lpArray))
    If lpArray <> 0 Then
        Call CopyMemory(VarPtr(pvGetArrayData), lpArray + 8 + LenB(lpArray), LenB(lpArray))
    End If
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
    If m_bOwn Then
        pvExecuteOwn uProgram, lPos, m_lDepth - lPops, ePush
        Exit Sub
    End If
    m_bHasFailures = True
    pvAdd "CHECK(" & lPos & ", vm.execute(" & (m_aInfo(m_lProcedure).CodeStart + lPos) & ", VB_TOP(b) + " & (uProgram.Procedures(m_lProcedure).LocalCount + m_lDepth - 1) * (m_lSlotSize \ 4) & ", VB_TOP(b)))"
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
    Dim lSlot           As Long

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
        If LenB(m_sMemory) <> 0 And lOperand >= uProgram.Procedures(m_lProcedure).ParamCount And uProgram.Procedures(m_lProcedure).Locals(lOperand).DataType = m_eMemory Then
            '--- With g_uMem
            pvPush ucsTypPtr, m_sMemory
        ElseIf uProgram.Procedures(m_lProcedure).Locals(lOperand).IsByRef And Not m_aInMemory(lOperand) Then
            pvPush ucsTypPtr, "l" & lOperand
        Else
            sName = pvPushTemp(ucsTypPtr)
            pvAdd sName & " = P(" & pvGetLocal(lOperand) & ");"
        End If
    Case ucsOpcFieldRef
        uTop = pvPop()
        pvPush ucsTypPtr, "(" & uTop.Text & " + " & pvGetFieldOffset(uProgram, lOperand) & ")", HasTemp:=uTop.HasTemp
    Case ucsOpcMeFieldRef
        m_bUsesMe = True
        pvPush ucsTypPtr, "(me + " & (pvGetFieldOffset(uProgram, lOperand) + m_lObjectHeader) & ")"
    Case ucsOpcObjectFieldRef, ucsOpcCheckRef
        pvUseTemp m_lDepth - 1
        uTop = pvPop()
        m_bHasFailures = True
        pvAdd "if (" & uTop.Text & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
        If eOpcode = ucsOpcCheckRef Then
            pvPush ucsTypPtr, uTop.Text, HasTemp:=True
        Else
            pvPush ucsTypPtr, "(" & uTop.Text & " + " & (pvGetFieldOffset(uProgram, lOperand) + m_lObjectHeader) & ")", HasTemp:=True
        End If
    Case ucsOpcPushNothing
        pvPushTemp ucsTypObj
        pvAdd "P(" & pvGetPlace(m_lDepth - 1) & ") = 0;"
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
        pvExecuteElse uProgram, lPos, "P(" & m_aStack(m_lDepth - 1).Text & ") != 0"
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
    Case ucsOpcArrayLock
        '--- the next instruction stores the result
        m_lLock = lPos
        lSlot = uProgram.Procedures(m_lProcedure).Code(lPos + 3)
        pvAdd pvGetRelease(uProgram, uProgram.Procedures(m_lProcedure).Locals(lSlot).DataType, pvGetLocal(lSlot))
        pvAdd "LOCK_ARRAY(" & pvGetLocal(lSlot) & ", " & m_aStack(m_lDepth - 1).Text & ")"
    Case ucsOpcClearLocal, ucsOpcStoreRecord
        pvGenerateRelease uProgram, lOperand, eOpcode = ucsOpcStoreRecord
    Case ucsOpcPushSng, ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate
        pvPush eOpcode And LNG_OPCODE_TYPE, pvGetConstant(uProgram.Procedures(m_lProcedure).Constants(lOperand))
    Case Else
        If eOpcode = ucsOpcStoreLocalArr And lPos = m_lLock + 2 And lPos > 2 Then
            m_lDepth = m_lDepth - 1
        ElseIf pvGenerateFamily(uProgram, eOpcode, lOperand, lPos) Then
            '--- done
        ElseIf Not pvGenerateOwned(uProgram, eOpcode, lOperand, lPos) Then
            pvExecute uProgram, lPos
        End If
    End Select
End Sub

'--- the whole numbers of a Select Case. The comparisons after the first one are then without code, except where
'--- something else jumps to them
Private Function pvGenerateSwitch(uProcedure As UcsProcedure, ByVal lPos As Long) As Boolean
    Dim lSlot           As Long
    Dim eType           As UcsDataTypeEnum
    Dim lNext           As Long
    Dim cCases          As Collection
    Dim cPlaces         As Collection
    Dim lTest           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lJump           As Long
    Dim vElem           As Variant

    eType = uProcedure.Code(lPos) And LNG_OPCODE_TYPE
    If (uProcedure.Code(lPos) And LNG_OPCODE_FAMILY) <> (ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY) Or eType < ucsTypByte Or eType > ucsTypLong Or m_aInSwitch(lPos) Then
        Exit Function
    End If
    lSlot = uProcedure.Code(lPos + 1)
    Set cCases = New Collection
    Set cPlaces = New Collection
    lNext = lPos
    Do While pvReadCase(uProcedure, lNext, lSlot, eType, lTest, lFirst, lLast, lJump)
        m_aInSwitch(lTest) = True
        If lNext <> lPos And m_aReferences(lNext) = 1 Then
            cPlaces.Add lNext
        End If
        If uProcedure.Code(lJump) = ucsOpcJumpIf Then
            pvAddCases cCases, lFirst, lLast, uProcedure.Code(lJump + 1)
            lNext = lJump + 2
        Else
            pvAddCases cCases, lFirst, lLast, lJump + 2
            lNext = uProcedure.Code(lJump + 1)
        End If
    Loop
    If cCases.Count < LNG_MIN_SWITCH Then
        Exit Function
    End If
    pvSettleStack
    pvAdd "switch (" & IIf(m_aInMemory(lSlot), pvGetAccess(eType) & "(" & pvGetLocal(lSlot) & ")", "l" & lSlot) & ") {"
    For Each vElem In cPlaces
        m_aTargets(vElem) = False
    Next
    For Each vElem In cCases
        pvJumpTo CLng(vElem(1)), "case " & pvGetLong(vElem(0)) & ": "
        m_aTargets(vElem(1)) = True
    Next
    pvJumpTo lNext, "default: "
    m_aTargets(lNext) = True
    pvAdd "}"
    m_bReachable = False
    pvGenerateSwitch = True
End Function

'--- the first place with a value counts
Private Sub pvAddCases(cCases As Collection, ByVal lFirst As Long, ByVal lLast As Long, ByVal lTarget As Long)
    Dim lIdx            As Long
    Dim lValue          As Long
    Dim vElem           As Variant
    Dim bKnown          As Boolean

    For lIdx = 0 To lLast - lFirst
        lValue = lFirst + lIdx
        bKnown = False
        For Each vElem In cCases
            If vElem(0) = lValue Then
                bKnown = True
                Exit For
            End If
        Next
        If Not bKnown Then
            cCases.Add Array(lValue, lTarget)
        End If
    Next
End Sub

'--- a comparison with one value or with a range, and a jump after it. Test is where it starts
Private Function pvReadCase(uProcedure As UcsProcedure, ByVal lPos As Long, ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, lTest As Long, lFirst As Long, lLast As Long, lJump As Long) As Boolean
    lTest = lPos
    If uProcedure.Code(lTest) = ucsOpcStmt Then
        lTest = lTest + 1
    End If
    lJump = lTest + 5
    If pvIsComparison(uProcedure, lTest, lSlot, eType, ucsOpcEqLong And LNG_OPCODE_FAMILY) Then
        lFirst = uProcedure.Code(lTest + 3)
        lLast = lFirst
    ElseIf pvIsComparison(uProcedure, lTest, lSlot, eType, ucsOpcGeLong And LNG_OPCODE_FAMILY) Then
        If Not pvIsComparison(uProcedure, lTest + 5, lSlot, eType, ucsOpcLeLong And LNG_OPCODE_FAMILY) Then
            Exit Function
        End If
        lFirst = uProcedure.Code(lTest + 3)
        lLast = uProcedure.Code(lTest + 8)
        If uProcedure.Code(lTest + 10) <> ucsOpcAndBool Or lLast < lFirst Or CDbl(lLast) - lFirst >= LNG_MAX_RANGE Then
            Exit Function
        End If
        lJump = lTest + 11
    Else
        Exit Function
    End If
    pvReadCase = (uProcedure.Code(lJump) = ucsOpcJumpIf Or uProcedure.Code(lJump) = ucsOpcJumpIfNot)
End Function

'--- LoadLocal, Push and the comparison, all for the same type
Private Function pvIsComparison(uProcedure As UcsProcedure, ByVal lPos As Long, ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum, ByVal eFamily As UcsOpcodeEnum) As Boolean
    If lPos + 6 < uProcedure.CodeSize Then
        If uProcedure.Code(lPos) = (ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY) + eType And uProcedure.Code(lPos + 1) = lSlot Then
            If uProcedure.Code(lPos + 2) = (ucsOpcPushLong And LNG_OPCODE_FAMILY) + eType Then
                pvIsComparison = (uProcedure.Code(lPos + 4) = eFamily + eType)
            End If
        End If
    End If
End Function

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
    If m_bDirect Then
        '--- an event, and its parameters as a handler has them
        pvAdd "CHECK(" & lPos & ", x_next_event(b, " & m_lProcedure & ", " & IIf(uProgram.Procedures(m_lProcedure).ParamCount > 0, "a" & m_lProcedure, "0") & ", " & uProgram.Procedures(m_lProcedure).ParamCount & "))"
        Exit Sub
    End If
    pvAdd "CHECK(" & lPos & ", vm.execute_whole(" & m_lProcedure & ", " & lPos & ", VB_TOP(b) + " & (uProgram.Procedures(m_lProcedure).LocalCount - 1) * (m_lSlotSize \ 4) & ", VB_TOP(b)))"
End Sub

'--- True for a Declare whose arguments C can pass, see mdNative for the text
Private Function pvIsDirectCall(sText As String) As Boolean
    Dim aParts()        As String

    aParts = Split(sText, "|")
    If Not aParts(1) Like "*[VPE]*" And Not aParts(0) Like "*[MH]*" Then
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
    Case "N", "T", "U", "J", "V", "E"
        pvGetNativeType = "vb_ptr"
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

    aParts = Split(uProgram.Procedures(m_lProcedure).Constants(lOperand), "|")
    If m_bDirect And (Not uProgram.Procedures(m_lProcedure).IsLibrary Or Not pvIsDirectCall(Join(aParts, "|"))) Then
        pvGenerateOutsideCall uProgram, aParts, lPos
        Exit Sub
    ElseIf Not pvIsDirectCall(Join(aParts, "|")) Then
        If m_bOwn Then
            pvAddMissing "Declare " & aParts(2)
        Else
            pvExecuteWhole uProgram, lPos
        End If
        Exit Sub
    End If
    Set cSpills = New Collection
    For lIdx = 0 To Len(aParts(1)) - 2
        sKind = Mid$(aParts(1), lIdx + 1, 1)
        sTypes = sTypes & ", " & pvGetNativeType(sKind)
        eType = pvGetSlotType(uProgram, m_lProcedure, lIdx)
        If m_aInMemory(lIdx) Then
            sArguments = sArguments & ", " & pvGetValueAccess(eType) & "(" & pvGetLocal(lIdx) & ")"
        ElseIf sKind = "T" Then
            sArguments = sArguments & ", P(l" & lIdx & ")"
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
            sResult = pvGetValueAccess(pvGetSlotType(uProgram, m_lProcedure, lResult)) & "(" & pvGetLocal(lResult) & ") = "
        End If
    End If
    If m_bOwn And aParts(3) = STR_OWN_LIBRARY Then
        pvAdd sResult & aParts(2) & "(" & Mid$(sArguments, 3) & ");"
        Exit Sub
    End If
    m_cTemps.Add "static " & pvGetNativeType(sKind, IsResult:=True) & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *f)(" & Mid$(sTypes, 3) & ")"
    If m_bOwn Then
        m_bHasFailures = True
        pvAdd "if (f == 0) CHECK(" & lPos & ", own_find((vb_ptr *)&f, """ & aParts(3) & """, """ & aParts(2) & """))"
        pvAdd sResult & "f(" & Mid$(sArguments, 3) & ");"
        pvAdd "vb_dll_error = f_GetLastError();"
        Exit Sub
    End If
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

'--- a function of a DLL or an object file, or a method of an interface, from a program without a VM. All arguments are in the
'--- order of the parameters, see mdNative for the letters
Private Sub pvGenerateOutsideCall(uProgram As UcsProgram, aParts() As String, ByVal lPos As Long)
    Dim bAnsi           As Boolean
    Dim bStatus         As Boolean
    Dim bResult         As Boolean
    Dim sResultKind     As String
    Dim lResult         As Long
    Dim sResult         As String
    Dim lIdx            As Long
    Dim sKind           As String
    Dim eType           As UcsDataTypeEnum
    Dim sValue          As String
    Dim sTypes          As String
    Dim sArguments      As String
    Dim cBefore         As Collection
    Dim cAfter          As Collection
    Dim sFunction       As String
    Dim sPointer        As String
    Dim vElem           As Variant
    Dim bChecked        As Boolean

    bAnsi = (InStr(aParts(0), "A") <> 0)
    bStatus = (InStr(aParts(0), "H") <> 0)
    bResult = (InStr(aParts(0), "R") <> 0)
    sResultKind = Right$(aParts(1), 1)
    lResult = uProgram.Procedures(m_lProcedure).ResultSlot
    m_bHasFailures = True
    m_bHasCalls = True
    Set cBefore = New Collection
    Set cAfter = New Collection
    For lIdx = 0 To Len(aParts(1)) - 2
        sKind = Mid$(aParts(1), lIdx + 1, 1)
        eType = pvGetSlotType(uProgram, m_lProcedure, lIdx)
        If m_aInMemory(lIdx) Then
            sValue = pvGetValueAccess(eType) & "(" & pvGetLocal(lIdx) & ")"
        Else
            sValue = "l" & lIdx
        End If
        Select Case sKind
        Case "V"
            sTypes = sTypes & ", vb_variant"
            sArguments = sArguments & ", *(vb_variant *)(" & pvGetLocal(lIdx) & ")"
        Case "T", "U"
            sTypes = sTypes & ", vb_ptr"
            If bAnsi Then
                m_cTemps.Add "vb_ptr z" & lIdx
                cBefore.Add "z" & lIdx & " = own_to_ansi(P(" & sValue & "));"
                sArguments = sArguments & IIf(sKind = "T", ", z", ", (vb_ptr)&z") & lIdx
                cAfter.Add "own_from_ansi(" & sValue & ", z" & lIdx & ");"
            Else
                sArguments = sArguments & IIf(sKind = "T", ", P(" & sValue & ")", ", " & sValue)
            End If
        Case "E"
            sTypes = sTypes & ", vb_ptr"
            m_cTemps.Add "vb_ptr z" & lIdx
            eType = uProgram.Procedures(m_lProcedure).Locals(lIdx).DataType
            cBefore.Add "z" & lIdx & " = 0;"
            cBefore.Add "CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, STR_TO_ANSI) & "(" & sValue & ", " & eType & ", (vb_ptr)&z" & lIdx & "))"
            sArguments = sArguments & ", z" & lIdx
            cAfter.Add "CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, STR_FROM_ANSI) & "((vb_ptr)&z" & lIdx & ", " & eType & ", " & sValue & "))"
            cAfter.Add "RELEASE_TEXT((vb_ptr)&z" & lIdx & ")"
        Case Else
            sTypes = sTypes & ", " & pvGetNativeType(sKind)
            sArguments = sArguments & ", " & sValue
        End Select
    Next
    If lResult >= 0 Then
        sResult = pvGetLocal(lResult)
        If bResult Then
            sTypes = sTypes & ", vb_ptr"
            sArguments = sArguments & ", " & IIf(sResultKind = "E", "P(" & sResult & ")", sResult)
        End If
    End If
    If LenB(sTypes) = 0 Then
        sTypes = ", void"
    End If
    If bStatus Then
        sKind = "vb_i4"
    ElseIf sResultKind = "V" Then
        sKind = "vb_variant"
    Else
        sKind = pvGetNativeType(sResultKind, IsResult:=True)
    End If
    sPointer = sKind & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *"
    If InStr(aParts(0), "M") <> 0 Then
        sValue = "P(" & pvGetLocal(0) & ")"
        pvAdd "if (" & sValue & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
        sFunction = "((" & sPointer & ")(" & Mid$(sTypes, 3) & "))P(P(" & sValue & ") + " & aParts(3) & "))"
    ElseIf aParts(3) = STR_LINKED_LIBRARY Then
        m_cTexts.Add "extern vb_ptr vb_links[];"
        sFunction = "((" & sPointer & ")(" & Mid$(sTypes, 3) & "))vb_links[" & aParts(2) & "])"
    Else
        m_cTemps.Add "static " & sPointer & "f)(" & Mid$(sTypes, 3) & ")"
        Set m_cNameLines = m_cTexts
        m_cTexts.Add "static vb_ptr k" & m_lProcedure & "[2];"
        sValue = "k" & m_lProcedure & "[0] = " & pvGetNameText(aParts(3)) & "; k" & m_lProcedure & "[1] = " & pvGetNameText(aParts(2)) & ";"
        pvAdd "if (f == 0) { " & sValue & " CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, STR_FIND_FUNCTION) & "((vb_ptr)&k" & m_lProcedure & "[0], (vb_ptr)&k" & m_lProcedure & "[1], " & CLng(bAnsi) & ", (vb_ptr)&f)) }"
        sFunction = "f"
    End If
    If aParts(1) Like "*P?" Then
        Set cBefore = New Collection
        Set cAfter = New Collection
    End If
    For Each vElem In cBefore
        pvAdd CStr(vElem)
    Next
    If aParts(1) Like "*P?" Then
        pvAdd "CHECK(" & lPos & ", own_call_rest((vb_ptr)" & sFunction & ", " & Abs(InStr(aParts(0), "C") <> 0) & ", """ & aParts(1) & """, " & Abs(bAnsi) & ", b, " & pvGetResultCode(sResultKind) & ", " & IIf(lResult >= 0, sResult, "0") & "))"
    Else
        bChecked = (sFunction = "f" And GetPointerSize() = 4 And InStr(aParts(1), "V") = 0 And Len(aParts(1)) <= LNG_MAX_CHECKED)
        If bChecked Then
            pvAdd "if (!g) {"
            pvAddFirstCall uProgram, aParts, sTypes, sArguments, lPos
            pvAdd "} else {"
        End If
        sFunction = sFunction & "(" & Mid$(sArguments, 3) & ")"
        If bStatus Then
            m_cTemps.Add "vb_i4 y"
            pvAdd "y = " & sFunction & ";"
        ElseIf lResult < 0 Then
            pvAdd sFunction & ";"
        ElseIf sResultKind = "V" Then
            pvAdd "RELEASE_VAR(" & sResult & ") *(vb_variant *)(" & sResult & ") = " & sFunction & ";"
        ElseIf m_aInMemory(lResult) Then
            pvAdd pvGetValueAccess(pvGetSlotType(uProgram, m_lProcedure, lResult)) & "(" & sResult & ") = " & sFunction & ";"
        Else
            pvAdd "l" & lResult & " = " & sFunction & ";"
        End If
        If InStr(aParts(0), "M") = 0 Then
            pvAdd "vb_dll_error = f_GetLastError();"
        End If
        If bChecked Then
            pvAdd "}"
        End If
        pvAdd "if (vb_refused != 0) { vb_refused = 0; FAIL(" & lPos & ", VB_ERR_THREAD) }"
    End If
    For Each vElem In cAfter
        pvAdd CStr(vElem)
    Next
    If sResultKind = "T" And bAnsi And lResult >= 0 Then
        pvAdd "{ vb_ptr w = P(" & sResult & "); P(" & sResult & ") = 0; own_from_ansi(" & sResult & ", w); }"
    End If
    If bResult Then
        If sResultKind = "O" Or sResultKind = "I" Then
            pvAdd "I4(" & sResult & ") = I2(" & sResult & ");"
        ElseIf sResultKind = "B" Then
            pvAdd "I4(" & sResult & ") = U1(" & sResult & ");"
        End If
    End If
    If bStatus Then
        If bResult And sResultKind <> "E" Then
            pvAdd "if (y < 0) P(" & sResult & ") = 0;"
        End If
        eType = uProgram.Procedures(m_lProcedure).Locals(0).DataType
        Set m_cNameLines = m_cTexts
        sValue = "0"
        If eType >= LNG_TYPE_FIRST Then
            sValue = "CLASS(" & eType & ")->interface_id"
        End If
        pvAdd "CHECK(" & lPos & ", own_take_status(P(" & pvGetLocal(0) & "), " & sValue & ", " & pvGetNameText(aParts(2)) & ", y))"
    End If
End Sub

'--- the first call on x86, see own_call_first
Private Sub pvAddFirstCall(uProgram As UcsProgram, aParts() As String, sTypes As String, sArguments As String, ByVal lPos As Long)
    Dim aTypes()        As String
    Dim aValues()       As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lResult         As Long
    Dim sKind           As String

    aTypes = Split(sTypes, ", ")
    aValues = Split(sArguments, ", ")
    lCount = UBound(aValues)
    m_cTemps.Add "static vb_i4 g"
    pvAdd "vb_i8 w[" & lCount + 1 + Abs(lCount < 0) & "];"
    pvAdd "g = 1;"
    For lIdx = 1 To lCount
        pvAdd "w[" & lIdx - 1 & "] = 0; *(" & aTypes(lIdx) & " *)&w[" & lIdx - 1 & "] = " & aValues(lIdx) & ";"
    Next
    If lCount < 0 Then
        lCount = 0
    End If
    lResult = uProgram.Procedures(m_lProcedure).ResultSlot
    sKind = Right$(aParts(1), 1)
    '--- a function with a status gets the address for its result as the last argument
    pvAdd "CHECK(" & lPos & ", own_call_first((vb_ptr)f, " & Abs(InStr(aParts(0), "C") <> 0) & ", """ & Left$(aParts(1), Len(aParts(1)) - 1) & "N"", " & lCount & ", " & IIf(InStr(aParts(0), "H") <> 0, 3, pvGetResultCode(sKind)) & ", w))"
    If InStr(aParts(0), "H") <> 0 Then
        pvAdd "y = (vb_i4)w[" & lCount & "];"
    ElseIf lResult >= 0 Then
        sKind = "*(" & pvGetNativeType(sKind, IsResult:=True) & " *)&w[" & lCount & "];"
        If m_aInMemory(lResult) Then
            pvAdd pvGetValueAccess(pvGetSlotType(uProgram, m_lProcedure, lResult)) & "(" & pvGetLocal(lResult) & ") = " & sKind
        Else
            pvAdd "l" & lResult & " = " & sKind
        End If
    End If
End Sub

'--- the type of a Variant for the result of a call
Private Function pvGetResultCode(sKind As String) As Long
    Select Case sKind
    Case "-"
        pvGetResultCode = 0
    Case "S"
        pvGetResultCode = 4
    Case "R", "D"
        pvGetResultCode = 5
    Case "C"
        pvGetResultCode = 6
    Case "L", "O", "I", "B"
        pvGetResultCode = 3
    Case Else
        pvGetResultCode = IIf(GetPointerSize() = 8, 20, 3)
    End Select
End Function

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
    lCount = pvFindMemory(sBase)
    If lCount > 0 And lDims = 1 Then
        pvAdd sName & " = (vb_ptr)((vb_uptr)" & m_aStack(lFirst).Text & " * " & lCount & ");"
        Exit Sub
    End If
    pvAdd "{ vb_u4 x, n = 0;"
    If eOpcode = ucsOpcFixedRef Then
        With uProgram.Types(lOperand)
            For lIdx = lDims - 1 To 0 Step -1
                lCount = .Bounds(2 * lIdx + 1) - .Bounds(2 * lIdx) + 1
                pvAdd "x = (vb_u4)" & m_aStack(lFirst + lIdx).Text & " - (vb_u4)" & pvGetLong(.Bounds(2 * lIdx)) & "; if (VB_OUTSIDE(x >= " & lCount & "u)) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = " & IIf(lIdx = lDims - 1, vbNullString, "n * " & lCount & " + ") & "x;"
            Next
            pvAdd sName & " = " & sBase & " + (vb_ptr)(n * " & GetTypeSize(uProgram.Types, .ElementType) & "); }"
        End With
    Else
        pvAdd "vb_ptr v = P(" & sBase & "); if (v == 0 || VT(v) != " & lDims & ") FAIL(" & lPos & ", VB_ERR_SUBSCRIPT)"
        For lIdx = 0 To lDims - 1
            pvAdd "x = (vb_u4)" & m_aStack(lFirst + lDims - 1 - lIdx).Text & " - (vb_u4)A_FIRST(v, " & lIdx & "); if (VB_OUTSIDE(x >= (vb_u4)A_COUNT(v, " & lIdx & "))) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = " & IIf(lIdx = 0, vbNullString, "n * A_COUNT(v, " & lIdx & ") + ") & "x;"
        Next
        pvAdd sName & " = A_DATA(v) + (vb_ptr)((vb_uptr)n * A_SIZE(v)); }"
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
        pvAdd "{ vb_ptr w = P(" & pvGetPlace(lLeft) & "); CHECK(" & lPos & ", vb_concat(" & pvGetPlace(lLeft) & ", " & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ")) if (w != 0) vm.free_text(w); }"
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
            sLine = "{ vb_ptr w = P(" & pvGetPlace(lFirst) & "); " & sLine & " if (w != 0) vm.free_text(w); }"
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
        pvAdd "if ((vb_u4)" & m_aStack(lFirst).Text & " < 128) { P(" & pvGetPlace(lFirst) & ") = 0; CHARACTER(" & sName & ", x" & lFirst & ", " & m_aStack(lFirst).Text & ") } else {"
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
        sName = pvGetResultTemp(ePush, 1)
        pvAdd sName & " = " & IIf(eBuiltin = ucsBltStrPtr, "P(" & m_aStack(lFirst).Text & ")", m_aStack(lFirst).Text) & ";"
        m_lDepth = lFirst
        pvPushTemp ePush
    Case ucsBltLBound, ucsBltUBound
        sName = pvGetResultTemp(ucsTypLong, lPops)
        m_bHasFailures = True
        pvAdd "{ vb_ptr v = P(" & m_aStack(lFirst).Text & "); vb_i4 n = " & m_aStack(lFirst + 1).Text & "; if (v == 0 || n < 1 || n > VT(v)) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = VT(v) - n; " & sName & " = A_FIRST(v, n)" & IIf(eBuiltin = ucsBltUBound, " + A_COUNT(v, n) - 1", vbNullString) & "; }"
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

    eFamily = eOpcode And LNG_OPCODE_FAMILY
    eType = eOpcode And LNG_OPCODE_TYPE
    If eFamily = 0 Or eFamily > (ucsOpcStoreIndLong And LNG_OPCODE_FAMILY) Or eFamily = (ucsOpcOnError And LNG_OPCODE_FAMILY) Then
        Exit Function
    ElseIf eType = ucsTypArr And eFamily <> (ucsOpcPopLong And LNG_OPCODE_FAMILY) Then
        Exit Function
    End If
    Select Case eFamily
    Case ucsOpcPopLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGeneratePop(lPos, eType)
    Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, pvGetLocal(lOperand))
    Case ucsOpcLoadGlobalLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, "G(" & m_aOffsets(lOperand) & ")")
    Case ucsOpcLoadRefLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, pvGetPointer(lOperand))
    Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, m_aStack(m_lDepth - 1).Text, IsIndirect:=True)
    Case ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, pvGetLocal(lOperand))
    Case ucsOpcStoreGlobalLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, "G(" & m_aOffsets(lOperand) & ")")
    Case ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, pvGetPointer(lOperand))
    Case ucsOpcStoreIndLong And LNG_OPCODE_FAMILY
        pvGenerateOwned = pvGenerateStore(uProgram, lPos, eType, m_aStack(m_lDepth - 1).Text, IsIndirect:=True)
    Case ucsOpcConvLong And LNG_OPCODE_FAMILY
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
    If m_bOwn Then
        Exit Sub
    End If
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
        pvPushText "P(" & sAddress & ")", ucsOwnBorrowed, HasTemp:=bTemp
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
        If eFamily = (ucsOpcEqLong And LNG_OPCODE_FAMILY) Or eFamily = (ucsOpcNeLong And LNG_OPCODE_FAMILY) Then
            pvAdd sName & " = " & IIf(eFamily = (ucsOpcEqLong And LNG_OPCODE_FAMILY), "-", "~-") & "vb_same(" & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ");"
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
    Case ucsOpcEqLong And LNG_OPCODE_FAMILY
        pvGetComparison = " == "
    Case ucsOpcNeLong And LNG_OPCODE_FAMILY
        pvGetComparison = " != "
    Case ucsOpcLtLong And LNG_OPCODE_FAMILY
        pvGetComparison = " < "
    Case ucsOpcLeLong And LNG_OPCODE_FAMILY
        pvGetComparison = " <= "
    Case ucsOpcGtLong And LNG_OPCODE_FAMILY
        pvGetComparison = " > "
    Case ucsOpcGeLong And LNG_OPCODE_FAMILY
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
    If eFamily = (ucsOpcNegVar And LNG_OPCODE_FAMILY) Or eFamily = (ucsOpcNotVar And LNG_OPCODE_FAMILY) Then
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
    Case ucsOpcAddVar And LNG_OPCODE_FAMILY
        sOperator = "calculate_var('+'"
    Case ucsOpcSubVar And LNG_OPCODE_FAMILY
        sOperator = "calculate_var('-'"
    Case ucsOpcMulVar And LNG_OPCODE_FAMILY
        sOperator = "calculate_var('*'"
    Case ucsOpcDivVar And LNG_OPCODE_FAMILY
        sOperator = "calculate_var('/'"
    Case ucsOpcIDivVar And LNG_OPCODE_FAMILY
        sOperator = "combine_var('\\'"
    Case ucsOpcModVar And LNG_OPCODE_FAMILY
        sOperator = "combine_var('%'"
    Case ucsOpcAndVar And LNG_OPCODE_FAMILY
        sOperator = "combine_var('&'"
    Case ucsOpcOrVar And LNG_OPCODE_FAMILY
        sOperator = "combine_var('|'"
    Case ucsOpcXorVar And LNG_OPCODE_FAMILY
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
        pvExecuteElse uProgram, lPos, "VT(" & sSlot & ") == " & GetVariantKind(ucsTypObj) & IIf(eTo = ucsTypObj, " && ((P(" & sSlot & ") = P(" & sSlot & " + 8)), 1)", vbNullString)
        Exit Function
    ElseIf eTo = ucsTypVar And pvIsNumber(eFrom) Then
        pvAdd pvGetSlotAccess(eFrom) & "(" & sSlot & " + 8) = " & m_aStack(lPlace).Text & ";"
        pvAdd "I4(" & sSlot & ") = " & GetVariantKind(eFrom) & ";"
    ElseIf eTo = ucsTypVar And (eSlot = ucsTypStr Or eSlot = ucsTypObj) And Not IsDirectType(uProgram.Types, eFrom) Then
        pvOwnText lPlace
        pvAdd "P(" & sSlot & " + 8) = P(" & sSlot & "); I4(" & sSlot & ") = " & GetVariantKind(eSlot) & ";"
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
        pvExecuteElse uProgram, lPos, "VT(" & sSlot & ") == " & GetVariantKind(eTo) & " && ((P(" & sSlot & ") = P(" & sSlot & " + 8)), 1)"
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
        pvAdd "P(" & sSlot & ") = P(" & pvGetPlace(m_lDepth) & ");"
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
    Case ucsTypArr
        pvGetRelease = "RELEASE_ARRAY(" & eType & ", " & sSlot & ")"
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

    eFamily = eOpcode And LNG_OPCODE_FAMILY
    eType = eOpcode And LNG_OPCODE_TYPE
    If eFamily = 0 Or eFamily > (ucsOpcStoreIndLong And LNG_OPCODE_FAMILY) Or eFamily = (ucsOpcOnError And LNG_OPCODE_FAMILY) Or Not pvIsNumber(eType) Then
        Exit Function
    End If
    pvGenerateFamily = True
    With uProgram.Procedures(m_lProcedure)
        Select Case eFamily
        Case ucsOpcPushLong And LNG_OPCODE_FAMILY
            pvPush eType, pvGetLong(lOperand)
        Case ucsOpcPopLong And LNG_OPCODE_FAMILY
            m_lDepth = m_lDepth - 1
        Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY
            If m_aInMemory(lOperand) Then
                sName = pvPushTemp(eType)
                pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetLocal(lOperand) & ");"
            Else
                pvPush eType, "l" & lOperand
            End If
        Case ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY
            uTop = pvPop()
            If m_aInMemory(lOperand) Then
                pvAdd pvGetSlotAccess(eType) & "(" & pvGetLocal(lOperand) & ") = " & uTop.Text & ";"
            Else
                pvChangeVariable "l" & lOperand
                pvAdd "l" & lOperand & " = " & uTop.Text & ";"
            End If
        Case ucsOpcLoadGlobalLong And LNG_OPCODE_FAMILY
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(G(" & m_aOffsets(lOperand) & "));"
        Case ucsOpcStoreGlobalLong And LNG_OPCODE_FAMILY
            uTop = pvPop()
            pvAdd pvGetSlotAccess(eType) & "(G(" & m_aOffsets(lOperand) & ")) = " & uTop.Text & ";"
        Case ucsOpcLoadRefLong And LNG_OPCODE_FAMILY
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetPointer(lOperand) & ");"
        Case ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
            uTop = pvPop()
            pvAdd pvGetAccess(eType) & "(" & pvGetPointer(lOperand) & ") = " & uTop.Text & ";"
        Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY
            uTop = pvPop()
            sName = pvPushTemp(eType)
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & uTop.Text & ");"
        Case ucsOpcStoreIndLong And LNG_OPCODE_FAMILY
            uTop = pvPop()
            m_lDepth = m_lDepth - 1
            pvAdd pvGetAccess(eType) & "(" & uTop.Text & ") = " & m_aStack(m_lDepth).Text & ";"
        Case ucsOpcConvLong And LNG_OPCODE_FAMILY
            If lOperand = ucsTypPtr And pvIsMemoryIndex(.Code) Then
                '--- all bits of an address
            ElseIf pvIsNumber(lOperand) Then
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
        pvGetPointer = "P(" & pvGetLocal(lSlot) & ")"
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
    If eFamily = (ucsOpcNotLong And LNG_OPCODE_FAMILY) Then
        If LenB(uRight.Condition) <> 0 Then
            pvPushCondition "!(" & uRight.Condition & ")", HasTemp:=uRight.HasTemp, HasOther:=False
        Else
            pvPush eType, IIf(eType = ucsTypByte, "(255 ^ ", "(~") & uRight.Text & ")", HasTemp:=uRight.HasTemp
        End If
        Exit Sub
    ElseIf eFamily = (ucsOpcNegLong And LNG_OPCODE_FAMILY) Then
        If eType = ucsTypSng Or eType = ucsTypDbl Or eType = ucsTypDate Then
            pvPush eType, "(-" & uRight.Text & ")", HasTemp:=uRight.HasTemp
            Exit Sub
        End If
        sName = pvPushTemp(eType)
        m_bHasFailures = True
        If eType = ucsTypLong Then
            pvAdd "NEG_I4(" & sName & ", " & uRight.Text & ", " & lPos & ")"
        ElseIf eType = ucsTypCur Or eType = ucsTypPtr Then
            pvAdd "SUB_I8(" & sName & ", 0, " & uRight.Text & ", " & lPos & ")"
        Else
            pvAdd "NARROW_I2(" & sName & ", -" & uRight.Text & ", " & lPos & ")"
        End If
        Exit Sub
    End If
    uLeft = pvPop()
    Select Case eFamily
    Case ucsOpcEqLong And LNG_OPCODE_FAMILY
        sOperator = " == "
    Case ucsOpcNeLong And LNG_OPCODE_FAMILY
        sOperator = " != "
    Case ucsOpcLtLong And LNG_OPCODE_FAMILY
        sOperator = " < "
    Case ucsOpcLeLong And LNG_OPCODE_FAMILY
        sOperator = " <= "
    Case ucsOpcGtLong And LNG_OPCODE_FAMILY
        sOperator = " > "
    Case ucsOpcGeLong And LNG_OPCODE_FAMILY
        sOperator = " >= "
    End Select
    If LenB(sOperator) <> 0 Then
        pvPushCondition uLeft.Text & sOperator & uRight.Text, HasTemp:=uLeft.HasTemp, HasOther:=uRight.HasTemp
        Exit Sub
    End If
    Select Case eFamily
    Case ucsOpcAndLong And LNG_OPCODE_FAMILY
        sText = "(" & uLeft.Text & " & " & uRight.Text & ")"
        sOperator = " & "
    Case ucsOpcOrLong And LNG_OPCODE_FAMILY
        sText = "(" & uLeft.Text & " | " & uRight.Text & ")"
        sOperator = " | "
    Case ucsOpcXorLong And LNG_OPCODE_FAMILY
        sText = "(" & uLeft.Text & " ^ " & uRight.Text & ")"
    Case ucsOpcEqvLong And LNG_OPCODE_FAMILY
        sText = "(~(" & uLeft.Text & " ^ " & uRight.Text & "))"
    Case ucsOpcImpLong And LNG_OPCODE_FAMILY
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

    lIdx = (eFamily - (ucsOpcAddLong And LNG_OPCODE_FAMILY)) \ LNG_OPCODE_TYPES
    sOperator = Mid$("+-*/", lIdx + 1, 1)
    Select Case eType
    Case ucsTypLong
        sMacro = Split("ADD SUB MUL - IDIV MOD")(lIdx) & "_I4(%1, %2, %3, %4)"
    Case ucsTypPtr
        sMacro = Split("ADD_I8 SUB_I8 MUL_PTR - IDIV_PTR MOD_PTR")(lIdx) & "(%1, %2, %3, %4)"
    Case ucsTypInt, ucsTypByte
        Select Case eFamily
        Case ucsOpcIDivInt And LNG_OPCODE_FAMILY
            sMacro = "DIV_SMALL(%1, %2, %3, %4)"
            If eType = ucsTypInt Then
                sMacro = sMacro & " NARROW_I2(%1, %1, %4)"
            End If
        Case ucsOpcModInt And LNG_OPCODE_FAMILY
            sMacro = "MOD_SMALL(%1, %2, %3, %4)"
        Case Else
            sMacro = IIf(eType = ucsTypInt, "NARROW_I2", "NARROW_U1") & "(%1, %2 " & sOperator & " %3, %4)"
        End Select
    Case ucsTypCur
        sMacro = Split("ADD_I8(%1, %2, %3, %4)|SUB_I8(%1, %2, %3, %4)|MUL_I8(%1, %2, %3, %5, %4)", "|")(lIdx)
    Case ucsTypSng
        If eFamily = (ucsOpcDivSng And LNG_OPCODE_FAMILY) Then
            sMacro = "DIV_R4(%1, %2, %3, %4)"
        ElseIf eFamily = (ucsOpcPowSng And LNG_OPCODE_FAMILY) Then
            sMacro = "e = VB_ERR_OVERFLOW;"
        Else
            sMacro = "CALC_R4(%1, %2, " & sOperator & ", %3, %5, %4)"
        End If
    Case Else
        If eFamily = (ucsOpcPowDbl And LNG_OPCODE_FAMILY) Then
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
            sMacro = IIf(eFrom = ucsTypPtr, "NARROW_I4(%1, %2, %4) NARROW_U1(%1, %1, %4)", "NARROW_U1(%1, %2, %4)")
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "ROUND_I4(%1, %2, -0.5, 255.5, %4)"
        End If
    Case ucsTypInt
        If eFrom < ucsTypLong Then
            sText = uTop.Text
        ElseIf bWhole Then
            sMacro = IIf(eFrom = ucsTypPtr, "NARROW_I4(%1, %2, %4) NARROW_I2(%1, %1, %4)", "NARROW_I2(%1, %2, %4)")
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "ROUND_I4(%1, %2, -32768.5, 32767.5, %4)"
        End If
    Case ucsTypPtr
        If bWhole Then
            sText = IIf(eFrom = ucsTypPtr, uTop.Text, "((vb_ptr)" & uTop.Text & ")")
        End If
    Case ucsTypLong
        If eFrom = ucsTypPtr Then
            sMacro = "NARROW_I4(%1, %2, %4)"
        ElseIf bWhole Then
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
        If eFrom < ucsTypPtr Then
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
        pvAdd "if (P(" & pvGetPlace(lFirst) & ") == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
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
            pvAdd "p = " & IIf(eOpcode = ucsOpcResume, "ep", pvGetNextCall(m_lProcedure)) & ";"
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
                cLines.Add "    " & pvGetTypeText(eType) & " l" & lIdx & " = " & pvGetAccess(eType) & "(b + " & lIdx * m_lSlotSize & ");"
            End If
        Next
        For Each vElem In m_cTemps
            cLines.Add "    " & vElem & ";"
        Next
        If m_bUsesMe Then
            cLines.Add "    vb_ptr me = P(b);"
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
                cLines.Add "    if ((vb_uptr)&s < (vb_uptr)vm.limit || b + " & lSize & " > vm.stack_end) return VB_ERR_STACK;"
                cLines.Add "    vb_top = b + " & lSize & ";"
            Else
                cLines.Add "    if ((vb_uptr)&s < (vb_uptr)vm.limit) return VB_ERR_STACK;"
            End If
        End If
        For lIdx = 0 To .LocalCount - 1
            If m_aInMemory(lIdx) Then
                eType = pvGetSlotType(uProgram, lProcedure, lIdx)
                If lIdx < .ParamCount Then
                    If Not bSlots Then
                        cLines.Add "    " & pvGetSlotAccess(eType) & "(b + " & lIdx * m_lSlotSize & ") = l" & lIdx & ";"
                    End If
                Else
                    cLines.Add "    CLEAR(b + " & lIdx * m_lSlotSize & ")"
                    If Not .Locals(lIdx).IsByRef Then
                        If pvNeedsMemory(uProgram.Types, .Locals(lIdx).DataType) Then
                            cLines.Add "    P(b + " & lIdx * m_lSlotSize & ") = vm.allocate(" & .Locals(lIdx).DataType & ");"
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
                sRelease = pvGetRelease(uProgram, .Locals(lResult).DataType, "b + " & lResult * m_lSlotSize)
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
                lCount = IIf(eResult = ucsTypVar, GetTypeSize(uProgram.Types, ucsTypVar) \ 8 - 1, 0)
                For lIdx = 0 To lCount
                    cLines.Add "    I8(b + " & lIdx * 8 & ") = I8(b + " & (lResult * m_lSlotSize + lIdx * 8) & ");"
                Next
            End If
        ElseIf bSlots Then
            cLines.Add "    " & pvGetSlotAccess(eResult) & "(b) = l" & lResult & ";"
        ElseIf m_aInMemory(lResult) Then
            cLines.Add "    *r = " & pvGetAccess(eResult) & "(b + " & lResult * m_lSlotSize & ");"
        Else
            cLines.Add "    *r = l" & lResult & ";"
        End If
    End If
    If m_bHasHandler Then
        cLines.Add "    if (hs) vm.clear();"
    End If
    If m_bUsesSlots Then
        cLines.Add "    vb_top = t;"
    End If
    If m_bUsesSlots And Not m_bOwn Then
        cLines.Add "    if (VB_PENDING() && (e = vm.finish()) != 0) {"
        If LenB(sRelease) <> 0 Then
            cLines.Add "        " & Replace(sRelease, "b + " & lResult * m_lSlotSize & ")", "b)")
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
        cRelease.Add pvGetRelease(uProgram, uVariable.DataType, "b + " & lSlot * m_lSlotSize)
    End If
End Sub

'--- after an error e at the position p
Private Sub pvGenerateFailure(uProgram As UcsProgram, ByVal lProcedure As Long, cRelease As Collection, sRelease As String, cLines As Collection)
    Dim vElem           As Variant

    cLines.Add "fail:;"
    cLines.Add "    if (e == VB_END) goto leave;"
    If m_bOwn Then
        pvAddDrops cLines
    ElseIf m_bHasOwned Then
        cLines.Add "    vm.drop(" & lProcedure & ", p, VB_TOP(b));"
    End If
    If m_bHasHandler Then
        cLines.Add "    if (h != 0 && !hs) {"
        cLines.Add "        ep = " & IIf(m_bOwn, "own_handle(s" & lProcedure & ", p, e);" & IIf(m_bDirect, " vb_err.line = ln;", vbNullString), "vm.handle(" & lProcedure & ", p, VB_TOP(b), e, ln);")
        cLines.Add "        if (h == VB_NEXT) p = " & pvGetNextCall(lProcedure) & "; else { p = h; hs = 1; }"
        If Not m_bOwn Then
            cLines.Add "        if (VB_PENDING()) vm.finish();"
        End If
        cLines.Add "        goto again;"
        cLines.Add "    }"
    End If
    If m_bDirect Then
        cLines.Add "    own_fault(" & lProcedure & ", p);"
    ElseIf Not m_bOwn Then
        cLines.Add "    vm.fault(" & lProcedure & ", p);"
    End If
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

'--- the runtime itself, which has no VM

'--- the arrays of g_uMem start at the address 0, so an index is an address divided by the size of an element
Private Sub pvReadMemory(uProgram As UcsProgram, ByVal bHasMemory As Boolean)
    Dim lIdx            As Long
    Dim lField          As Long

    Set m_cMemory = New Collection
    m_sMemory = vbNullString
    If bHasMemory Then
        For lIdx = 0 To uProgram.GlobalCount - 1
            If uProgram.Globals(lIdx).Name = STR_MEMORY And (Not m_bDirect Or IsLibraryFile(uProgram.Files(uProgram.Globals(lIdx).File))) Then
                m_eMemory = uProgram.Globals(lIdx).DataType
                m_sMemory = "G(" & m_aOffsets(lIdx) & ")"
                With uProgram.Types(uProgram.Globals(lIdx).DataType)
                    For lField = 1 To .FieldCount
                        m_cMemory.Add Array("(" & m_sMemory & " + " & .Fields(lField).Offset & ")", pvGetStride(uProgram, .Fields(lField)))
                    Next
                End With
            End If
        Next
    End If
End Sub

'--- addresses are at each place of a Long, and a Variant at each slot
Private Function pvGetStride(uProgram As UcsProgram, uField As UcsFieldType) As Long
    Select Case uField.Name
    Case "Strings", "Pointers"
        pvGetStride = 4
    Case "Variants"
        pvGetStride = m_lSlotSize
    Case Else
        pvGetStride = GetTypeSize(uProgram.Types, uProgram.Types(uField.DataType).ElementType)
    End Select
End Function

'--- the number on top is the index of an array of g_uMem, which the next instruction uses
Private Function pvIsMemoryIndex(aCode() As Long) As Boolean
    If m_lDepth > 1 And m_lNext < UBound(aCode) Then
        If aCode(m_lNext) = ucsOpcElementRef And aCode(m_lNext + 1) = 1 Then
            pvIsMemoryIndex = (pvFindMemory(m_aStack(m_lDepth - 2).Text) > 0)
        End If
    End If
End Function

'--- the size of an element, 0 for another array
Private Function pvFindMemory(sBase As String) As Long
    Dim vElem           As Variant

    For Each vElem In m_cMemory
        If vElem(0) = sBase Then
            pvFindMemory = vElem(1)
            Exit For
        End If
    Next
End Function

'--- a letter for each value that has to be released when the instruction fails
Private Function pvGetStackState() As String
    Dim lIdx            As Long

    If m_bOwn Then
        For lIdx = 0 To m_lDepth - 1
            pvGetStackState = pvGetStackState & Mid$("---------sov-a", m_aStack(lIdx).DataType + 1, 1)
        Next
        If Not pvGetStackState Like "*[sova]*" Then
            pvGetStackState = vbNullString
        End If
    End If
End Function

Private Function pvGetNextCall(ByVal lProcedure As Long) As String
    pvGetNextCall = IIf(m_bOwn, "own_next(s" & lProcedure & ", ep)", "vm.next(" & lProcedure & ", ep)")
End Function

Private Sub pvAddMissing(sName As String)
    m_cBody.Add "#error the runtime cannot use " & sName
End Sub

'--- the position of each statement and where Resume Next continues after it
Private Sub pvAddStatements(uProcedure As UcsProcedure, ByVal lProcedure As Long, cLines As Collection)
    Dim cValues         As Collection
    Dim lIdx            As Long
    Dim lNext           As Long

    Set cValues = New Collection
    With uProcedure
        For lIdx = 1 To .StatementCount
            lNext = lIdx + 1
            Do While lNext <= .StatementCount
                If .Statements(lNext).Skip = 0 Then
                    Exit Do
                End If
                lNext = .Statements(lNext).Skip
            Loop
            If lNext > .StatementCount Then
                lNext = .StatementCount
            End If
            cValues.Add .Statements(lIdx).Position & ", " & .Statements(lNext).Position & ","
        Next
    End With
    cLines.Add "static const vb_i4 s" & lProcedure & "[] = { " & ConcatCollection(cValues, " ") & " -1, -1 };"
End Sub

'--- the values that an interrupted instruction leaves on the stack
Private Sub pvAddDrops(cLines As Collection)
    Dim lPos            As Long
    Dim cStates         As Collection
    Dim vElem           As Variant
    Dim bKnown          As Boolean

    Set cStates = New Collection
    For lPos = 0 To UBound(m_aDrops)
        If LenB(m_aDrops(lPos)) <> 0 Then
            bKnown = False
            For Each vElem In cStates
                bKnown = bKnown Or (vElem = m_aDrops(lPos))
            Next
            If Not bKnown Then
                cStates.Add m_aDrops(lPos)
            End If
        End If
    Next
    If cStates.Count > 0 Then
        cLines.Add "    switch (p) {"
        For Each vElem In cStates
            For lPos = 0 To UBound(m_aDrops)
                If m_aDrops(lPos) = vElem Then
                    cLines.Add "    case " & lPos & ":"
                End If
            Next
            cLines.Add "        own_drop(" & pvGetPlace(0) & ", """ & vElem & """);"
            cLines.Add "        break;"
        Next
        cLines.Add "    }"
    End If
    cLines.Add "    vb_drop = -1;"
End Sub

'--- a function of own.h executes the instruction, with its arguments from the place of the first one on
Private Sub pvExecuteOwn(uProgram As UcsProgram, ByVal lPos As Long, ByVal lFirst As Long, ByVal ePush As UcsDataTypeEnum)
    Dim eOpcode         As UcsOpcodeEnum
    Dim lOperand        As Long
    Dim sPlace          As String
    Dim sCall           As String

    eOpcode = uProgram.Procedures(m_lProcedure).Code(lPos)
    If GetOpcodeOperand(eOpcode) <> ucsOpdNone Then
        lOperand = uProgram.Procedures(m_lProcedure).Code(lPos + 1)
    End If
    sPlace = pvGetPlace(lFirst)
    Select Case eOpcode
    Case ucsOpcCallBuiltin
        pvCallOwn uProgram, lPos, lOperand, lFirst, ePush
        Exit Sub
    Case ucsOpcProcAddress
        pvPush GetPointerType(), "((vb_ptr)w" & lOperand & ")"
        Exit Sub
    Case ucsOpcLoopStart, ucsOpcLoopCheck, ucsOpcLoopCheckVar
        Exit Sub
    Case ucsOpcReDim, ucsOpcReDimPreserve
        sCall = "own_redim(" & sPlace & ", " & lOperand & ", " & uProgram.Procedures(m_lProcedure).Code(lPos - 1) & ", " & Abs(eOpcode = ucsOpcReDimPreserve) & ")"
    Case ucsOpcErase
        sCall = "x_erase(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcMakeArray
        sCall = "x_make_array(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcArrayView
        sCall = "x_array_view(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcArrayLock
        sCall = "x_array_lock(" & sPlace & ")"
    Case ucsOpcCopyRecord
        sCall = "x_copy_record(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcCastArray
        sCall = "x_cast_array(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcErrorValue
        sCall = "x_error_value(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcValueVar
        sCall = "x_value_var(" & sPlace & ")"
    Case ucsOpcTestVar
        sCall = "x_test_var(" & sPlace & ")"
    Case ucsOpcConcatVar
        sCall = "x_concat_var(" & sPlace & ")"
    Case ucsOpcIsSame
        sCall = "x_is_same(" & sPlace & ")"
    Case ucsOpcLike
        sCall = "x_like(" & sPlace & ")"
    Case ucsOpcEachStart
        sCall = "x_each_start(" & pvGetLocal(lOperand) & ", " & sPlace & ")"
    Case ucsOpcEachNext
        sCall = "x_each_next(" & pvGetLocal(lOperand) & ", " & sPlace & ")"
    Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore
        If m_bDirect Then
            sCall = "x_late(" & sPlace & ", " & IIf(eOpcode = ucsOpcLateStore, 2, Abs(eOpcode = ucsOpcLateRef)) & ", &" & pvGetCallName(uProgram.Procedures(m_lProcedure), lOperand) & ")"
        ElseIf eOpcode = ucsOpcCallLate Then
            sCall = pvGetCollectionCall(CStr(uProgram.Procedures(m_lProcedure).Constants(lOperand)), sPlace)
        ElseIf eOpcode <> ucsOpcLateRef Then
            sCall = "x_late_" & IIf(eOpcode = ucsOpcLateIndex, "index", "store") & "(" & sPlace & ", " & m_lDepth - lFirst - 1 & ")"
        End If
    Case ucsOpcNewObject, ucsOpcCastObject, ucsOpcEnsureObject
        sCall = IIf(eOpcode = ucsOpcNewObject, "x_new", IIf(eOpcode = ucsOpcCastObject, "x_cast", "x_ensure"))
        If pvIsCollection(uProgram, lOperand) Then
            sCall = sCall & "_collection(" & sPlace & ")"
        ElseIf m_bDirect Then
            sCall = sCall & "(" & sPlace & ", " & lOperand & ")"
        Else
            '--- an interface without IDispatch, or a class
            sCall = vbNullString
        End If
    Case ucsOpcFileGet, ucsOpcFilePut
        If m_bDirect Then
            pvAdd "CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, IIf(eOpcode = ucsOpcFileGet, STR_GET_VALUE, STR_PUT_VALUE)) & "(I4(" & sPlace & "), I4(" & pvGetPlace(lFirst + 1) & "), " & lOperand & ", P(" & pvGetPlace(lFirst + 2) & ")))"
            m_bHasFailures = True
            m_aDrops(lPos) = pvGetStackState()
            m_lDepth = lFirst
            Exit Sub
        End If
    Case ucsOpcRecordToAnsi, ucsOpcAnsiToRecord
        If m_bDirect Then
            If eOpcode = ucsOpcRecordToAnsi Then
                pvAdd "{ vb_ptr z = 0; CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, STR_TO_ANSI) & "(P(" & sPlace & "), " & lOperand & ", (vb_ptr)&z)) P(" & sPlace & ") = z; }"
            Else
                pvAdd "CHECK(" & lPos & ", p" & pvFindOwnProcedure(uProgram, STR_FROM_ANSI) & "(" & sPlace & ", " & lOperand & ", P(" & pvGetPlace(lFirst + 1) & ")))"
                pvAdd "RELEASE_TEXT(" & sPlace & ")"
            End If
            m_bHasFailures = True
            m_aDrops(lPos) = pvGetStackState()
            m_lDepth = lFirst
            pvPushSlot ePush
            Exit Sub
        End If
    Case ucsOpcLoadFixed, ucsOpcStoreFixed
        If m_bDirect Then
            sCall = "x_" & IIf(eOpcode = ucsOpcLoadFixed, "load", "store") & "_fixed(" & sPlace & ", " & lOperand & ")"
        End If
    Case ucsOpcCompareText, ucsOpcLikeText
        If m_bDirect Then
            sCall = "x_" & IIf(eOpcode = ucsOpcCompareText, "compare", "like") & "_text(" & sPlace & ")"
        End If
    Case ucsOpcMethodAddress
        If m_bDirect Then
            sCall = "x_method_address(" & sPlace & ", " & lOperand & ")"
        End If
    Case ucsOpcPushConstRef
        If m_bDirect Then
            pvPush ucsTypPtr, pvGetConstantArray(uProgram.Procedures(m_lProcedure), lOperand)
            Exit Sub
        End If
    Case ucsOpcTypeOf, ucsOpcStoreSink, ucsOpcStoreSinkElement, ucsOpcCallVirtual
        If m_bDirect Then
            sCall = "x_" & Switch(eOpcode = ucsOpcTypeOf, "type_of", eOpcode = ucsOpcStoreSink, "store_sink", eOpcode = ucsOpcStoreSinkElement, "store_sink_element", eOpcode = ucsOpcCallVirtual, "virtual") & "(" & sPlace & ", " & lOperand & ")"
        End If
    Case Else
        sCall = pvGetOwnCall(uProgram, eOpcode, lOperand, sPlace)
    End Select
    If LenB(sCall) = 0 Then
        pvAddMissing GetOpcodeName(eOpcode)
    Else
        m_bHasFailures = True
        m_aDrops(lPos) = pvGetStackState()
        pvAdd "CHECK(" & lPos & ", " & sCall & ")"
    End If
    m_lDepth = lFirst
    pvPushSlot ePush
End Sub

Private Function pvIsCollection(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As Boolean
    If eType >= LNG_TYPE_FIRST Then
        pvIsCollection = (uProgram.Types(eType).Kind = ucsKndExternal And uProgram.Types(eType).Name = "Collection")
    End If
End Function

Private Function pvGetCollectionCall(sText As String, sPlace As String) As String
    Dim eMember         As UcsCollectionEnum
    Dim lCount          As Long

    eMember = GetCollectionMember(sText, lCount)
    If eMember <> ucsColNone Then
        pvGetCollectionCall = "x_collection(" & sPlace & ", " & Choose(eMember, 7, 8, 9, 10) & ", " & lCount & ")"
    End If
End Function

'--- instructions with a member for each type
Private Function pvGetOwnCall(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, sPlace As String) As String
    Const STR_NAMES     As String = "add sub mul div idiv mod pow neg not and or xor eqv imp eq ne lt le gt ge"
    Dim eFamily         As UcsOpcodeEnum
    Dim eType           As UcsDataTypeEnum
    Dim sSuffix         As String

    eFamily = eOpcode And LNG_OPCODE_FAMILY
    eType = eOpcode And LNG_OPCODE_TYPE
    If eFamily = (ucsOpcConvLong And LNG_OPCODE_FAMILY) Then
        If lOperand = ucsTypVar And eType = ucsTypVar Then
            pvGetOwnCall = "x_need_object(" & sPlace & ")"
        ElseIf m_bDirect And (lOperand = ucsTypObj And eType = ucsTypObj Or IsDirectType(uProgram.Types, lOperand)) Then
            pvGetOwnCall = "x_conv_direct(" & sPlace & ", " & lOperand & ", " & eType & ")"
        ElseIf Not IsDirectType(uProgram.Types, lOperand) Then
            pvGetOwnCall = "x_conv(" & sPlace & ", " & IIf(lOperand = eType, ucsTypVar, lOperand) & ", " & eType & ")"
        End If
        Exit Function
    ElseIf eType = ucsTypVar And eFamily >= (ucsOpcAddLong And LNG_OPCODE_FAMILY) And eFamily <= (ucsOpcGeLong And LNG_OPCODE_FAMILY) Then
        pvGetOwnCall = "x_" & Split(STR_NAMES)((eFamily - (ucsOpcAddLong And LNG_OPCODE_FAMILY)) \ LNG_OPCODE_TYPES) & "_var(" & sPlace & ")"
        Exit Function
    ElseIf eType <> ucsTypVar And eType <> ucsTypArr Then
        Exit Function
    End If
    sSuffix = IIf(eType = ucsTypVar, "var(", "array(")
    Select Case eFamily
    Case ucsOpcPopLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_pop_" & sSuffix & sPlace & ")"
    Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_load_" & sSuffix & sPlace & ", " & pvGetLocal(lOperand) & ")"
    Case ucsOpcLoadGlobalLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_load_" & sSuffix & sPlace & ", G(" & m_aOffsets(lOperand) & "))"
    Case ucsOpcLoadRefLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_load_" & sSuffix & sPlace & ", " & pvGetPointer(lOperand) & ")"
    Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_load_" & sSuffix & sPlace & ", " & m_aStack(m_lDepth - 1).Text & ")"
    Case ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_store_" & sSuffix & pvGetLocal(lOperand) & ", " & sPlace & ")"
    Case ucsOpcStoreGlobalLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_store_" & sSuffix & "G(" & m_aOffsets(lOperand) & "), " & sPlace & ")"
    Case ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_store_" & sSuffix & pvGetPointer(lOperand) & ", " & sPlace & ")"
    Case ucsOpcStoreIndLong And LNG_OPCODE_FAMILY
        pvGetOwnCall = "x_store_" & sSuffix & m_aStack(m_lDepth - 1).Text & ", " & sPlace & ")"
    End Select
End Function

'--- a built-in function is a procedure of src/Runtime, or a function of own.h when there is none
Private Sub pvCallOwn(uProgram As UcsProgram, ByVal lPos As Long, ByVal eBuiltin As UcsBuiltinEnum, ByVal lFirst As Long, ByVal ePush As UcsDataTypeEnum)
    Dim sName           As String
    Dim lCallee         As Long
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sText           As String
    Dim sArguments      As String
    Dim sResult         As String

    m_bHasFailures = True
    m_aDrops(lPos) = pvGetStackState()
    lCallee = FindRuntimeProcedure(uProgram, eBuiltin)
    If lCallee = 0 Then
        sName = Replace(Replace(GetBuiltinName(eBuiltin), ".", "_"), ":", vbNullString)
        pvAdd "CHECK(" & lPos & ", x_" & LCase$(sName) & "(" & pvGetPlace(lFirst) & "))"
        m_lDepth = lFirst
        pvPushSlot ePush
        Exit Sub
    End If
    For lIdx = 0 To uProgram.Procedures(lCallee).ParamCount - 1
        eType = pvGetSlotType(uProgram, lCallee, lIdx)
        If uProgram.Procedures(lCallee).Locals(lIdx).IsByRef Then
            sText = pvGetPlace(lFirst + lIdx)
        Else
            sText = m_aStack(lFirst + lIdx).Text
        End If
        If m_aInfo(lCallee).InSlots Then
            pvAdd pvGetSlotAccess(eType) & "(" & pvGetPlace(m_lDepth + lIdx) & ") = " & sText & ";"
        Else
            sArguments = sArguments & ", " & sText
        End If
    Next
    If m_aInfo(lCallee).InSlots Then
        pvAdd "CHECK(" & lPos & ", p" & lCallee & "(" & pvGetPlace(m_lDepth) & "))"
        pvReleaseArguments lFirst
        If ePush <> ucsTypNone Then
            pvAdd "MOVE(" & pvGetPlace(lFirst) & ", " & pvGetPlace(m_lDepth) & ")"
        End If
        m_lDepth = lFirst
        pvPushSlot ePush
    ElseIf ePush = ucsTypNone Then
        pvAdd "CHECK(" & lPos & ", p" & lCallee & "(" & Mid$(sArguments, 3) & "))"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
    Else
        eType = pvGetSlotType(uProgram, lCallee, uProgram.Procedures(lCallee).ResultSlot)
        sResult = pvGetResultTemp(ePush, m_lDepth - lFirst)
        pvAdd "{ " & pvGetTypeText(eType) & " r; CHECK(" & lPos & ", p" & lCallee & "(" & Mid$(sArguments & ", &r", 3) & ")) " & sResult & " = r; }"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
        pvPushTemp ePush
    End If
End Sub

'--- the procedure of src/Runtime that does a built-in function, 0 if there is none
Public Function FindRuntimeProcedure(uProgram As UcsProgram, ByVal eBuiltin As UcsBuiltinEnum) As Long
    Dim sName           As String

    sName = Replace(Replace(Replace(GetBuiltinName(eBuiltin), ".", vbNullString), ":", vbNullString), "_", vbNullString)
    FindRuntimeProcedure = pvFindOwnProcedure(uProgram, IIf(eBuiltin = ucsBltInStr, "FindText", "Own" & sName))
End Function

'--- the procedures that the code of an instruction can call
Public Function FindInstructionProcedures(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum) As Collection
    Dim vElem           As Variant

    Set FindInstructionProcedures = New Collection
    Select Case eOpcode
    Case ucsOpcFileGet
        FindInstructionProcedures.Add pvFindOwnProcedure(uProgram, STR_GET_VALUE)
    Case ucsOpcFilePut
        FindInstructionProcedures.Add pvFindOwnProcedure(uProgram, STR_PUT_VALUE)
    Case ucsOpcCallNative, ucsOpcRecordToAnsi, ucsOpcAnsiToRecord
        For Each vElem In Array(STR_FIND_FUNCTION, STR_TO_ANSI, STR_FROM_ANSI)
            FindInstructionProcedures.Add pvFindOwnProcedure(uProgram, CStr(vElem))
        Next
    End Select
End Function

'--- the one that shows the error that ends a program without a VM
Public Function FindReportProcedure(uProgram As UcsProgram) As Long
    FindReportProcedure = pvFindOwnProcedure(uProgram, STR_REPORT)
End Function

'--- the one that adds a DLL to the registry, 0 if the program is not a DLL
Public Function FindRegisterProcedure(uProgram As UcsProgram) As Long
    FindRegisterProcedure = pvFindOwnProcedure(uProgram, STR_REGISTER)
End Function

'--- the classes that other programs can use, for the next call of GenerateNativeCode
Public Sub ShareNativeClasses(uPackage As UcsPackage)
    m_lShared = uPackage.ClassCount
    m_aShared = uPackage.Classes
    m_aLibraryTexts(0) = uPackage.LibraryName
    m_aLibraryTexts(1) = uPackage.LibraryId
    m_aLibraryTexts(2) = uPackage.Title
End Sub

'--- when there is a library they are in it, and the program can have others with the same names
Private Function pvFindOwnProcedure(uProgram As UcsProgram, sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To uProgram.ProcedureCount
        If StrComp(uProgram.Procedures(lIdx).Name, sName, vbTextCompare) = 0 Then
            If uProgram.Procedures(lIdx).IsLibrary Then
                pvFindOwnProcedure = lIdx
                Exit For
            ElseIf pvFindOwnProcedure = 0 And Not m_bDirect Then
                pvFindOwnProcedure = lIdx
            End If
        End If
    Next
End Function

Private Sub pvReleaseArguments(ByVal lFirst As Long)
    Dim lIdx            As Long

    For lIdx = lFirst To m_lDepth - 1
        Select Case m_aStack(lIdx).DataType
        Case ucsTypStr
            pvReleaseText lIdx
        Case ucsTypObj
            pvAdd "RELEASE_OBJECT(" & pvGetPlace(lIdx) & ")"
        Case ucsTypVar
            pvAdd "RELEASE_VAR(" & pvGetPlace(lIdx) & ")"
        End Select
    Next
End Sub

'--- the functions for AddressOf with a method. The object of each one is in the list with the same number
Private Sub pvAddPool(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim eResult         As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sResult         As String
    Dim sParams         As String
    Dim sArguments      As String
    Dim cNames          As Collection

    If LenB(pvListProcedure(uProgram, lProcedure, cLines)) < 4 Then
        Exit Sub
    End If
    eResult = ucsTypNone
    sResult = "void"
    With uProgram.Procedures(lProcedure)
        If .ResultSlot >= 0 Then
            eResult = pvGetSlotType(uProgram, lProcedure, .ResultSlot)
            sResult = IIf(eResult <= ucsTypPtr, "vb_ptr", pvGetOutsideType(eResult))
        End If
        For lIdx = 1 To .ParamCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lIdx)
            sParams = sParams & ", " & pvGetOutsideType(eType) & " l" & lIdx
            sArguments = sArguments & ", l" & lIdx
        Next
        cLines.Add "static vb_ptr u" & lProcedure & "o[" & m_lPoolSize & "];"
        cLines.Add "static " & sResult & " z" & lProcedure & "(vb_i4 i" & sParams & ")"
        cLines.Add "{"
        cLines.Add "    vb_i4 n = " & .ParamCount & ", e;"
        cLines.Add "    vb_ptr b, self = u" & lProcedure & "o[i];"
        If eResult <> ucsTypNone Then
            cLines.Add "    static const " & pvGetOutsideType(eResult) & " none;"
        End If
        cLines.Add "    if (own_is_other_thread() || self == 0 || O_REFERENCES(self) <= 0) return" & IIf(eResult = ucsTypNone, vbNullString, " none") & ";"
        cLines.Add "    b = own_start_call(self, n);"
        cLines.Add "    {"
        pvAddOutsideCall uProgram, lProcedure, 1, False, eResult, cLines
        cLines.Add "}"
        Set cNames = New Collection
        For lIdx = 0 To m_lPoolSize - 1
            cLines.Add "static " & sResult & IIf(.IsCDecl, " VB_CDECL", " VB_CALL") & " z" & lProcedure & "_" & lIdx & "(" & IIf(LenB(sParams) = 0, "void", Mid$(sParams, 3)) & ") { " & IIf(eResult = ucsTypNone, vbNullString, "return ") & "z" & lProcedure & "(" & lIdx & sArguments & "); }"
            cNames.Add "(void *)z" & lProcedure & "_" & lIdx
        Next
    End With
    cLines.Add "static void *const z" & lProcedure & "f[] = { " & ConcatCollection(cNames, ", ") & " };"
    m_lPools = m_lPools + 1
    cLines.Add "static vb_pool u" & lProcedure & " = { u" & lProcedure & "o, z" & lProcedure & "f, " & m_lPoolSize & ", " & lProcedure & ", " & IIf(m_lPools > 1, "&u" & m_lLastPool, "0") & " };"
    m_lLastPool = lProcedure
End Sub

'--- a call from another thread is refused, and the statement that has called the DLL gets an error
Private Sub pvAddCallback(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim eResult         As UcsDataTypeEnum

    eResult = ucsTypNone
    If uProgram.Procedures(lProcedure).ResultSlot >= 0 Then
        eResult = pvGetSlotType(uProgram, lProcedure, uProgram.Procedures(lProcedure).ResultSlot)
    End If
    cLines.Add pvGetCallback(uProgram, lProcedure)
    cLines.Add "{"
    cLines.Add "    vb_i4 n = " & uProgram.Procedures(lProcedure).ParamCount & ", e;"
    cLines.Add "    vb_ptr b;"
    If eResult <> ucsTypNone Then
        cLines.Add "    static const " & pvGetOutsideType(eResult) & " none;"
    End If
    cLines.Add "    if (own_is_other_thread()) return" & IIf(eResult = ucsTypNone, vbNullString, " none") & ";"
    cLines.Add "    b = own_start_call(0, n);"
    cLines.Add "    {"
    pvAddOutsideCall uProgram, lProcedure, 0, False, eResult, cLines
    cLines.Add "}"
End Sub

'--- the function that Windows calls for a procedure used with AddressOf
Private Function pvGetCallback(uProgram As UcsProgram, ByVal lProcedure As Long) As String
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sResult         As String

    If m_bDirect Then
        With uProgram.Procedures(lProcedure)
            For lIdx = 0 To .ParamCount - 1
                pvGetCallback = pvGetCallback & ", " & pvGetOutsideType(pvGetSlotType(uProgram, lProcedure, lIdx)) & " l" & lIdx
            Next
            sResult = "void"
            If .ResultSlot >= 0 Then
                eType = pvGetSlotType(uProgram, lProcedure, .ResultSlot)
                '--- whole numbers fill the register
                sResult = IIf(eType <= ucsTypPtr, "vb_ptr", pvGetOutsideType(eType))
            End If
            pvGetCallback = "static " & sResult & IIf(.IsCDecl, " VB_CDECL w", " VB_CALL w") & lProcedure & "(" & IIf(LenB(pvGetCallback) = 0, "void", Mid$(pvGetCallback, 3)) & ")"
        End With
        Exit Function
    End If
    If m_aInfo(lProcedure).InSlots Then
        pvGetCallback = "static void VB_CALL w" & lProcedure & "(void)"
        Exit Function
    End If
    sResult = "void"
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lIdx)
            Select Case eType
            Case ucsTypBool, ucsTypInt
                pvGetCallback = pvGetCallback & ", vb_i2 l" & lIdx
            Case ucsTypByte
                pvGetCallback = pvGetCallback & ", vb_u1 l" & lIdx
            Case Else
                pvGetCallback = pvGetCallback & ", " & pvGetTypeText(eType) & " l" & lIdx
            End Select
        Next
        If .ResultSlot >= 0 Then
            sResult = pvGetTypeText(pvGetSlotType(uProgram, lProcedure, .ResultSlot))
            If sResult = "vb_i4" Then
                '--- fills the whole register
                sResult = "vb_ptr"
            End If
        End If
        If LenB(pvGetCallback) = 0 Then
            pvGetCallback = ", void"
        End If
        pvGetCallback = "static " & sResult & IIf(.IsCDecl, " VB_CDECL w", " VB_CALL w") & lProcedure & "(" & Mid$(pvGetCallback, 3) & ")"
    End With
End Function

'--- callbacks, the types of the program and the first function, for a DLL its DllGetClassObject, which has no classes
Private Sub pvGenerateRuntimeStart(uProgram As UcsProgram, ByVal bLibrary As Boolean, cLines As Collection)
    Dim lIdx            As Long
    Dim lParam          As Long
    Dim sArguments      As String
    Dim bResult         As Boolean

    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).IsCallback And m_bDirect Then
            pvAddCallback uProgram, lIdx, cLines
        ElseIf m_aInfo(lIdx).IsCallback Then
            If (m_aInfo(lIdx).InSlots And Not uProgram.Procedures(lIdx).IsLibrary) Or Not m_aInfo(lIdx).HasCode Then
                cLines.Add "#error the runtime cannot use AddressOf " & uProgram.Procedures(lIdx).Name
            End If
            sArguments = vbNullString
            For lParam = 0 To uProgram.Procedures(lIdx).ParamCount - 1
                sArguments = sArguments & ", l" & lParam
            Next
            bResult = (uProgram.Procedures(lIdx).ResultSlot >= 0)
            cLines.Add pvGetCallback(uProgram, lIdx)
            If m_aInfo(lIdx).InSlots Then
                '--- App uses the address of one to find its module, nobody calls it
                cLines.Add "{ }"
            ElseIf bResult Then
                cLines.Add "{ " & pvGetTypeText(pvGetSlotType(uProgram, lIdx, uProgram.Procedures(lIdx).ResultSlot)) & " r = 0; p" & lIdx & "(" & Mid$(sArguments & ", &r", 3) & "); return r; }"
            Else
                cLines.Add "{ p" & lIdx & "(" & Mid$(sArguments, 3) & "); }"
            End If
        End If
    Next
    pvAddTypes uProgram, cLines
    If m_bDirect Then
        Exit Sub
    End If
    cLines.Add IIf(bLibrary, "vb_i4 VB_ENTRY " & STR_NATIVE_START & "(vb_ptr c, vb_ptr i, vb_ptr r)", "void VB_ENTRY " & STR_NATIVE_START & "(void)")
    cLines.Add "{"
    cLines.Add "    vb_i4 e;"
    pvPrepareGlobals uProgram, cLines
    cLines.Add "    e = p" & uProgram.StartProcedure & "(" & IIf(m_aInfo(uProgram.StartProcedure).InSlots, "vb_top", vbNullString) & ");"
    cLines.Add IIf(bLibrary, "    return 0x80040111;", "    f_ExitProcess(e == VB_END ? 0 : e);")
    cLines.Add "}"
    cLines.Add vbNullString
End Sub

'--- the types and the module variables that are never without memory
Private Sub pvPrepareGlobals(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long

    cLines.Add "    vb_types = vb_type_list;"
    If m_bDirect Then
        cLines.Add "    vb_places = vb_place_list;"
        cLines.Add "    vb_classes = vb_class_list;"
        cLines.Add "    vb_tables = vb_table_list;"
        cLines.Add "    vb_pools = " & IIf(m_lPools > 0, "&u" & m_lLastPool, "0") & ";"
        cLines.Add "    vb_type_count = " & UBound(uProgram.Types) - LNG_TYPE_FIRST + 1 & ";"
    End If
    cLines.Add "    own_start(" & LNG_OWN_STACK & ");"
    For lIdx = 0 To uProgram.GlobalCount - 1
        If GetTypeKind(uProgram.Types, uProgram.Globals(lIdx).DataType) = ucsKndArray Then
            If pvNeedsMemory(uProgram.Types, uProgram.Globals(lIdx).DataType) Then
                cLines.Add "    P(G(" & m_aOffsets(lIdx) & ")) = own_allocate(" & uProgram.Globals(lIdx).DataType & ");"
            End If
        End If
    Next
End Sub

'--- runs the program, shows the error that ends it and releases the module variables
Private Sub pvGenerateProgramStart(uProgram As UcsProgram, ByVal bWindowed As Boolean, cLines As Collection)
    Dim lIdx            As Long

    pvGenerateRuntimeStart uProgram, False, cLines
    cLines.Add "static void own_error_text(vb_ptr variable)"
    cLines.Add "{"
    cLines.Add "    vb_ptr b = vb_top;"
    cLines.Add "    p" & pvFindOwnProcedure(uProgram, STR_ERROR_TEXT) & "(b);"
    cLines.Add "    P(variable) = P(b);"
    cLines.Add "}"
    cLines.Add "static void own_show_error(vb_i4 e)"
    cLines.Add "{"
    cLines.Add "    const vb_i4 *s = own_find_place();"
    cLines.Add "    vb_ptr f = vb_files[s[3]];"
    cLines.Add "    own_set_error(e);"
    cLines.Add "    p" & FindReportProcedure(uProgram) & "((vb_ptr)&f, s[1], s[2], e, " & Abs(bWindowed) & ");"
    cLines.Add "}"
    cLines.Add "static void own_end_program(vb_i4 e)"
    cLines.Add "{"
    cLines.Add "    if (e == VB_END) f_ExitProcess(0);"
    cLines.Add "    own_show_error(e);"
    cLines.Add "    f_ExitProcess(1);"
    cLines.Add "}"
    If m_lShared > 0 Then
        Exit Sub
    End If
    cLines.Add "void VB_ENTRY " & STR_NATIVE_START & "(void)"
    cLines.Add "{"
    cLines.Add "    vb_i4 e, r = 0;"
    pvPrepareGlobals uProgram, cLines
    With uProgram.Procedures(uProgram.StartProcedure)
        cLines.Add "    e = p" & uProgram.StartProcedure & "(" & IIf(m_aInfo(uProgram.StartProcedure).InSlots, "vb_top", IIf(.ResultSlot >= 0, "&r", vbNullString)) & ");"
    End With
    cLines.Add "    if (e != 0) own_end_program(e);"
    cLines.Add "    if (e == 0) {"
    For lIdx = 0 To uProgram.GlobalCount - 1
        If HasOwnedValue(uProgram.Globals(lIdx).DataType) Then
            cLines.Add "        own_release_field(" & uProgram.Globals(lIdx).DataType & ", G(" & m_aOffsets(lIdx) & "));"
        End If
    Next
    cLines.Add "    }"
    cLines.Add "    f_ExitProcess(r);"
    cLines.Add "}"
    cLines.Add vbNullString
End Sub

'--- the functions that Windows calls in a DLL. The registry needs no code of the program, the first class runs its start
Private Sub pvGenerateLibraryStart(uProgram As UcsProgram, cLines As Collection)
    Dim vElem           As Variant

    cLines.Add "static void own_open_library(void)"
    cLines.Add "{"
    cLines.Add "    static vb_i4 done;"
    cLines.Add "    if (done) return;"
    cLines.Add "    done = 1;"
    pvPrepareGlobals uProgram, cLines
    cLines.Add "    vb_library_texts = vb_library_text_list;"
    cLines.Add "    vb_library_classes = vb_library_class_list;"
    cLines.Add "    vb_library_count = " & m_lShared & ";"
    cLines.Add "}"
    cLines.Add "vb_i4 VB_ENTRY " & STR_NATIVE_START & "(vb_ptr c, vb_ptr i, vb_ptr r)"
    cLines.Add "{"
    cLines.Add "    static vb_i4 state;"
    cLines.Add "    vb_i4 e;"
    cLines.Add "    P(r) = 0;"
    cLines.Add "    if (state == 0) {"
    cLines.Add "        own_open_library();"
    cLines.Add "        state = 1;"
    cLines.Add "        e = p" & uProgram.StartProcedure & "(" & IIf(m_aInfo(uProgram.StartProcedure).InSlots, "vb_top", vbNullString) & ");"
    cLines.Add "        if (e != 0) own_show_error(e);"
    cLines.Add "        else state = 2;"
    cLines.Add "    }"
    cLines.Add "    if (state == 1) return (vb_i4)0x8000FFFF;"
    cLines.Add "    return own_get_factory(c, i, (vb_ptr *)r);"
    cLines.Add "}"
    For Each vElem In Array("DllRegisterServer(void)|1, 0, 0", "DllUnregisterServer(void)|2, 0, 0", "DllInstall(vb_i4 install, vb_ptr text)|3, install, text")
        cLines.Add "vb_i4 VB_ENTRY vb_" & Split(vElem, "|")(0)
        cLines.Add "{"
        cLines.Add "    vb_i4 r = 0;"
        cLines.Add "    own_open_library();"
        cLines.Add "    return p" & FindRegisterProcedure(uProgram) & "(" & Split(vElem, "|")(1) & ", &r) == 0 ? r : (vb_i4)0x80040201;"
        cLines.Add "}"
    Next
    cLines.Add "vb_i4 VB_ENTRY vb_DllCanUnloadNow(void) { return 1; }"
    cLines.Add vbNullString
End Sub

'--- a name in the tables, the same one only once
Private Function pvGetNameText(sText As String) As String
    Dim lIdx            As Long

    If LenB(sText) = 0 Then
        pvGetNameText = "0"
        Exit Function
    End If
    lIdx = InternName(sText)
    If lIdx > UBound(m_aNames) Then
        ReDim Preserve m_aNames(0 To 2 * lIdx) As String
    End If
    If StrComp(m_aNames(lIdx), sText, vbBinaryCompare) = 0 Then
        pvGetNameText = "(vb_ptr)n" & lIdx & ".s"
        Exit Function
    ElseIf LenB(m_aNames(lIdx)) = 0 Then
        m_aNames(lIdx) = sText
        pvGetNameText = "n" & lIdx
    Else
        '--- the same name with other letters
        m_lOtherNames = m_lOtherNames + 1
        pvGetNameText = "o" & m_lOtherNames
    End If
    pvAddTextConstant m_cNameLines, pvGetNameText, sText
    pvGetNameText = "(vb_ptr)" & pvGetNameText & ".s"
End Function

'--- what calls by name need: the classes with their members and the procedures of these. Methods of a class can be called
'--- by others, so all of them have an entry
Private Sub pvAddTables(uProgram As UcsProgram, cLines As Collection)
    Dim cBody           As Collection
    Dim cClasses        As Collection
    Dim cShared         As Collection
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum

    ReDim m_aNames(0 To 1023) As String
    m_lPools = 0
    m_lOtherNames = 0
    Set m_cNameLines = New Collection
    Set cBody = New Collection
    Set cClasses = New Collection
    Set cShared = New Collection
    ReDim m_aIsListed(0 To uProgram.ProcedureCount) As Boolean
    For lIdx = 1 To m_lShared
        pvShareClass uProgram, m_aShared(lIdx), cBody
        cShared.Add "&s" & m_aShared(lIdx).DataType
    Next
    For eType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        Select Case uProgram.Types(eType).Kind
        Case ucsKndClass, ucsKndExternal, ucsKndSink
            pvAddClass uProgram, eType, cBody
            cClasses.Add "&c" & eType
        Case Else
            cClasses.Add "0"
        End Select
    Next
    pvAddInterfaces uProgram, cBody
    If m_lShared > 0 Then
        cBody.Add "static const vb_ptr vb_library_text_list[] = { " & pvGetNameText(m_aLibraryTexts(0)) & ", " & pvGetNameText(m_aLibraryTexts(1)) & ", " & pvGetNameText(m_aLibraryTexts(2)) & " };"
        cBody.Add "static const vb_shared *const vb_library_class_list[] = { " & ConcatCollection(cShared, ", ") & " };"
    End If
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).IsCallback Then
            pvListProcedure uProgram, lIdx, cBody
        End If
        If m_aInfo(lIdx).IsBound Then
            pvAddPool uProgram, lIdx, cBody
        End If
    Next
    cLines.Add ConcatCollection(m_cNameLines, vbCrLf)
    cLines.Add ConcatCollection(cBody, vbCrLf)
    cLines.Add "static const vb_class *const vb_class_list[] = { " & ConcatCollection(cClasses, ", ") & " };"
End Sub

'--- a class that other programs can use. The methods are called through its table, in the order of the type library
Private Sub pvShareClass(uProgram As UcsProgram, uClass As UcsSharedClassType, cLines As Collection)
    Dim cMethods        As Collection
    Dim lIdx            As Long
    Dim sName           As String
    Dim lProcedure      As Long

    Set cMethods = New Collection
    cMethods.Add "(void *)object_query, (void *)object_add_reference, (void *)object_release, (void *)shared_info_count, (void *)shared_info, (void *)object_find_names, (void *)object_invoke"
    For lIdx = 0 To uClass.MemberCount - 1
        sName = "k" & uClass.DataType & "_" & lIdx
        If uClass.Targets(lIdx) > LNG_FIELD_ID Then
            pvAddOutsideField uProgram, sName, uClass.DataType, uClass.Targets(lIdx) - LNG_FIELD_ID, uClass.Kinds(lIdx), cLines
        Else
            lProcedure = uProgram.Types(uClass.DataType).Methods(uClass.Targets(lIdx)).Procedure
            pvListProcedure uProgram, lProcedure, cLines
            pvAddOutsideMethod uProgram, sName, lProcedure, True, 0, cLines, IsShared:=True
        End If
        cMethods.Add "(void *)" & sName
    Next
    cLines.Add "static void *const t" & uClass.DataType & "[] = { " & ConcatCollection(cMethods, ", ") & " };"
    cLines.Add "static const vb_shared s" & uClass.DataType & " = { " & pvGetNameText(uClass.Name) & ", " & pvGetNameText(uClass.ClassId) & ", " & pvGetNameText(uClass.InterfaceId) & ", " & uClass.DataType & ", " & Abs(uClass.IsCreatable) & ", { " & pvGetIdValues(uClass.ClassId) & " }, { " & pvGetIdValues(uClass.InterfaceId) & " }, t" & uClass.DataType & " };"
End Sub

'--- a public variable of a class is a property for others
Private Sub pvAddOutsideField(uProgram As UcsProgram, sName As String, ByVal eClass As UcsDataTypeEnum, ByVal lField As Long, ByVal eKind As UcsMemberEnum, cLines As Collection)
    Dim eType           As UcsDataTypeEnum
    Dim eSlot           As UcsDataTypeEnum
    Dim sPlace          As String
    Dim sKind           As String

    eType = uProgram.Types(eClass).Fields(lField).DataType
    eSlot = GetSlotType(uProgram.Types, eType)
    sPlace = "self + O_HEADER + " & uProgram.Types(eClass).Fields(lField).Offset
    If eKind = ucsMbrGet Then
        If pvIsNumber(eSlot) Then
            cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr r) { if (r == 0) return (vb_i4)0x80004003; " & pvGetAccess(eSlot) & "(r) = " & pvGetAccess(eSlot) & "(" & sPlace & "); return 0; }"
        Else
            cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr r) { return own_get_field(self, " & lField & ", r); }"
        End If
        Exit Sub
    End If
    If pvIsNumber(eSlot) Then
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, " & pvGetOutsideType(eSlot) & " l1) { " & pvGetAccess(eSlot) & "(" & sPlace & ") = l1; return 0; }"
    ElseIf eSlot = ucsTypVar Then
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_variant l1) { return own_put_field(self, " & lField & ", " & eKind & ", 12, (vb_ptr)&l1); }"
    Else
        sKind = "own_kind(" & eType & ")"
        If eSlot = ucsTypArr Then
            sKind = "0x2000 | own_kind(" & uProgram.Types(eType).ElementType & ")"
        End If
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr l1) { return own_put_field(self, " & lField & ", " & eKind & ", " & sKind & ", l1); }"
    End If
End Sub

'--- the methods of the interfaces from type libraries that the classes implement, in the order of their tables
Private Sub pvAddInterfaces(uProgram As UcsProgram, cLines As Collection)
    Dim eClass          As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim cTables         As Collection
    Dim sName           As String
    Dim cMethods        As Collection
    Dim lMethod         As Long

    Set cTables = New Collection
    For eClass = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(eClass).Kind = ucsKndClass Then
            For lIdx = 1 To uProgram.Types(eClass).InterfaceCount
                eType = uProgram.Types(eClass).Interfaces(lIdx)
                If uProgram.Types(eType).FirstMethod <> 0 Then
                    sName = eClass & "_" & eType
                    Set cMethods = New Collection
                    cMethods.Add "(void *)view_query, (void *)view_add_reference, (void *)view_release"
                    If uProgram.Types(eType).FirstMethod > 3 Then
                        cMethods.Add "(void *)object_info_count, (void *)object_info, (void *)view_find_names, (void *)view_invoke"
                    End If
                    For lMethod = 1 To uProgram.Types(eType).MethodCount
                        pvAddOutsideMethod uProgram, "j" & sName & "_" & lMethod, pvFindLink(uProgram.Types(eClass), uProgram.Types(eType), lMethod), uProgram.Types(eType).Methods(lMethod).HasStatus, uProgram.Types(eType).Methods(lMethod).ArgSize, cLines
                        cMethods.Add "(void *)j" & sName & "_" & lMethod
                    Next
                    cLines.Add "static void *const w" & sName & "[] = { " & ConcatCollection(cMethods, ", ") & " };"
                    cTables.Add "{ " & eClass & ", " & eType & ", w" & sName & " }"
                End If
            Next
        End If
    Next
    cTables.Add "{ 0, 0, 0 }"
    cLines.Add "static const vb_table vb_table_list[] = { " & ConcatCollection(cTables, ", ") & " };"
End Sub

'--- the procedure of the class for a method of the interface, 0 if there is none
Private Function pvFindLink(uClass As UcsTypeInfo, uInterface As UcsTypeInfo, ByVal lMethod As Long) As Long
    Dim sName           As String
    Dim lIdx            As Long

    sName = GetShortName(uInterface.Name) & "_" & uInterface.Methods(lMethod).Name
    For lIdx = 1 To uClass.MethodCount
        If uClass.Methods(lIdx).Kind = uInterface.Methods(lMethod).Kind And StrComp(uClass.Methods(lIdx).Name, sName, vbTextCompare) = 0 Then
            pvFindLink = uClass.Methods(lIdx).Procedure
            Exit For
        End If
    Next
End Function

'--- a function with the convention of COM that calls a method of the program. With a status the result goes to an address,
'--- and errors become an HRESULT. IsShared is for classes of a DLL, whose clients can give any object
Private Sub pvAddOutsideMethod(uProgram As UcsProgram, sName As String, ByVal lProcedure As Long, ByVal bStatus As Boolean, ByVal lArgSize As Long, cLines As Collection, Optional ByVal IsShared As Boolean)
    Dim lIdx            As Long
    Dim sParams         As String
    Dim eResult         As UcsDataTypeEnum
    Dim sResult         As String

    If lProcedure = 0 Then
        For lIdx = 2 To lArgSize \ GetPointerSize()
            sParams = sParams & ", vb_ptr l" & lIdx
        Next
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self" & sParams & ") { return (vb_i4)0x80004001; }"
        Exit Sub
    End If
    eResult = ucsTypNone
    With uProgram.Procedures(lProcedure)
        If .ResultSlot >= 0 Then
            eResult = pvGetSlotType(uProgram, lProcedure, .ResultSlot)
        End If
        For lIdx = 1 To .ParamCount - 1
            sParams = sParams & ", " & pvGetOutsideType(pvGetSlotType(uProgram, lProcedure, lIdx)) & " l" & lIdx
        Next
        sResult = "vb_i4"
        If bStatus And eResult <> ucsTypNone Then
            sParams = sParams & ", vb_ptr r"
        ElseIf Not bStatus Then
            sResult = pvGetOutsideType(eResult)
        End If
        cLines.Add "static " & sResult & " VB_CALL " & sName & "(vb_ptr self" & sParams & ")"
        cLines.Add "{"
        cLines.Add "    vb_i4 n = " & .ParamCount & ", e;"
        cLines.Add "    vb_ptr b;"
        For lIdx = 1 To .ParamCount - 1
            If IsShared And pvIsClass(uProgram, .Locals(lIdx).DataType) Then
                If .Locals(lIdx).IsByRef Then
                    cLines.Add "    if (l" & lIdx & " != 0 && !own_fits(P(l" & lIdx & "), " & .Locals(lIdx).DataType & ")) return own_leave_error(VB_ERR_TYPE);"
                Else
                    cLines.Add "    if (!own_fits(l" & lIdx & ", " & .Locals(lIdx).DataType & ")) return own_leave_error(VB_ERR_TYPE);"
                End If
            End If
        Next
        cLines.Add "    b = own_start_call(self, n);"
    End With
    pvAddOutsideCall uProgram, lProcedure, 1, bStatus, eResult, cLines, IsShared:=IsShared
End Sub

Private Function pvIsClass(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetTypeKind(uProgram.Types, eType)
    Case ucsKndClass, ucsKndExternal
        pvIsClass = True
    End Select
End Function

'--- the body of such a function, after its first two variables
Private Sub pvAddOutsideCall(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lFirst As Long, ByVal bStatus As Boolean, ByVal eResult As UcsDataTypeEnum, cLines As Collection, Optional ByVal IsShared As Boolean)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sSlot           As String
    Dim bHeld           As Boolean

    If Not bStatus And eResult <> ucsTypNone Then
        cLines.Add "    " & pvGetOutsideType(eResult) & " r;"
    End If
    With uProgram.Procedures(lProcedure)
        For lIdx = lFirst To .ParamCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lIdx)
            sSlot = "b + " & lIdx * m_lSlotSize
            bHeld = (IsShared And .Locals(lIdx).IsByRef And GetTypeKind(uProgram.Types, .Locals(lIdx).DataType) = ucsKndExternal)
            If bHeld Then
                cLines.Add "    OUT_HOLDER(" & lIdx & ", l" & lIdx & ", " & .Locals(lIdx).DataType & ")"
            ElseIf .Locals(lIdx).IsByRef Then
                cLines.Add "    OUT_REFERENCE(" & lIdx & ", l" & lIdx & ")"
            Else
                Select Case eType
                Case ucsTypStr
                    cLines.Add "    OUT_TEXT(" & lIdx & ", l" & lIdx & ")"
                Case ucsTypObj
                    cLines.Add "    OUT_OBJECT(" & lIdx & ", l" & lIdx & ")"
                    If IsShared And pvIsClass(uProgram, .Locals(lIdx).DataType) Then
                        cLines.Add "    x_cast(" & sSlot & ", " & .Locals(lIdx).DataType & ");"
                    End If
                Case ucsTypVar
                    cLines.Add "    OUT_VARIANT(" & lIdx & ", l" & lIdx & ")"
                Case ucsTypRec, ucsTypArr
                    cLines.Add "    P(" & sSlot & ") = l" & lIdx & ";"
                Case Else
                    cLines.Add "    " & pvGetSlotAccess(eType) & "(" & sSlot & ") = l" & lIdx & ";"
                End Select
            End If
        Next
        cLines.Add "    e = own_run(&q" & lProcedure & ", b);"
        For lIdx = lFirst To .ParamCount - 1
            If IsShared And .Locals(lIdx).IsByRef And GetTypeKind(uProgram.Types, .Locals(lIdx).DataType) = ucsKndExternal Then
                cLines.Add "    own_return_object(l" & lIdx & ", OUT_PLACE(" & lIdx & "));"
            ElseIf .Locals(lIdx).IsByRef And IsOwnedType(uProgram.Types, .Locals(lIdx).DataType) And pvGetSlotTypeOf(uProgram, .Locals(lIdx).DataType) <> ucsTypRec Then
                cLines.Add "    if (l" & lIdx & " == 0) OWN_RELEASE(" & .Locals(lIdx).DataType & ", OUT_PLACE(" & lIdx & "));"
            End If
        Next
    End With
    cLines.Add "    OUT_END(n)"
    If IsShared And eResult = ucsTypObj Then
        If GetTypeKind(uProgram.Types, uProgram.Procedures(lProcedure).Locals(uProgram.Procedures(lProcedure).ResultSlot).DataType) = ucsKndExternal Then
            cLines.Add "    if (e == 0) own_give_object(b);"
        End If
    End If
    If bStatus Then
        cLines.Add "    if (e != 0) return own_leave_error(e);"
        If eResult <> ucsTypNone Then
            Select Case eResult
            Case ucsTypVar
                cLines.Add "    if (r != 0) *(vb_variant *)r = *(vb_variant *)b;"
            Case ucsTypRec
                cLines.Add "    if (P(b) != 0) { if (r != 0) COPY_BYTES(r, P(b), " & GetTypeSize(uProgram.Types, uProgram.Procedures(lProcedure).Locals(uProgram.Procedures(lProcedure).ResultSlot).DataType) & "); FREE(P(b)); }"
            Case Is >= ucsTypStr
                cLines.Add "    if (r != 0) P(r) = P(b);"
            Case Else
                cLines.Add "    if (r != 0) " & pvGetAccess(eResult) & "(r) = " & pvGetSlotAccess(eResult) & "(b);"
            End Select
        End If
        cLines.Add "    return 0;"
    Else
        cLines.Add "    if (e != 0) own_end_program(e);"
        If eResult <> ucsTypNone Then
            Select Case eResult
            Case ucsTypVar
                cLines.Add "    r = *(vb_variant *)b;"
            Case Is >= ucsTypStr
                cLines.Add "    r = P(b);"
            Case Else
                cLines.Add "    r = " & pvGetSlotAccess(eResult) & "(b);"
            End Select
            cLines.Add "    return r;"
        End If
    End If
    cLines.Add "}"
End Sub

Private Function pvGetSlotTypeOf(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As UcsDataTypeEnum
    pvGetSlotTypeOf = GetSlotType(uProgram.Types, eType)
End Function

'--- the type of a parameter or a result in a function that others call
Private Function pvGetOutsideType(ByVal eType As UcsDataTypeEnum) As String
    Select Case eType
    Case ucsTypNone
        pvGetOutsideType = "void"
    Case ucsTypBool, ucsTypInt
        pvGetOutsideType = "vb_i2"
    Case ucsTypByte
        pvGetOutsideType = "vb_u1"
    Case ucsTypVar
        pvGetOutsideType = "vb_variant"
    Case Is >= ucsTypStr
        pvGetOutsideType = "vb_ptr"
    Case Else
        pvGetOutsideType = pvGetTypeText(eType)
    End Select
End Function

Private Sub pvAddClass(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum, cLines As Collection)
    Dim lIdx            As Long
    Dim cFields         As Collection
    Dim cMethods        As Collection
    Dim cInterfaces     As Collection
    Dim sStart          As String
    Dim sEnd            As String

    Set cFields = New Collection
    Set cMethods = New Collection
    Set cInterfaces = New Collection
    With uProgram.Types(eType)
        For lIdx = 1 To .FieldCount
            cFields.Add "{ " & pvGetNameText(IIf(.Fields(lIdx).IsPublic, .Fields(lIdx).Name, vbNullString)) & ", " & .Fields(lIdx).DataType & ", " & .Fields(lIdx).Offset & ", " & Abs(.Fields(lIdx).IsPublic) & " }"
        Next
        If .Kind <> ucsKndExternal Or .FirstMethod <> 0 Then
            For lIdx = 1 To .MethodCount
                cMethods.Add "{ " & pvGetNameText(.Methods(lIdx).Name) & ", " & .Methods(lIdx).Kind & ", " & (Abs(.Methods(lIdx).IsPublic) + 2 * Abs(.Methods(lIdx).IsDefault) + 4 * Abs(.Methods(lIdx).IsEnumerator)) & ", " & .Methods(lIdx).MemberId & ", " & .Methods(lIdx).Procedure & ", " & .Methods(lIdx).Target & ", " & pvListProcedure(uProgram, .Methods(lIdx).Procedure, cLines) & ", " & pvGetNameText(IIf(.Kind = ucsKndExternal, .Methods(lIdx).ParamNames, vbNullString)) & " }"
            Next
        End If
        If .Kind <> ucsKndExternal Then
            sStart = pvListProcedure(uProgram, .Initialize, cLines)
            sEnd = pvListProcedure(uProgram, .Terminate, cLines)
        End If
        For lIdx = 1 To .InterfaceCount
            cInterfaces.Add .Interfaces(lIdx)
        Next
        pvAddList cLines, "vb_field f" & eType, cFields
        pvAddList cLines, "vb_member m" & eType, cMethods
        pvAddList cLines, "vb_i4 i" & eType, cInterfaces
        If LenB(.ClassId) <> 0 Then
            cLines.Add "static const vb_i4 g" & eType & "[4] = { " & pvGetIdValues(.ClassId) & " };"
        End If
        If LenB(.InterfaceId) <> 0 Then
            cLines.Add "static const vb_i4 h" & eType & "[4] = { " & pvGetIdValues(.InterfaceId) & " };"
        End If
        cLines.Add "static const vb_class c" & eType & " = { " & pvGetNameText(.Name) & ", " & .Kind & ", " & .Size & ", " & _
            cFields.Count & ", " & IIf(cFields.Count > 0, "f" & eType, "0") & ", " & cMethods.Count & ", " & IIf(cMethods.Count > 0, "m" & eType, "0") & ", " & _
            cInterfaces.Count & ", " & IIf(cInterfaces.Count > 0, "i" & eType, "0") & ", " & .BaseField & ", " & .ObjectField & ", " & .BaseField & ", " & .ElementType & ", " & _
            IIf(LenB(sStart) <> 0, sStart, "0") & ", " & IIf(LenB(sEnd) <> 0, sEnd, "0") & ", " & IIf(LenB(.ClassId) <> 0, "g" & eType, "0") & ", " & IIf(LenB(.InterfaceId) <> 0, "h" & eType, "0") & ", " & pvGetShared(eType) & ", " & Abs(IsDirectType(uProgram.Types, eType)) & " };"
    End With
End Sub

'--- the address of the part that other programs see, 0 if there is none
Private Function pvGetShared(ByVal eType As UcsDataTypeEnum) As String
    Dim lIdx            As Long

    pvGetShared = "0"
    For lIdx = 1 To m_lShared
        If m_aShared(lIdx).DataType = eType Then
            pvGetShared = "&s" & eType
            Exit For
        End If
    Next
End Function

Private Sub pvAddList(cLines As Collection, sName As String, cValues As Collection)
    If cValues.Count > 0 Then
        cLines.Add "static const " & sName & "[] = { " & ConcatCollection(cValues, ", ") & " };"
    End If
End Sub

'--- the address of the description of a procedure, which is added when it is needed first
Private Function pvListProcedure(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection) As String
    Dim cParams         As Collection
    Dim lIdx            As Long
    Dim eResult         As UcsDataTypeEnum
    Dim sValue          As String

    pvListProcedure = "0"
    If lProcedure = 0 Then
        Exit Function
    ElseIf Not m_aInfo(lProcedure).HasCode Then
        Exit Function
    End If
    pvListProcedure = "&q" & lProcedure
    If m_aIsListed(lProcedure) Then
        Exit Function
    End If
    m_aIsListed(lProcedure) = True
    Set cParams = New Collection
    eResult = ucsTypNone
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            sValue = "0"
            If .Locals(lIdx).IsOptional And Not IsEmpty(.Locals(lIdx).Value) Then
                sValue = "&v" & lProcedure & "_" & lIdx
                cLines.Add "static const vb_value v" & lProcedure & "_" & lIdx & " = { " & pvGetValueBits(.Locals(lIdx).Value) & " };"
            End If
            cParams.Add "{ " & pvGetNameText(.Locals(lIdx).Name) & ", " & .Locals(lIdx).DataType & ", " & (Abs(.Locals(lIdx).IsByRef) + 2 * Abs(.Locals(lIdx).IsOptional) + 4 * Abs(.Locals(lIdx).IsParamArray)) & ", " & sValue & " }"
        Next
        If .ResultSlot >= 0 Then
            eResult = .Locals(.ResultSlot).DataType
        End If
        pvAddList cLines, "vb_param a" & lProcedure, cParams
        pvAddEntry uProgram, lProcedure, cLines
        cLines.Add "static const vb_procedure q" & lProcedure & " = { e" & lProcedure & ", " & .ParamCount & ", " & eResult & ", " & IIf(cParams.Count > 0, "a" & lProcedure, "0") & " };"
    End With
End Function

'--- the parts of vb_value
Private Function pvGetValueBits(vValue As Variant) As String
    Dim aBits(0 To 1)   As Long

    If VarType(vValue) = vbString Then
        pvGetValueBits = "8, " & pvGetNameText(CStr(vValue)) & ", { 0, 0 }"
    Else
        Call CopyMemory(VarPtr(aBits(0)), VarPtr(vValue) + 8, 8)
        pvGetValueBits = VarType(vValue) & ", 0, { " & pvGetLong(aBits(0)) & ", " & pvGetLong(aBits(1)) & " }"
    End If
End Function

'--- the four numbers of a GUID in memory
Private Function pvGetIdValues(sId As String) As String
    Dim sText           As String
    Dim lIdx            As Long
    Dim lPart           As Long
    Dim sBytes          As String
    Dim aValues(0 To 3) As String

    sText = Replace(Replace(Replace(sId, "{", vbNullString), "}", vbNullString), "-", vbNullString)
    aValues(0) = "(vb_i4)0x" & Left$(sText, 8)
    aValues(1) = "(vb_i4)0x" & Mid$(sText, 13, 4) & Mid$(sText, 9, 4)
    For lPart = 2 To 3
        sBytes = vbNullString
        For lIdx = 0 To 3
            sBytes = Mid$(sText, lPart * 8 + 1 + lIdx * 2, 2) & sBytes
        Next
        aValues(lPart) = "(vb_i4)0x" & sBytes
    Next
    pvGetIdValues = Join(aValues, ", ")
End Function

'--- the description of a call by name, whose text is described in mdLateCalls.AddLateCall
Private Function pvGetCallName(uProcedure As UcsProcedure, ByVal lConstant As Long) As String
    Dim aParts()        As String
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim cNamed          As Collection

    pvGetCallName = "c" & m_lProcedure & "_" & lConstant
    If Not m_aTexts(lConstant) Then
        m_aTexts(lConstant) = True
        aParts = Split(uProcedure.Constants(lConstant), ",")
        lPos = InStr(aParts(2), ".")
        Set cNamed = New Collection
        Set m_cNameLines = m_cTexts
        For lIdx = 3 To UBound(aParts)
            cNamed.Add pvGetNameText(aParts(lIdx))
        Next
        If cNamed.Count > 0 Then
            m_cTexts.Add "static const vb_ptr " & pvGetCallName & "n[] = { " & ConcatCollection(cNamed, ", ") & " };"
        End If
        aParts(0) = aParts(0) & ", " & aParts(1) & ", " & pvGetNameText(Mid$(aParts(2), lPos + 1)) & ", " & pvGetNameText(Left$(aParts(2), lPos))
        m_cTexts.Add "static const vb_call_name " & pvGetCallName & " = { " & aParts(0) & ", " & cNamed.Count & ", " & IIf(cNamed.Count > 0, pvGetCallName & "n", "0") & " };"
    End If
End Function

'--- where the statements of each procedure are in the source, for the message about an error
Private Sub pvAddPlaces(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long
    Dim lStatement      As Long
    Dim cValues         As Collection
    Dim cPlaces         As Collection
    Dim cFiles          As Collection

    Set cFiles = New Collection
    For lIdx = 1 To UBound(uProgram.Files)
        pvAddTextConstant cLines, "f" & lIdx, uProgram.Files(lIdx)
        cFiles.Add "(vb_ptr)f" & lIdx & ".s"
    Next
    cLines.Add "static const vb_ptr vb_files[] = { 0, " & ConcatCollection(cFiles, ", ") & " };"
    Set cPlaces = New Collection
    For lIdx = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lIdx)
            If m_aInfo(lIdx).HasCode And Not .IsLibrary Then
                Set cValues = New Collection
                For lStatement = 1 To .StatementCount
                    cValues.Add .Statements(lStatement).Position & ", " & .Statements(lStatement).Line & ", " & .Statements(lStatement).Column & ", " & .File
                Next
                cLines.Add "static const vb_i4 d" & lIdx & "[] = { " & ConcatCollection(cValues, ", ") & ", 0x7FFFFFFF };"
                cPlaces.Add "d" & lIdx
            Else
                cPlaces.Add "0"
            End If
        End With
    Next
    cLines.Add "static const vb_i4 *const vb_place_list[] = { 0, " & ConcatCollection(cPlaces, ", ") & " };"
End Sub

'--- a text looks like a String in memory, but is part of the C code
Private Sub pvAddTextConstant(cLines As Collection, sName As String, sText As String)
    Dim lIdx            As Long
    Dim aValues()       As String

    ReDim aValues(0 To Len(sText)) As String
    For lIdx = 1 To Len(sText)
        aValues(lIdx - 1) = AscW(Mid$(sText, lIdx, 1)) And &HFFFF&
    Next
    aValues(Len(sText)) = "0"
    cLines.Add "static const struct { vb_i4 n; vb_u2 s[" & Len(sText) + 1 & "]; } " & sName & " = { " & LenB(sText) & ", { " & Join(aValues, ", ") & " } };"
End Sub

'--- for the functions that copy and release values, see vb_type in own.h
Private Sub pvAddTypes(uProgram As UcsProgram, cLines As Collection)
    Dim cTypes          As Collection
    Dim lType           As Long
    Dim cValues         As Collection
    Dim lIdx            As Long
    Dim lKind           As Long
    Dim lCount          As Long

    Set cTypes = New Collection
    For lType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        Set cValues = New Collection
        lCount = 0
        With uProgram.Types(lType)
            Select Case .Kind
            Case ucsKndRecord
                lKind = 1
                lCount = .FieldCount
                For lIdx = 1 To .FieldCount
                    cValues.Add .Fields(lIdx).DataType & ", " & .Fields(lIdx).Offset
                Next
            Case ucsKndFixedString
                lKind = 2
            Case ucsKndArray
                lKind = IIf(.DimCount > 0, 4, 3)
                lCount = .DimCount
                For lIdx = 0 To 2 * .DimCount - 1
                    cValues.Add pvGetLong(.Bounds(lIdx))
                Next
            Case ucsKndSink
                lKind = 6
            Case Else
                lKind = 5
            End Select
            If cValues.Count > 0 Then
                cLines.Add "static const vb_i4 y" & lType & "[] = { " & ConcatCollection(cValues, ", ") & " };"
            End If
            cTypes.Add "    { " & lKind & ", " & GetTypeSize(uProgram.Types, lType) & ", " & Abs(IsOwnedType(uProgram.Types, lType)) & ", " & .ElementType & ", " & lCount & ", " & IIf(cValues.Count > 0, "y" & lType, "0") & " },"
        End With
    Next
    cLines.Add "static const vb_type vb_type_list[] = {"
    cLines.Add ConcatCollection(cTypes, vbCrLf)
    cLines.Add "    { 0, 0, 0, 0, 0, 0 }"
    cLines.Add "};"
End Sub
