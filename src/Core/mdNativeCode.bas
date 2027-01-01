Attribute VB_Name = "mdNativeCode"
'=========================================================================
'
' VeryBasic
'
' Makes C code from the bytecode of a program that has no VM. Numbers are in C
' variables. Texts, objects and Variants are in a structure of their procedure,
' where an error finds and releases them, see vb_frame in runtime.h
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- the lines of the C code for compiling it in several files. All of them need the ones to HeadEnd. A unit has the number of
'--- its first line, and is a pool of method addresses or, after the line FrameMacro, a procedure
Public Type UcsNativeLayout
    HeadEnd             As Long
    TablesEnd           As Long
    FrameMacro          As Long
    UnitsEnd            As Long
    Units()             As Long
    UnitCount           As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- VARTYPE
Private Const VT_I8                         As Long = 20

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)

'=========================================================================
' Constants and member variables
'=========================================================================

'--- files and names
Private Const STR_HEADER                As String = "runtime.h"
Private Const STR_PROGRAM_HEADER        As String = "program.h"
Private Const STR_OWN_LIBRARY           As String = "own"
Private Const STR_MEMORY                As String = "g_uMem"
Public Const STR_NATIVE_START           As String = "vb_start"
Public Const STR_APARTMENT              As String = "Apartment"
Private Const STR_REGISTER              As String = "OwnRegister"
Private Const STR_REPORT                As String = "OwnReportFault"
Private Const STR_GET_VALUE             As String = "OwnGetValue"
Private Const STR_PUT_VALUE             As String = "OwnPutValue"
Private Const STR_FIND_FUNCTION         As String = "OwnFindFunction"
Private Const STR_TO_ANSI               As String = "OwnRecordToAnsi"
Private Const STR_FROM_ANSI             As String = "OwnAnsiToRecord"
Private Const STR_ERROR_TEXT            As String = "OwnErrDescription"
Private Const STR_CHANGE_CODE           As String = "VirtualProtect"
Private Const STR_CREATE_CLASS          As String = "createclassvar"
'--- expressions
Private Const LNG_MAX_EXPRESSION        As Long = 200
'--- Select Case
Private Const LNG_MIN_SWITCH            As Long = 4
Private Const LNG_MAX_RANGE             As Long = 256
'--- own functions
Private Const LNG_WINDOW_ARGUMENTS      As Long = 4
Private Const LNG_POOL_SIZE             As Long = 1024
Private Const LNG_MAX_CHECKED           As Long = 40
Private Const LNG_MAX_INLINE            As Long = 4096
'--- lines for a PDB file
Private Const STR_LINE                  As String = "#line "
Private Const LNG_MAX_JOINED            As Long = 4000

'--- program
Private m_aInfo()                   As UcsNativeInfo
Private m_aOffsets()                As Long
Private m_lSlotSize                 As Long
Private m_lObjectHeader             As Long
Private m_bHasLines                 As Boolean
'--- procedures of the runtime
Private m_aRuntime()                As Long
Private m_aOwnNames()               As String
Private m_aOwnNumbers()             As Long
Private m_lOwn                      As Long
'--- names and tables of a program without a VM
Private m_aNames()                  As String
Private m_lOtherNames               As Long
Private m_lPoolSize                 As Long
Private m_lPools                    As Long
Private m_lLastPool                 As Long
Private m_cNameLines                As Collection
Private m_bHasRecords               As Boolean
Private m_aShared()                 As UcsSharedClassType
Private m_lShared                   As Long
Private m_bIsLibrary                As Boolean
Private m_bIsApartment              As Boolean
Private m_bIsThreaded               As Boolean
Private m_lLocalSize                As Long
Private m_aShifts()                 As UcsShiftType
Private m_aTables()                 As UcsTableType
Private m_aLibraryTexts(0 To 3)     As String
Private m_aIsListed()               As Boolean
'--- memory operands
Private m_cMemory                   As Collection
Private m_cMemoryPlaces             As Collection
Private m_cMemoryTypes              As Collection
'--- current procedure
Private m_lProcedure                As Long
Private m_lLocals                   As Long
Private m_lNext                     As Long
Private m_lLock                     As Long
Private m_bReachable                As Boolean
Private m_aTargets()                As Boolean
Private m_aReferences()             As Long
Private m_aIsAfterJump()            As Boolean
Private m_aInSwitch()               As Boolean
'--- its values
Private m_aStack()                  As UcsStackEntry
Private m_lDepth                    As Long
Private m_aStates()                 As String
Private m_aInMemory()               As Boolean
Private m_aIsCopied()               As Boolean
Private m_aIsShared()               As Boolean
Private m_aIsVariant()              As Boolean
Private m_aInline()                 As Long
Private m_lInline                   As Long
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
Private m_bHasFrame                 As Boolean
Private m_bHasCalls                 As Boolean
Private m_lBlock                    As Long
Private m_lBlockStart               As Long
Private m_lCallBlock                As Long
Private m_lCallStart                As Long
Private m_bHasHandler               As Boolean
Private m_bHasFailures              As Boolean
Private m_bHasKept                  As Boolean
'--- its place for errors
Private m_lStart                    As Long
Private m_lStatement                As Long
Private m_lMarked                   As Long
Private m_sState                    As String

Private Type UcsNativeInfo
    HasCode             As Boolean
    IsCallback          As Boolean
    IsBound             As Boolean
    IsEvent             As Boolean
    CanChange           As Boolean
    Foreign             As Long
    CodeStart           As Long
    PoolPlace           As Long
End Type

'--- a String is borrowed when it still belongs to a variable, and is copied only when needed. An object or a
'--- Variant is borrowed from a parameter or a variable that nobody else can change, as long as only calls and calculations
'--- use it. For a Variant the text is an address
Private Enum UcsOwnerEnum
    ucsOwnSlot
    ucsOwnBorrowed
    ucsOwnMaybe
End Enum

'--- a value on the stack. Text is an expression without side effects, empty for a value in a slot. It has variables of
'--- the procedure and, when HasTemp is set, the temporary variable of the same place. Condition is the text of a Bool
'--- as C needs it, Owner is only for a String or an object. ArrayType is for the address of a variable with an array, ArrayData for the
'--- address of its elements if it is always the same. Table is the number of a variable that functions with a shift use, or 0
Private Type UcsStackEntry
    DataType            As UcsDataTypeEnum
    Text                As String
    Condition           As String
    HasTemp             As Boolean
    Owner               As UcsOwnerEnum
    ArrayType           As UcsDataTypeEnum
    ArrayData           As String
    Table               As Long
End Type

'=========================================================================
' Functions
'=========================================================================

'--- the C code for a program that is ready to be built, line by line. The result is the number of its functions
Public Function GenerateNativeCode(uProgram As UcsProgram, cLines As Collection, uLayout As UcsNativeLayout, Optional ByVal Unchecked As Boolean, Optional ByVal IsWindowed As Boolean, Optional ByVal IsLibrary As Boolean, Optional ByVal HasMemory As Boolean, Optional ByVal PoolSize As Long, Optional ByVal FindLeaks As Boolean, Optional ByVal HasLines As Boolean) As Long
    Dim sText           As String
    Dim lIdx            As Long
    Dim lSize           As Long

    m_bHasLines = HasLines
    m_lPoolSize = IIf(PoolSize > 0, PoolSize, LNG_POOL_SIZE)
    m_lSlotSize = GetSlotSize()
    '--- LNG_OBJECT_HEADER of the target
    m_lObjectHeader = 16 + 2 * GetPointerSize()
    pvReadProcedures uProgram
    If Unchecked Then
        cLines.Add "#define VB_UNCHECKED"
    End If
    If FindLeaks Then
        cLines.Add "#define VB_LEAKS"
    End If
    For lIdx = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(lIdx).ObjectField <> 0 Then
            cLines.Add "#define VB_HOST"
            Exit For
        End If
    Next
    m_bIsLibrary = IsLibrary
    m_bIsApartment = (m_aLibraryTexts(3) = STR_APARTMENT)
    m_bIsThreaded = (m_bIsApartment And Not IsLibrary)
    For lIdx = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(lIdx).SlotCount > 0 Then
            cLines.Add "#define VB_TABLES"
            Exit For
        End If
    Next
    If IsLibrary Then
        cLines.Add "#define VB_LIBRARY"
    Else
        m_lShared = 0
    End If
    If m_bIsApartment Then
        cLines.Add "#define VB_APARTMENT"
    End If
    If m_bIsThreaded Then
        cLines.Add "#define VB_THREADS"
    End If
    GetLibraryText STR_HEADER, sText
    cLines.Add sText
    GetLibraryText STR_PROGRAM_HEADER, sText
    cLines.Add sText
    ReDim m_aOffsets(0 To uProgram.GlobalCount) As Long
    For lIdx = 0 To uProgram.GlobalCount - 1
        m_aOffsets(lIdx) = lSize
        lSize = lSize + GetGlobalSlots(uProgram.Types, uProgram.Globals(lIdx).DataType) * m_lSlotSize
    Next
    pvReadMemory uProgram, HasMemory
    If m_bIsApartment Then
        cLines.Add "#define G(n) (own_get_local() + VB_LOCAL_HEAD + n)"
    Else
        cLines.Add "VB_SHARE VB_ALIGN vb_i4 vb_globals[" & (lSize \ 4 + 4) & "];"
        cLines.Add "#define G(n) ((vb_ptr)vb_globals + n)"
    End If
    m_lLocalSize = lSize
    For lIdx = 0 To uProgram.GlobalCount - 1
        If pvGetDimensions(uProgram, uProgram.Globals(lIdx).DataType) > 0 Then
            pvAddVariable "ga" & lIdx, pvGetArrayHead(pvGetDimensions(uProgram, uProgram.Globals(lIdx).DataType)) + GetTypeSize(uProgram.Types, uProgram.Globals(lIdx).DataType), cLines
        End If
    Next
    pvAddTableChecks uProgram, Unchecked, cLines
    cLines.Add vbNullString
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            cLines.Add pvGetPrototype(uProgram, lIdx) & ";"
        End If
        If m_aInfo(lIdx).IsCallback Then
            cLines.Add pvGetCallback(uProgram, lIdx) & ";"
        End If
        If m_aInfo(lIdx).CanChange Then
            pvAddChangedCall uProgram, lIdx, cLines
        End If
        If m_aInfo(lIdx).IsEvent Then
            cLines.Add "VB_KNOWN(const vb_param a" & lIdx & "[" & uProgram.Procedures(lIdx).ParamCount & "])"
        End If
        If m_aInfo(lIdx).IsBound And m_aInfo(lIdx).HasCode Then
            pvAddVariable "u" & lIdx & "o", m_lPoolSize * GetPointerSize(), cLines
            m_aInfo(lIdx).PoolPlace = m_lLocalSize - m_lPoolSize * GetPointerSize()
            cLines.Add "VB_KNOWN(vb_pool u" & lIdx & ")"
        End If
    Next
    uLayout.UnitCount = 0
    ReDim uLayout.Units(1 To 2 * uProgram.ProcedureCount + 1) As Long
    '--- a place for the names
    cLines.Add vbNullString
    uLayout.HeadEnd = cLines.Count
    pvAddTables uProgram, cLines
    uLayout.TablesEnd = cLines.Count
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).IsBound And m_aInfo(lIdx).HasCode Then
            pvStartUnit uLayout, cLines
            pvAddPool uProgram, lIdx, cLines
        End If
    Next
    cLines.Add "#define b ((vb_ptr)frame.s)"
    uLayout.FrameMacro = cLines.Count
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).HasCode Then
            pvStartUnit uLayout, cLines
            pvGenerateProcedure uProgram, lIdx, cLines
            GenerateNativeCode = GenerateNativeCode + 1
            ReportProgress "Making C code", Share:=lIdx / uProgram.ProcedureCount
        End If
    Next
    uLayout.UnitsEnd = cLines.Count
    cLines.Add "#undef b"
    pvAddPlaces uProgram, cLines
    pvGenerateProgramStart uProgram, IsWindowed Or IsLibrary, cLines
    If IsLibrary Then
        pvGenerateLibraryStart uProgram, cLines
    End If
    cLines.Add ConcatCollection(m_cNameLines, vbCrLf), After:=uLayout.HeadEnd
    cLines.Remove uLayout.HeadEnd
    Set m_cNameLines = Nothing
    Set m_cBody = Nothing
    Set m_cTemps = Nothing
End Function

Private Sub pvStartUnit(uLayout As UcsNativeLayout, cLines As Collection)
    uLayout.UnitCount = uLayout.UnitCount + 1
    uLayout.Units(uLayout.UnitCount) = cLines.Count + 1
End Sub

'--- memory with this name. Each apartment has its own, after the module variables
Private Sub pvAddVariable(sName As String, ByVal lSize As Long, cLines As Collection)
    If m_bIsApartment Then
        m_lLocalSize = (m_lLocalSize + 15) And Not 15
        cLines.Add "#define " & sName & " ((vb_ptr *)G(" & m_lLocalSize & "))"
        m_lLocalSize = m_lLocalSize + lSize
    Else
        cLines.Add "VB_SHARE VB_ALIGN vb_ptr " & sName & "[" & (lSize + GetPointerSize() - 1) \ GetPointerSize() & "];"
    End If
End Sub

Private Sub pvReadProcedures(uProgram As UcsProgram)
    Dim lIdx            As Long
    Dim lMethod         As Long
    Dim lStart          As Long
    Dim lPos            As Long
    Dim bCanChange      As Boolean

    lStart = 1
    ReDim m_aInfo(0 To uProgram.ProcedureCount) As UcsNativeInfo
    For lIdx = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lIdx)
            m_aInfo(lIdx).CodeStart = lStart
            lStart = lStart + .CodeSize
            m_aInfo(lIdx).HasCode = (.CodeSize > 0)
            lPos = 0
            Do While lPos < .CodeSize
                If .Code(lPos) = ucsOpcProcAddress Then
                    m_aInfo(.Code(lPos + 1)).IsCallback = True
                ElseIf .Code(lPos) = ucsOpcMethodAddress Then
                    pvBindProcedure uProgram, .Code(lPos + 1)
                ElseIf .Code(lPos) = ucsOpcNextEvent Then
                    m_aInfo(lIdx).IsEvent = (.ParamCount > 0)
                ElseIf .Code(lPos) = ucsOpcCallNative Then
                    bCanChange = bCanChange Or InStr(1, .Constants(.Code(lPos + 1)), "|" & STR_CHANGE_CODE & "|", vbTextCompare) > 0
                End If
                lPos = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            Loop
        End With
    Next
    For lIdx = 1 To uProgram.ProcedureCount
        m_aInfo(lIdx).CanChange = bCanChange And m_aInfo(lIdx).IsCallback And pvHasPlainValues(uProgram, lIdx)
    Next
    For lIdx = LNG_TYPE_FIRST To UBound(uProgram.Types)
        If uProgram.Types(lIdx).SlotCount > 0 Then
            For lMethod = 1 To uProgram.Types(lIdx).MethodCount
                m_aInfo(uProgram.Types(lIdx).Methods(lMethod).Procedure).Foreign = uProgram.Types(lIdx).Methods(lMethod).Foreign
            Next
        End If
    Next
End Sub

'--- numbers and addresses are the same for Windows and here
Private Function pvHasPlainValues(uProgram As UcsProgram, ByVal lProcedure As Long) As Boolean
    Dim lIdx            As Long
    Dim eResult         As UcsDataTypeEnum

    eResult = pvGetResultType(uProgram, lProcedure)
    pvHasPlainValues = (eResult = ucsTypNone Or pvIsNumber(eResult))
    For lIdx = 0 To uProgram.Procedures(lProcedure).ParamCount - 1
        pvHasPlainValues = pvHasPlainValues And pvIsNumber(pvGetSlotType(uProgram, lProcedure, lIdx))
    Next
End Function

'--- a program can write a jump to other machine code over a procedure, whose address it has from AddressOf. VB6 then jumps for
'--- each call, here the calls go through this function, which looks if the code is still the same
Private Sub pvAddChangedCall(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lIdx            As Long
    Dim sArguments      As String
    Dim sResult         As String
    Dim eResult         As UcsDataTypeEnum
    Dim sCall           As String

    For lIdx = 0 To uProgram.Procedures(lProcedure).ParamCount - 1
        sArguments = sArguments & ", l" & lIdx
    Next
    sArguments = "(" & Mid$(sArguments, 3) & ");"
    eResult = pvGetResultType(uProgram, lProcedure)
    If eResult <> ucsTypNone Then
        sResult = "return (" & pvGetOutsideType(eResult) & ")"
    End If
    cLines.Add "VB_SHARE vb_i4 y" & lProcedure & ";"
    sCall = IIf(uProgram.Procedures(lProcedure).IsCDecl, " VB_CDECL ", " VB_CALL ")
    cLines.Add "VB_SHARE " & Replace(Mid$(pvGetCallback(uProgram, lProcedure), Len("VB_CODE ") + 1), sCall & "w" & lProcedure & "(", " (" & sCall & "* volatile z" & lProcedure & ")(") & ";"
    cLines.Add "VB_INLINE " & pvGetSignature(uProgram, lProcedure, "o" & lProcedure, WithNames:=True) & " { if (*(volatile vb_i4 *)(vb_ptr)w" & lProcedure & " == y" & lProcedure & ") " & IIf(eResult <> ucsTypNone, "return ", vbNullString) & "p" & lProcedure & sArguments & " else " & sResult & "z" & lProcedure & sArguments & " }"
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
    pvIsNumber = (eType >= ucsTypBool And eType <= ucsTypDate Or eType = ucsTypRef)
End Function

Private Function pvGetSlotType(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lSlot As Long) As UcsDataTypeEnum
    With uProgram.Procedures(lProcedure).Locals(lSlot)
        If .IsByRef Then
            pvGetSlotType = ucsTypRef
        Else
            pvGetSlotType = GetSlotType(uProgram.Types, .DataType)
        End If
    End With
End Function

'--- the type of a C variable
Private Function pvGetTypeText(ByVal eType As UcsDataTypeEnum) As String
    pvGetTypeText = Split("vb_i4 vb_i4 vb_i4 vb_i4 vb_i8 vb_r4 vb_r8 vb_i8 vb_r8       vb_ptr")(eType)
End Function

'--- reads or writes a variable in memory. The rest of a slot can have any value
Private Function pvGetAccess(ByVal eType As UcsDataTypeEnum) As String
    pvGetAccess = Split("I2 U1 I2 I4 I8 R4 R8 I8 R8       P")(eType)
End Function

Private Function pvGetSlotAccess(ByVal eType As UcsDataTypeEnum) As String
    pvGetSlotAccess = Split("I4 I4 I4 I4 I8 R4 R8 I8 R8       P")(eType)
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
    pvGetTempName = Mid$("iiiiwfdcd      a", eType + 1, 1) & lDepth
End Function

Private Function pvGetValueType(ByVal eType As UcsDataTypeEnum) As String
    If pvIsNumber(eType) Then
        pvGetValueType = pvGetTypeText(eType)
    Else
        pvGetValueType = "vb_ptr"
    End If
End Function

Private Function pvGetResultType(uProgram As UcsProgram, ByVal lProcedure As Long) As UcsDataTypeEnum
    pvGetResultType = ucsTypNone
    If uProgram.Procedures(lProcedure).ResultSlot >= 0 Then
        pvGetResultType = pvGetSlotType(uProgram, lProcedure, uProgram.Procedures(lProcedure).ResultSlot)
    End If
End Function

'--- arguments stay with the caller. A Variant is the address of one, and a result of this type goes to the address r
Private Function pvGetSignature(uProgram As UcsProgram, ByVal lProcedure As Long, sName As String, Optional ByVal WithNames As Boolean) As String
    Dim lIdx            As Long
    Dim sParams         As String
    Dim eResult         As UcsDataTypeEnum
    Dim sResult         As String

    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            sParams = sParams & ", " & pvGetValueType(pvGetSlotType(uProgram, lProcedure, lIdx)) & IIf(WithNames, " l" & lIdx, vbNullString)
        Next
    End With
    eResult = pvGetResultType(uProgram, lProcedure)
    Select Case eResult
    Case ucsTypNone
        sResult = "void"
    Case ucsTypVar
        sResult = "void"
        sParams = sParams & ", vb_ptr" & IIf(WithNames, " r", vbNullString)
    Case Else
        sResult = pvGetValueType(eResult)
    End Select
    If LenB(sParams) = 0 Then
        sParams = ", void"
    End If
    pvGetSignature = sResult & " " & sName & "(" & Mid$(sParams, 3) & ")"
End Function

Private Function pvGetPrototype(uProgram As UcsProgram, ByVal lProcedure As Long) As String
    pvGetPrototype = "VB_CODE " & pvGetSignature(uProgram, lProcedure, "p" & lProcedure, WithNames:=True)
End Function

'--- a procedure with its arguments in slots, for calls by name
Private Sub pvAddEntry(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lParam          As Long
    Dim eType           As UcsDataTypeEnum
    Dim sPlace          As String
    Dim sArguments      As String
    Dim sCall           As String

    With uProgram.Procedures(lProcedure)
        For lParam = 0 To .ParamCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lParam)
            sPlace = "b + " & lParam * m_lSlotSize
            If eType = ucsTypVar Then
                sArguments = sArguments & ", " & sPlace
            Else
                sArguments = sArguments & ", " & IIf(pvIsNumber(eType), pvGetNumberAccess(eType), "P") & "(" & sPlace & ")"
            End If
        Next
    End With
    eType = pvGetResultType(uProgram, lProcedure)
    If eType = ucsTypVar Then
        sArguments = sArguments & ", r"
    End If
    sCall = "p" & lProcedure & "(" & Mid$(sArguments, 3) & ");"
    If eType <> ucsTypNone And eType <> ucsTypVar Then
        sCall = pvGetValueAccess(eType) & "(r) = " & sCall
    End If
    cLines.Add "static void VB_ENTRY e" & lProcedure & "(vb_ptr b, vb_ptr r) { " & sCall & " }"
End Sub

Private Function pvGetNumberAccess(ByVal eType As UcsDataTypeEnum) As String
    If pvIsNumber(eType) Then
        pvGetNumberAccess = pvGetAccess(eType)
    End If
End Function

Private Sub pvGenerateProcedure(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lPos            As Long
    Dim lIdx            As Long
    Dim lStatement      As Long
    Dim bFailures       As Boolean
    Dim bJump           As Boolean
    Dim cText           As Collection

    m_lProcedure = lProcedure
    m_lStart = m_aInfo(lProcedure).CodeStart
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
    m_bUsesSlots = False
    m_bHasFrame = False
    m_bHasCalls = False
    m_lBlock = -1
    m_lCallBlock = 0
    m_bHasHandler = False
    m_bHasFailures = False
    m_bHasKept = False
    m_lStatement = 0
    m_lMarked = 0
    pvReadTargets uProgram.Procedures(lProcedure)
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .LocalCount - 1
            m_aIsVariant(lIdx) = (lIdx < .ParamCount And pvGetSlotType(uProgram, lProcedure, lIdx) = ucsTypVar)
            If m_bHasHandler Or (lIdx >= .ParamCount And Not pvIsNumber(pvGetSlotType(uProgram, lProcedure, lIdx))) Then
                m_aInMemory(lIdx) = True
            End If
        Next
        pvPlaceRecords uProgram, uProgram.Procedures(lProcedure)
        ReDim m_aDrops(0 To .CodeSize) As String
        ReDim m_aStack(0 To .MaxStack + 1) As UcsStackEntry
        lStatement = 1
        Do While lPos < .CodeSize
            If m_aTargets(lPos) Then
                pvStartLabel lPos
                bJump = True
            End If
            If bJump Then
                m_lBlock = m_cBody.Count
                m_lBlockStart = lPos
                bJump = False
            End If
            If lStatement <= .StatementCount Then
                If .Statements(lStatement).Position = lPos Then
                    m_lStatement = lPos
                    If m_bReachable Then
                        If m_bHasLines Then
                            pvAddLineMark uProgram.Procedures(lProcedure), .Statements(lStatement).Line, m_cBody
                        Else
                            m_cBody.Add "    /* line " & .Statements(lStatement).Line & " */"
                        End If
                    End If
                    lStatement = lStatement + 1
                End If
            End If
            m_lNext = lPos + 2 + (GetOpcodeOperand(.Code(lPos)) = ucsOpdNone)
            If m_bReachable Then
                m_sState = pvGetStackState()
                bFailures = m_bHasFailures
                m_bHasFailures = False
                pvOwnObjects uProgram, lPos
                If pvGenerateSwitch(uProgram.Procedures(lProcedure), lPos) Then
                    bJump = True
                Else
                    pvGenerateInstruction uProgram, lPos
                    bJump = (.Code(lPos) = ucsOpcJumpIf Or .Code(lPos) = ucsOpcJumpIfNot)
                End If
                If m_bHasFailures Then
                    m_aDrops(lPos) = pvGetOwnedState(m_sState)
                End If
                m_bHasFailures = m_bHasFailures Or bFailures
            End If
            lPos = m_lNext
        Loop
        m_bHasFrame = m_bHasFrame Or m_bHasHandler
        For lIdx = 0 To UBound(m_aDrops)
            m_bHasFrame = m_bHasFrame Or LenB(m_aDrops(lIdx)) <> 0
        Next
        For lIdx = 0 To .LocalCount - 1
            m_bUsesSlots = m_bUsesSlots Or m_aInMemory(lIdx)
        Next
    End With
    cLines.Add vbNullString
    If m_bHasHandler Then
        pvAddStatements uProgram.Procedures(lProcedure), lProcedure, cLines
    End If
    If m_cTexts.Count > 0 Then
        cLines.Add ConcatCollection(m_cTexts, vbCrLf)
    End If
    pvAddPlan uProgram, lProcedure, cLines
    cLines.Add "/* " & pvGetPlainText(uProgram.Procedures(lProcedure).Name) & " */"
    Set cText = cLines
    If m_bHasLines Then
        Set cText = New Collection
        pvAddLineMark uProgram.Procedures(lProcedure), uProgram.Procedures(lProcedure).StartLine, cText
    End If
    If m_aShifts(lProcedure).Kind <> ucsShfNone Then
        cText.Add "VB_CODE " & pvGetSignature(uProgram, lProcedure, "pw" & lProcedure, WithNames:=True)
    Else
        cText.Add pvGetPrototype(uProgram, lProcedure)
    End If
    cText.Add "{"
    pvGenerateStart uProgram, lProcedure, cText
    If m_cBody.Count > 0 Then
        cText.Add ConcatCollection(m_cBody, vbCrLf)
    End If
    If m_bHasLines Then
        pvAddLineMark uProgram.Procedures(lProcedure), uProgram.Procedures(lProcedure).EndLine, cText
    End If
    pvGenerateEnd uProgram, lProcedure, cText
    cText.Add "}"
    If m_aShifts(lProcedure).Kind <> ucsShfNone Then
        pvAddShift uProgram, lProcedure, cText
    End If
    If m_bHasLines Then
        pvJoinLines cText, cLines
    End If
End Sub

'--- functions that an instruction of the processor can replace, see mdShift

'--- a table is checked at the first use after a change. Its state is 1 when it is right
Private Sub pvAddTableChecks(uProgram As UcsProgram, ByVal bUnchecked As Boolean, cLines As Collection)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sData           As String

    FindShifts uProgram, m_aShifts, m_aTables, Unchecked:=bUnchecked, HasTables:=Not m_bIsApartment
    For lIdx = 0 To uProgram.GlobalCount - 1
        If m_aTables(lIdx).Kind <> ucsTblNone Then
            eType = uProgram.Globals(lIdx).DataType
            sData = "G(" & m_aOffsets(lIdx) & ")"
            If m_aTables(lIdx).Kind <> ucsTblSign Then
                eType = uProgram.Types(eType).ElementType
                sData = "(vb_ptr)ga" & lIdx & " + VB_HEAD(1)"
            End If
            cLines.Add "VB_SHARE vb_i4 t" & lIdx & ";"
            cLines.Add "static VB_RARE vb_i4 tc" & lIdx & "(void) { return own_check_table(&t" & lIdx & ", " & sData & ", " & m_aTables(lIdx).Kind & ", " & m_aTables(lIdx).Used & ", " & GetTypeSize(uProgram.Types, eType) & "); }"
        End If
    Next
End Sub

'--- the function of the program does the work for other counts and while a table has other values
Private Sub pvAddShift(uProgram As UcsProgram, ByVal lProcedure As Long, cText As Collection)
    Dim lIdx            As Long
    Dim sCondition      As String
    Dim sArguments      As String
    Dim sValue          As String
    Dim sCount          As String
    Dim sMacro          As String
    Dim eType           As UcsDataTypeEnum

    With m_aShifts(lProcedure)
        eType = uProgram.Procedures(lProcedure).Locals(.ValueParam).DataType
        sValue = pvGetShiftArgument(uProgram, lProcedure, .ValueParam)
        sCount = .First
        If .CountParam >= 0 Then
            sCount = pvGetShiftArgument(uProgram, lProcedure, .CountParam)
            sCondition = " && (vb_u4)(" & sCount & " - " & .First & ") <= " & .Last - .First & "u"
        End If
        For lIdx = 0 To .GlobalCount - 1
            sCondition = sCondition & " && (t" & .Globals(lIdx) & " == 1 || tc" & .Globals(lIdx) & "())"
        Next
        For lIdx = 0 To uProgram.Procedures(lProcedure).ParamCount - 1
            sArguments = sArguments & ", l" & lIdx
        Next
        sMacro = Split("VB_ROTL VB_ROTR VB_SHL VB_SHR VB_SAR VB_SWAP")(.Kind - 1)
    End With
    cText.Add pvGetPrototype(uProgram, lProcedure)
    cText.Add "{"
    cText.Add "    " & IIf(LenB(sCondition) <> 0, "if (" & Mid$(sCondition, 5) & ") ", vbNullString) & "return " & sMacro & IIf(eType = ucsTypPtr, "64", "32") & "(" & sValue & ", " & sCount & ");"
    cText.Add "    return pw" & lProcedure & "(" & Mid$(sArguments, 3) & ");"
    cText.Add "}"
End Sub

Private Function pvGetShiftArgument(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lParam As Long) As String
    pvGetShiftArgument = "l" & lParam
    With uProgram.Procedures(lProcedure).Locals(lParam)
        If .IsByRef Then
            pvGetShiftArgument = pvGetAccess(.DataType) & "(l" & lParam & ")"
        End If
    End With
End Function

Private Function pvGetTable(ByVal lVariable As Long) As Long
    If m_aTables(lVariable).Kind <> ucsTblNone Then
        pvGetTable = lVariable + 1
    End If
End Function

Private Sub pvChangeTable(ByVal lTable As Long)
    If lTable <> 0 Then
        pvAdd "t" & lTable - 1 & " = 0;"
    End If
End Sub

'--- what follows is from this line of the .veb file. The files of the standard library are not on the disk
Private Sub pvAddLineMark(uProcedure As UcsProcedure, ByVal lLine As Long, cText As Collection)
    If lLine > 0 And Not uProcedure.IsLibrary Then
        cText.Add STR_LINE & lLine & " """ & Replace(STR_LINE_FILE, "%1", uProcedure.File) & """"
    End If
End Sub

'--- compilers count the lines after a mark, so all C code of a statement has to be on one line, or on more with the same mark
Private Sub pvJoinLines(cText As Collection, cLines As Collection)
    Dim cJoined         As Collection
    Dim sMark           As String
    Dim lSize           As Long
    Dim vElem           As Variant

    Set cJoined = New Collection
    For Each vElem In Split(ConcatCollection(cText, vbCrLf), vbCrLf)
        If Left$(vElem, Len(STR_LINE)) = STR_LINE Or lSize > LNG_MAX_JOINED Then
            pvAddJoined cJoined, sMark, cLines
            lSize = 0
        End If
        If Left$(vElem, Len(STR_LINE)) = STR_LINE Then
            sMark = vElem
        Else
            cJoined.Add vElem
            lSize = lSize + Len(vElem)
        End If
    Next
    pvAddJoined cJoined, sMark, cLines
    cLines.Add STR_LINE & "1 """ & Replace(STR_LINE_FILE, "%1", 0) & """"
End Sub

Private Sub pvAddJoined(cJoined As Collection, sMark As String, cLines As Collection)
    If cJoined.Count > 0 Then
        If LenB(sMark) <> 0 Then
            cLines.Add sMark
        End If
        cLines.Add ConcatCollection(cJoined, " ")
        Set cJoined = New Collection
    End If
End Sub

'--- UDTs and texts with a fixed length are in the structure of the procedure, after its slots
Private Sub pvPlaceRecords(uProgram As UcsProgram, uProcedure As UcsProcedure)
    Dim lIdx            As Long
    Dim lSize           As Long
    Dim lDims           As Long

    ReDim m_aInline(0 To uProcedure.LocalCount) As Long
    m_lInline = pvGetSlotCount(uProcedure) * m_lSlotSize
    For lIdx = uProcedure.ParamCount To uProcedure.LocalCount - 1
        If lIdx <> uProcedure.ResultSlot And Not uProcedure.Locals(lIdx).IsByRef Then
            lDims = pvGetDimensions(uProgram, uProcedure.Locals(lIdx).DataType)
            If lDims > 0 Or pvNeedsMemory(uProgram.Types, uProcedure.Locals(lIdx).DataType) Then
                lSize = GetTypeSize(uProgram.Types, uProcedure.Locals(lIdx).DataType) + IIf(lDims > 0, pvGetArrayHead(lDims), 0)
                If lSize <= LNG_MAX_INLINE Then
                    m_aInline(lIdx) = m_lInline
                    m_lInline = m_lInline + ((lSize + 7) And Not 7)
                End If
            End If
        End If
    Next
End Sub

'--- VB_HEAD in runtime.h
Private Function pvGetArrayHead(ByVal lDims As Long) As Long
    pvGetArrayHead = 16 + ((8 + 2 * GetPointerSize() + 8 * lDims + 15) And Not 15)
End Function

'--- one more than the values of an expression, for a result
Private Function pvGetSlotCount(uProcedure As UcsProcedure) As Long
    pvGetSlotCount = uProcedure.LocalCount + uProcedure.MaxStack + 2
End Function

'--- what own_raise has to know about the procedure
Private Sub pvAddPlan(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim cValues         As Collection
    Dim cStates         As Collection
    Dim lIdx            As Long

    Set cValues = New Collection
    Set cStates = New Collection
    With uProgram.Procedures(lProcedure)
        For lIdx = .ParamCount To .LocalCount - 1
            pvAddValue uProgram, .Locals(lIdx), lIdx, cValues
        Next
        For lIdx = 0 To .ParamCount - 1
            If m_aIsCopied(lIdx) Then
                pvAddValue uProgram, .Locals(lIdx), lIdx, cValues
            End If
        Next
    End With
    m_bHasFrame = m_bHasFrame Or cValues.Count > 0
    If Not m_bHasFrame Then
        Exit Sub
    End If
    m_bUsesSlots = True
    For lIdx = 0 To UBound(m_aDrops)
        If LenB(m_aDrops(lIdx)) <> 0 Then
            cStates.Add "{ " & lIdx & ", """ & m_aDrops(lIdx) & """ }"
        End If
    Next
    If m_bHasHandler Then
        pvAddKept uProgram, lProcedure, cLines
    End If
    If cStates.Count > 0 Then
        cLines.Add "static const vb_state xs" & lProcedure & "[] = { " & ConcatCollection(cStates, ", ") & ", { 0, 0 } };"
    End If
    If cValues.Count > 0 Then
        cLines.Add "static const vb_i4 xv" & lProcedure & "[] = { " & ConcatCollection(cValues, ", ") & ", -1 };"
    End If
    cLines.Add "static const vb_plan xp" & lProcedure & " = { sizeof(" & IIf(m_bHasHandler, "vb_handler", "vb_frame") & "), " & m_lLocals * m_lSlotSize & ", " & _
        IIf(cValues.Count > 0, "xv" & lProcedure, "0") & ", " & IIf(cStates.Count > 0, "xs" & lProcedure, "0") & ", " & Abs(m_bHasHandler) & " };"
End Sub

'--- the values that a statement keeps until its end, which are released when it fails
Private Sub pvAddKept(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim cValues         As Collection
    Dim lIdx            As Long
    Dim cValue          As Collection

    Set cValues = New Collection
    With uProgram.Procedures(lProcedure)
        For lIdx = .ParamCount To .LocalCount - 1
            If .Locals(lIdx).Role >= LNG_ROLE_TEMP And .Locals(lIdx).Statement > 0 Then
                Set cValue = New Collection
                pvAddValue uProgram, .Locals(lIdx), lIdx, cValue
                If cValue.Count > 0 Then
                    cValues.Add .Statements(.Locals(lIdx).Statement).Position & ", " & cValue.Item(1)
                End If
            End If
        Next
    End With
    m_bHasKept = (cValues.Count > 0)
    If m_bHasKept Then
        cLines.Add "static const vb_i4 xk" & lProcedure & "[] = { " & ConcatCollection(cValues, ", ") & ", -1 };"
    End If
End Sub

'--- the type and the place of a variable that has to be released
Private Sub pvAddValue(uProgram As UcsProgram, uVariable As UcsVariable, ByVal lSlot As Long, cValues As Collection)
    If uVariable.IsByRef Or Not HasOwnedValue(uVariable.DataType) Then
        Exit Sub
    ElseIf m_aInline(lSlot) <> 0 Then
        If IsOwnedType(uProgram.Types, uVariable.DataType) Then
            If GetSlotType(uProgram.Types, uVariable.DataType) = ucsTypArr Then
                cValues.Add uVariable.DataType & ", " & lSlot * m_lSlotSize
            Else
                cValues.Add uVariable.DataType & ", " & m_aInline(lSlot)
            End If
        End If
    ElseIf GetSlotType(uProgram.Types, uVariable.DataType) = ucsTypRec Then
        cValues.Add (uVariable.DataType Or &H10000) & ", " & lSlot * m_lSlotSize
    Else
        cValues.Add uVariable.DataType & ", " & lSlot * m_lSlotSize
    End If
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

'--- positions that need a label, and variables whose address is used. A parameter that is changed needs a copy, and one
'--- that others can change is shared
Private Sub pvReadTargets(uProcedure As UcsProcedure)
    Dim lPos            As Long
    Dim lSlot           As Long
    Dim aParts()        As String
    Dim bAll            As Boolean
    Dim lIdx            As Long

    ReDim m_aTargets(0 To uProcedure.CodeSize) As Boolean
    ReDim m_aReferences(0 To uProcedure.CodeSize) As Long
    ReDim m_aIsAfterJump(0 To uProcedure.CodeSize) As Boolean
    ReDim m_aInSwitch(0 To uProcedure.CodeSize) As Boolean
    ReDim m_aStates(0 To uProcedure.CodeSize) As String
    ReDim m_aInMemory(0 To uProcedure.LocalCount + 4) As Boolean
    ReDim m_aIsCopied(0 To uProcedure.LocalCount + 4) As Boolean
    ReDim m_aIsShared(0 To uProcedure.LocalCount + 4) As Boolean
    ReDim m_aIsVariant(0 To uProcedure.LocalCount + 4) As Boolean
    Do While lPos < uProcedure.CodeSize
        Select Case GetOpcodeOperand(uProcedure.Code(lPos))
        Case ucsOpdTarget
            m_aTargets(uProcedure.Code(lPos + 1)) = True
            m_aReferences(uProcedure.Code(lPos + 1)) = m_aReferences(uProcedure.Code(lPos + 1)) + 1
        Case ucsOpdSlot
            lSlot = uProcedure.Code(lPos + 1)
            Select Case uProcedure.Code(lPos) And LNG_OPCODE_FAMILY
            Case ucsOpcLoadLocalLong And LNG_OPCODE_FAMILY, ucsOpcLoadRefLong And LNG_OPCODE_FAMILY, ucsOpcStoreRefLong And LNG_OPCODE_FAMILY
                '--- the value of the parameter is enough
            Case ucsOpcStoreLocalLong And LNG_OPCODE_FAMILY
                '--- numbers can use a C variable
                If Not pvIsNumber(uProcedure.Code(lPos) And LNG_OPCODE_TYPE) Then
                    pvUseMemory lSlot
                End If
            Case Else
                If uProcedure.Code(lPos) <> ucsOpcPushParamRef Then
                    pvUseMemory lSlot
                    If Not pvIsLocalUse(uProcedure, lPos) Then
                        m_aIsShared(lSlot) = True
                    End If
                End If
                If uProcedure.Code(lPos) = ucsOpcEachStart Or uProcedure.Code(lPos) = ucsOpcEachNext Then
                    pvUseMemory lSlot + 1
                    pvUseMemory lSlot + 2
                    pvUseMemory lSlot + 3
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
            pvKeepInMemory uProcedure
        Case ucsOpcCallNative
            aParts = Split(uProcedure.Constants(uProcedure.Code(lPos + 1)), "|")
            If aParts(1) Like "*P?" Then
                pvKeepInMemory uProcedure
            ElseIf aParts(0) Like "*[FR]*" And uProcedure.ResultSlot >= 0 Then
                pvUseMemory uProcedure.ResultSlot
            End If
        Case ucsOpcJump
            m_aIsAfterJump(lPos + 2) = True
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

Private Sub pvUseMemory(ByVal lSlot As Long)
    m_aInMemory(lSlot) = True
    m_aIsCopied(lSlot) = True
End Sub

'--- the next instruction uses the address and nobody keeps it
Private Function pvIsLocalUse(uProcedure As UcsProcedure, ByVal lPos As Long) As Boolean
    If uProcedure.Code(lPos) = ucsOpcClearLocal Then
        pvIsLocalUse = True
    ElseIf uProcedure.Code(lPos) = ucsOpcPushLocalRef And lPos + 2 < uProcedure.CodeSize Then
        Select Case uProcedure.Code(lPos + 2) And LNG_OPCODE_FAMILY
        Case ucsOpcLoadIndLong And LNG_OPCODE_FAMILY, ucsOpcStoreIndLong And LNG_OPCODE_FAMILY
            pvIsLocalUse = True
        Case Else
            pvIsLocalUse = (uProcedure.Code(lPos + 2) = ucsOpcAppend)
        End Select
    End If
End Function

'--- the values of all variables are in their slots
Private Sub pvKeepInMemory(uProcedure As UcsProcedure)
    Dim lIdx            As Long

    For lIdx = 0 To uProcedure.LocalCount - 1
        pvUseMemory lIdx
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
    If m_bReachable Then
        pvClearMark
    End If
    m_bReachable = True
    m_cBody.Add "L" & lPos & ":;"
    m_lMarked = IIf(m_bHasHandler Or LenB(pvGetOwnedState(pvGetStackState())) <> 0, -1, 0)
End Sub

'--- before a call that can leave the procedure with an error: where the values of the expression are described
Private Sub pvMarkPosition(uProgram As UcsProgram, ByVal lPos As Long, Optional ByVal IsLibrary As Boolean)
    Dim sState          As String

    sState = pvGetOwnedState(pvGetStackState())
    pvNoteCall
    If LenB(sState) <> 0 Or (m_bHasHandler And m_lMarked <> m_lStatement) Then
        m_aDrops(lPos) = sState
        If m_lMarked <> lPos Then
            m_lMarked = lPos
            pvAdd pvGetFrame() & ".position = " & lPos & ";"
            m_bHasFrame = True
        End If
        If LenB(sState) = 0 Then
            '--- good for all other calls of the statement
            m_lMarked = m_lStatement
        End If
    ElseIf Not m_bHasHandler Then
        pvClearMark
    End If
    If IsLibrary And Not uProgram.Procedures(m_lProcedure).IsLibrary Then
        pvAdd "vb_site = " & m_lStart + lPos & ";"
    End If
End Sub

Private Sub pvNoteCall()
    m_bHasCalls = True
    If m_lCallBlock = 0 Or m_lCallBlock = m_lBlock Then
        m_lCallBlock = m_lBlock
        m_lCallStart = m_lBlockStart
    Else
        m_lCallBlock = -1
    End If
End Sub

'--- a position with values must not stay when they are gone
Private Sub pvClearMark()
    If m_lMarked <> 0 And Not m_bHasHandler Then
        If LenB(pvGetOwnedState(pvGetStackState())) = 0 Then
            m_lMarked = 0
            m_bHasFrame = True
            pvAdd pvGetFrame() & ".position = 0;"
        End If
    End If
End Sub

'--- after code that runs only sometimes
Private Sub pvMergeMark(ByVal lMarked As Long)
    If m_lMarked <> lMarked Then
        m_lMarked = -1
    End If
End Sub

Private Function pvGetFrame() As String
    pvGetFrame = IIf(m_bHasHandler, "frame.f.f", "frame.f")
End Function

'--- empty when there is nothing to release
Private Function pvGetOwnedState(sState As String) As String
    If sState Like "*[sova]*" Then
        pvGetOwnedState = sState
    End If
End Function

Private Sub pvSettleStack()
    Dim lIdx            As Long

    For lIdx = 0 To m_lDepth - 1
        pvUseTemp lIdx
    Next
End Sub

Private Sub pvJumpTo(ByVal lPos As Long, sCondition As String)
    Dim lIdx            As Long
    Dim sState          As String

    pvClearMark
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

'--- the address of a variable. A parameter of type Variant is the address of its value, unless it has a copy
Private Function pvGetLocal(ByVal lSlot As Long) As String
    If m_aIsVariant(lSlot) And Not m_aIsCopied(lSlot) Then
        pvGetLocal = pvGetPointer(lSlot)
    Else
        m_bUsesSlots = True
        pvGetLocal = "b + " & lSlot * m_lSlotSize
    End If
End Function

'--- a variable with a text or an object
Private Function pvGetLocalValue(ByVal lSlot As Long) As String
    If m_aInMemory(lSlot) Then
        pvGetLocalValue = "P(" & pvGetLocal(lSlot) & ")"
    Else
        pvGetLocalValue = "l" & lSlot
    End If
End Function

'--- the address of a value on the stack
Private Function pvGetPlace(ByVal lIndex As Long) As String
    m_bUsesSlots = True
    pvGetPlace = "b + " & (m_lLocals + lIndex) * m_lSlotSize
End Function

'--- places for a function of the runtime, numbers are only in C variables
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
            pvSetOwned lIndex, "s"
        ElseIf .DataType = ucsTypObj And .Owner = ucsOwnBorrowed Then
            pvAdd "LOAD_VALUE(" & pvGetPlace(lIndex) & ", " & .Text & ")"
            pvSetOwned lIndex, "o"
        ElseIf .DataType = ucsTypVar And .Owner = ucsOwnBorrowed Then
            pvAdd "LOAD_VAR(" & pvGetPlace(lIndex) & ", " & .Text & ")"
            pvSetOwned lIndex, "v"
        End If
    End With
End Sub

Private Sub pvSetOwned(ByVal lIndex As Long, sKind As String)
    With m_aStack(lIndex)
        .Text = vbNullString
        .Owner = ucsOwnSlot
        .HasTemp = False
    End With
    If lIndex < Len(m_sState) Then
        Mid$(m_sState, lIndex + 1, 1) = sKind
    End If
End Sub

'--- an instruction needs its objects and Variants in slots. A call and a calculation can use borrowed ones
Private Sub pvOwnObjects(uProgram As UcsProgram, ByVal lPos As Long)
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lIdx            As Long

    Select Case uProgram.Procedures(m_lProcedure).Code(lPos)
    Case ucsOpcCall, ucsOpcCallMethod
        Exit Sub
    Case ucsOpcAddLong And LNG_OPCODE_FAMILY To (ucsOpcGeLong And LNG_OPCODE_FAMILY) + LNG_OPCODE_TYPES - 1
        If pvIsFastVariant(uProgram.Procedures(m_lProcedure).Code(lPos)) Then
            Exit Sub
        End If
    Case ucsOpcCompareTyped
        If (uProgram.Procedures(m_lProcedure).Code(lPos + 1) And LNG_COMPARE_TEXT) = 0 Then
            Exit Sub
        End If
    End Select
    GetStackEffect uProgram, m_lProcedure, lPos, lPops, ePush
    For lIdx = IIf(lPops > m_lDepth, 0, m_lDepth - lPops) To m_lDepth - 1
        If m_aStack(lIdx).DataType = ucsTypObj Or m_aStack(lIdx).DataType = ucsTypVar Then
            pvOwnText lIdx
        End If
    Next
End Sub

'--- see pvCalculateVariants
Private Function pvIsFastVariant(ByVal eOpcode As UcsOpcodeEnum) As Boolean
    If (eOpcode And LNG_OPCODE_TYPE) = ucsTypVar Then
        Select Case eOpcode And LNG_OPCODE_FAMILY
        Case ucsOpcNegVar And LNG_OPCODE_FAMILY, ucsOpcNotVar And LNG_OPCODE_FAMILY, ucsOpcPowVar And LNG_OPCODE_FAMILY, ucsOpcEqvVar And LNG_OPCODE_FAMILY, ucsOpcImpVar And LNG_OPCODE_FAMILY
            pvIsFastVariant = False
        Case Else
            pvIsFastVariant = True
        End Select
    End If
End Function

Private Sub pvOwnTexts(ByVal lCount As Long)
    Dim lIdx            As Long

    For lIdx = 0 To lCount - 1
        pvOwnText lIdx
    Next
End Sub

'--- a call can change all variables but those that only this procedure knows
Private Sub pvOwnShared(ByVal lFirst As Long, ByVal lLast As Long)
    Dim lIdx            As Long

    For lIdx = lFirst To lLast
        If m_aStack(lIdx).DataType = ucsTypStr And m_aStack(lIdx).Owner = ucsOwnBorrowed Then
            If Not pvIsStable(m_aStack(lIdx).Text) Then
                pvOwnText lIdx
            End If
        End If
    Next
End Sub

'--- a constant, a short text, a parameter or a variable whose address nobody has
Private Function pvIsStable(sText As String) As Boolean
    Dim lSlot           As Long

    If sText Like "(vb_ptr)t*" Or sText = "0" Or sText Like "a#*" Then
        pvIsStable = True
    ElseIf sText Like "l#*" Then
        pvIsStable = True
    ElseIf sText Like "P(b + #*)" And Not sText Like "P(b + *[!0-9]*)" Then
        lSlot = CLng(Mid$(sText, 7, Len(sText) - 7)) \ m_lSlotSize
        If lSlot < m_lLocals Then
            pvIsStable = Not m_aIsShared(lSlot)
        End If
    End If
End Function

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

'--- the result of a function of the runtime is in the slot at the top
Private Sub pvPushSlot(ByVal eType As UcsDataTypeEnum)
    Dim sName           As String

    If eType <> ucsTypNone Then
        sName = pvPushTemp(eType)
        If LenB(sName) <> 0 Then
            pvAdd sName & " = " & pvGetAccess(eType) & "(" & pvGetPlace(m_lDepth - 1) & ");"
        End If
    End If
End Sub

'--- a function of the runtime executes the instruction. A harmless one does not change variables of type String
Private Sub pvExecute(uProgram As UcsProgram, ByVal lPos As Long, Optional ByVal Harmless As Boolean)
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim eOpcode         As UcsOpcodeEnum
    Dim lCallee         As Long

    GetStackEffect uProgram, m_lProcedure, lPos, lPops, ePush
    If Not Harmless Then
        pvOwnShared 0, m_lDepth - lPops - 1
    End If
    pvNoteCall
    eOpcode = uProgram.Procedures(m_lProcedure).Code(lPos)
    If eOpcode = ucsOpcCallBuiltin Then
        lCallee = FindRuntimeProcedure(uProgram, uProgram.Procedures(m_lProcedure).Code(lPos + 1))
        If lCallee <> 0 Then
            pvCallRuntime uProgram, lPos, lCallee, m_lDepth - lPops, ePush
            Exit Sub
        End If
    End If
    pvSpill m_lDepth - lPops
    pvExecuteOwn uProgram, lPos, m_lDepth - lPops, ePush
End Sub

'--- a function of the runtime executes the instruction only when the C code here cannot do it. Then all values are still
'--- on the stack
Private Sub pvExecuteElse(uProgram As UcsProgram, ByVal lPos As Long, sCondition As String, Optional ByVal Harmless As Boolean, Optional Finish As String)
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lIdx            As Long
    Dim lMarked         As Long

    GetStackEffect uProgram, m_lProcedure, lPos, lPops, ePush
    If Not Harmless Then
        pvOwnShared 0, m_lDepth - lPops - 1
    End If
    pvAdd "if (" & sCondition & ") {"
    For lIdx = m_lDepth - lPops To m_lDepth - 1
        pvReleaseText lIdx
    Next
    If LenB(Finish) <> 0 Then
        pvAdd Finish
    End If
    pvAdd "} else {"
    lMarked = m_lMarked
    pvExecute uProgram, lPos, Harmless:=True
    pvMergeMark lMarked
    pvAdd "}"
End Sub

'--- the variable that a number gets when the instruction takes some values away
Private Function pvGetResultTemp(ByVal eType As UcsDataTypeEnum, ByVal lPops As Long) As String
    pvGetResultTemp = pvGetTempName(eType, m_lDepth - lPops)
    pvNeedTemp eType, pvGetResultTemp
End Function

'--- how many values the instruction takes, and the type of the slot with its result
Public Sub GetStackEffect(uProgram As UcsProgram, ByVal lProcedure As Long, ByVal lPos As Long, lPops As Long, ePush As UcsDataTypeEnum)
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
        ePush = ucsTypRef
    Case ucsOpcFixedRef
        lPops = uProgram.Types(lOperand).DimCount + 1
        ePush = ucsTypRef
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
    Dim lLow            As Long
    Dim lHigh           As Long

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
        pvAdd "f_ExitProcess(0);"
        m_bReachable = False
    Case ucsOpcCall, ucsOpcCallMethod
        pvGenerateCall uProgram, lPos, lOperand, eOpcode = ucsOpcCallMethod
    Case ucsOpcOnError, ucsOpcOnErrorNext, ucsOpcOnErrorOff, ucsOpcSetLine, ucsOpcResume, ucsOpcResumeNext, ucsOpcResumeAt
        pvGenerateHandling eOpcode, lOperand, lPos
    '--- addresses
    Case ucsOpcPushLocalRef
        pvPush ucsTypRef, "(" & pvGetLocal(lOperand) & ")"
        If Not uProgram.Procedures(m_lProcedure).Locals(lOperand).IsByRef Then
            pvSetArray uProgram, uProgram.Procedures(m_lProcedure).Locals(lOperand).DataType, pvGetLocalData(uProgram, lOperand)
        End If
    Case ucsOpcPushGlobalRef
        pvPush ucsTypRef, "G(" & m_aOffsets(lOperand) & ")"
        pvSetArray uProgram, uProgram.Globals(lOperand).DataType, "((vb_ptr)ga" & lOperand & " + VB_HEAD(" & pvGetDimensions(uProgram, uProgram.Globals(lOperand).DataType) & "))"
        m_aStack(m_lDepth - 1).Table = pvGetTable(lOperand)
    Case ucsOpcPushParamRef
        sName = vbNullString
        If lOperand >= uProgram.Procedures(m_lProcedure).ParamCount Then
            '--- With g_uMem
            sName = pvFindMemoryPlace(uProgram.Procedures(m_lProcedure).Locals(lOperand).DataType)
        End If
        If LenB(sName) <> 0 Then
            pvPush ucsTypRef, sName
        ElseIf m_aInline(lOperand) <> 0 Then
            m_bUsesSlots = True
            pvPush ucsTypRef, "(b + " & m_aInline(lOperand) & ")"
        ElseIf uProgram.Procedures(m_lProcedure).Locals(lOperand).IsByRef And Not m_aInMemory(lOperand) Then
            pvPush ucsTypRef, "l" & lOperand
        Else
            sName = pvPushTemp(ucsTypRef)
            pvAdd sName & " = " & pvGetPointer(lOperand) & ";"
        End If
        If uProgram.Procedures(m_lProcedure).Locals(lOperand).IsByRef Then
            pvSetArray uProgram, uProgram.Procedures(m_lProcedure).Locals(lOperand).DataType, vbNullString
        End If
    Case ucsOpcFieldRef
        uTop = pvPop()
        pvPush ucsTypRef, "(" & uTop.Text & " + " & pvGetFieldOffset(uProgram, lOperand) & ")", HasTemp:=uTop.HasTemp
        pvSetFieldArray uProgram, lOperand
    Case ucsOpcMeFieldRef
        pvPush ucsTypRef, "(" & pvGetLocalValue(0) & " + " & (pvGetFieldOffset(uProgram, lOperand) + m_lObjectHeader) & ")"
        pvSetFieldArray uProgram, lOperand
    Case ucsOpcObjectFieldRef, ucsOpcCheckRef
        pvUseTemp m_lDepth - 1
        uTop = pvPop()
        m_bHasFailures = True
        pvAdd "if (" & uTop.Text & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
        If eOpcode = ucsOpcCheckRef Then
            pvPush ucsTypRef, uTop.Text, HasTemp:=True
        Else
            If m_bIsThreaded And Not uProgram.Procedures(m_lProcedure).IsLibrary Then
                '--- the fields of an object of another thread are not here
                pvAdd "if (!own_is_own(" & uTop.Text & ")) FAIL(" & lPos & ", VB_ERR_INTERFACE)"
            End If
            pvPush ucsTypRef, "(" & uTop.Text & " + " & (pvGetFieldOffset(uProgram, lOperand) + m_lObjectHeader) & ")", HasTemp:=True
            pvSetFieldArray uProgram, lOperand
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
        sName = pvPushTemp(ucsTypRef)
        pvAdd sName & " = vb_target(" & pvGetLocal(lOperand) & ");"
    Case ucsOpcValueVar
        pvExecuteElse uProgram, lPos, "VB_VALUE(VT(" & pvGetPlace(m_lDepth - 1) & "))"
    Case ucsOpcCallLate, ucsOpcLateIndex
        pvGenerateLateCall uProgram, lOperand, lPos
    Case ucsOpcNextEvent
        pvGenerateEvent uProgram, lPos
    Case ucsOpcCallNative
        pvGenerateNativeCall uProgram, lOperand, lPos
    Case ucsOpcEachNext
        sName = pvGetResultTemp(ucsTypBool, 0)
        pvExecuteElse uProgram, lPos, "vb_next(" & pvGetLocal(lOperand) & ", &" & sName & ")"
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
    Case ucsOpcCallVirtual
        pvGenerateVirtual uProgram, lPos, lOperand
    Case ucsOpcPushSng, ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate
        pvPush eOpcode And LNG_OPCODE_TYPE, pvGetConstant(uProgram.Procedures(m_lProcedure).Constants(lOperand))
    Case ucsOpcPushWide
        GetWideParts uProgram.Procedures(m_lProcedure).Constants(lOperand), lLow, lHigh
        pvPush ucsTypPtr, "((vb_i8)0x" & Hex$(lHigh) & Right$("0000000" & Hex$(lLow), 8) & "ULL)"
    Case ucsOpcCompareTyped
        If (lOperand And LNG_COMPARE_TEXT) <> 0 Then
            pvExecute uProgram, lPos
        Else
            pvCompareVariants uProgram, (ucsOpcEqLong And LNG_OPCODE_FAMILY) + (lOperand And LNG_COMPARE_OPERATOR) * LNG_OPCODE_TYPES, lPos, lPos + 2
        End If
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

'--- the whole numbers of a Select Case. The comparisons after the first one are then without code, up to one that is reached
'--- in another way, as in a row of If statements with the same variable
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
    Dim bReached        As Boolean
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
        If lNext <> lPos And m_aReferences(lNext) > 0 Then
            bReached = bReached Or m_aReferences(lNext) > 1 Or Not m_aIsAfterJump(lNext)
            If Not bReached Then
                cPlaces.Add lNext
            End If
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

'--- a member of a Collection is called directly. When it fails nothing has changed, and the runtime finds the same error
Private Sub pvGenerateLateCall(uProgram As UcsProgram, ByVal lOperand As Long, ByVal lPos As Long)
    Dim eMember         As UcsCollectionEnum
    Dim lCount          As Long

    eMember = GetCollectionMember(CStr(uProgram.Procedures(m_lProcedure).Constants(lOperand)), lCount)
    If eMember = ucsColNone Then
        pvExecute uProgram, lPos
    Else
        pvExecuteElse uProgram, lPos, "vb_collection(" & pvGetPlace(m_lDepth - 1 - lCount) & ", " & Choose(eMember, 7, 8, 9, 10) & ", " & lCount & ")"
    End If
End Sub

'--- an event is a procedure whose variables are in slots, so the handlers can get its parameters
Private Sub pvGenerateEvent(uProgram As UcsProgram, ByVal lPos As Long)
    m_bUsesSlots = True
    pvNoteCall
    m_bHasFailures = True
    pvAdd "CHECK(" & lPos & ", x_next_event(b, " & m_lProcedure & ", " & IIf(uProgram.Procedures(m_lProcedure).ParamCount > 0, "a" & m_lProcedure, "0") & ", " & uProgram.Procedures(m_lProcedure).ParamCount & "))"
End Sub

'--- True for a Declare whose arguments C can pass, see mdNative for the text
Private Function pvIsDirectCall(sText As String) As Boolean
    Dim aParts()        As String

    aParts = Split(sText, "|")
    If Not aParts(1) Like "*[VPE1-8]*" And Not aParts(0) Like "*[MH]*" Then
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
    Case "C", "N", "1" To "8"
        pvGetNativeType = "vb_i8"
    Case "-"
        pvGetNativeType = "void"
    Case "T", "U", "J", "V", "E"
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

'--- the code of a Declare. The library uses functions of Windows and of its own header without any checks
Private Sub pvGenerateNativeCall(uProgram As UcsProgram, ByVal lOperand As Long, ByVal lPos As Long)
    Dim aParts()        As String
    Dim lIdx            As Long
    Dim sKind           As String
    Dim sTypes          As String
    Dim sArguments      As String
    Dim sResult         As String
    Dim lResult         As Long

    aParts = Split(uProgram.Procedures(m_lProcedure).Constants(lOperand), "|")
    If Not uProgram.Procedures(m_lProcedure).IsLibrary Or Not pvIsDirectCall(Join(aParts, "|")) Then
        pvGenerateOutsideCall uProgram, aParts, lPos
        Exit Sub
    End If
    For lIdx = 0 To Len(aParts(1)) - 2
        sKind = Mid$(aParts(1), lIdx + 1, 1)
        sTypes = sTypes & ", " & pvGetNativeType(sKind)
        If sKind = "T" Then
            sArguments = sArguments & ", P(" & pvGetArgument(uProgram, lIdx) & ")"
        Else
            sArguments = sArguments & ", " & pvGetArgument(uProgram, lIdx)
        End If
    Next
    If LenB(sTypes) = 0 Then
        sTypes = ", void"
    End If
    lResult = uProgram.Procedures(m_lProcedure).ResultSlot
    sKind = Right$(aParts(1), 1)
    If lResult >= 0 Then
        sResult = pvGetArgument(uProgram, lResult) & " = "
    End If
    If aParts(3) = STR_OWN_LIBRARY Then
        pvAdd sResult & aParts(2) & "(" & Mid$(sArguments, 3) & ");"
        Exit Sub
    End If
    m_cTemps.Add "static " & pvGetNativeType(sKind, IsResult:=True) & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *f)(" & Mid$(sTypes, 3) & ")"
    m_bHasFailures = True
    If LenB(pvGetReplacement(aParts)) <> 0 Then
        pvAdd "*(void **)&f = (void *)" & pvGetReplacement(aParts) & ";"
    Else
        pvAdd "if (f == 0) CHECK(" & lPos & ", own_find((vb_ptr *)&f, """ & aParts(3) & """, """ & aParts(2) & """))"
    End If
    pvAdd sResult & "f(" & Mid$(sArguments, 3) & ");"
    pvAdd "vb_dll_error = f_GetLastError();"
End Sub

'--- the value of a parameter or of the variable for the result
Private Function pvGetArgument(uProgram As UcsProgram, ByVal lSlot As Long) As String
    Dim eType           As UcsDataTypeEnum

    eType = pvGetSlotType(uProgram, m_lProcedure, lSlot)
    If eType = ucsTypVar Then
        pvGetArgument = pvGetLocal(lSlot)
    ElseIf pvIsNumber(eType) And m_aInMemory(lSlot) Then
        pvGetArgument = pvGetSlotAccess(eType) & "(" & pvGetLocal(lSlot) & ")"
    Else
        pvGetArgument = pvGetLocalValue(lSlot)
    End If
End Function

'--- a function of a DLL or an object file, or a method of an interface, from a program without a VM. All arguments are in the
'--- order of the parameters, see mdNative for the letters
Private Sub pvGenerateOutsideCall(uProgram As UcsProgram, aParts() As String, ByVal lPos As Long)
    Dim bAnsi           As Boolean
    Dim bStatus         As Boolean
    Dim bResult         As Boolean
    Dim sResultKind     As String
    Dim lResult         As Long
    Dim lFirst          As Long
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
    Dim bLibrary        As Boolean

    bAnsi = (InStr(aParts(0), "A") <> 0)
    bStatus = (InStr(aParts(0), "H") <> 0)
    bResult = (aParts(0) Like "*[FR]*")
    sResultKind = Right$(aParts(1), 1)
    lResult = uProgram.Procedures(m_lProcedure).ResultSlot
    If lResult >= 0 Then
        sResult = pvGetLocal(lResult)
    End If
    lFirst = -1
    If InStr(aParts(0), "F") <> 0 Then
        lFirst = Abs(InStr(aParts(0), "M") <> 0)
    End If
    m_bHasFailures = True
    pvNoteCall
    Set cBefore = New Collection
    Set cAfter = New Collection
    For lIdx = 0 To Len(aParts(1)) - 2
        If lIdx = lFirst Then
            sTypes = sTypes & ", vb_ptr"
            sArguments = sArguments & ", P(" & sResult & ")"
        End If
        sKind = Mid$(aParts(1), lIdx + 1, 1)
        sValue = pvGetArgument(uProgram, lIdx)
        Select Case sKind
        Case "V"
            sTypes = sTypes & ", vb_variant"
            sArguments = sArguments & ", *(vb_variant *)(" & sValue & ")"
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
            cBefore.Add "p" & pvFindOwnProcedure(uProgram, STR_TO_ANSI) & "(" & sValue & ", " & eType & ", (vb_ptr)&z" & lIdx & ");"
            bLibrary = True
            sArguments = sArguments & ", z" & lIdx
            cAfter.Add "p" & pvFindOwnProcedure(uProgram, STR_FROM_ANSI) & "((vb_ptr)&z" & lIdx & ", " & eType & ", " & sValue & ");"
            cAfter.Add "RELEASE_TEXT((vb_ptr)&z" & lIdx & ")"
        Case Else
            '--- programs declare addresses as Long, so the upper half has to be known, as in VBA
            sTypes = sTypes & ", " & IIf(g_bX64 And pvGetNativeType(sKind) = "vb_i4", "vb_ptr", pvGetNativeType(sKind))
            sArguments = sArguments & ", " & sValue
        End Select
    Next
    If lResult >= 0 Then
        If bResult And (lFirst < 0 Or lFirst = lIdx) Then
            '--- the last argument, or the only one beside the object
            sTypes = sTypes & ", vb_ptr"
            sArguments = sArguments & ", " & IIf(sResultKind = "E", "P(" & sResult & ")", sResult)
        End If
    End If
    If LenB(sTypes) = 0 Then
        sTypes = ", void"
    End If
    If bStatus Then
        sKind = "vb_i4"
    ElseIf bResult Then
        sKind = "void"
    ElseIf sResultKind = "V" Then
        sKind = "vb_variant"
    Else
        sKind = pvGetNativeType(sResultKind, IsResult:=True)
    End If
    sPointer = sKind & " (" & IIf(InStr(aParts(0), "C") <> 0, "VB_CDECL", "VB_CALL") & " *"
    If InStr(aParts(0), "M") <> 0 Then
        sValue = pvGetLocalValue(0)
        pvAdd "if (" & sValue & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
        sFunction = "((" & sPointer & ")(" & Mid$(sTypes, 3) & "))P(P(" & sValue & ") + " & aParts(3) & "))"
    ElseIf aParts(3) = STR_LINKED_LIBRARY Then
        m_cTexts.Add "extern vb_ptr vb_links[];"
        sFunction = "((" & sPointer & ")(" & Mid$(sTypes, 3) & "))vb_links[" & aParts(2) & "])"
    Else
        m_cTemps.Add "static " & sPointer & "f)(" & Mid$(sTypes, 3) & ")"
        m_cTexts.Add "static vb_ptr k" & m_lProcedure & "[2];"
        sValue = "k" & m_lProcedure & "[0] = " & pvGetNameText(aParts(3)) & "; k" & m_lProcedure & "[1] = " & pvGetNameText(aParts(2)) & ";"
        pvMarkPosition uProgram, lPos, IsLibrary:=True
        bLibrary = False
        If LenB(pvGetReplacement(aParts)) <> 0 Then
            pvAdd "*(void **)&f = (void *)" & pvGetReplacement(aParts) & ";"
        Else
            pvAdd "if (f == 0) { " & sValue & " p" & pvFindOwnProcedure(uProgram, STR_FIND_FUNCTION) & "((vb_ptr)&k" & m_lProcedure & "[0], (vb_ptr)&k" & m_lProcedure & "[1], " & CLng(bAnsi) & ", (vb_ptr)&f); }"
        End If
        sFunction = "f"
    End If
    If bLibrary Then
        pvMarkPosition uProgram, lPos, IsLibrary:=True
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
        bChecked = (sFunction = "f" And (bStatus Or Not bResult) And GetPointerSize() = 4 And InStr(aParts(1), "V") = 0 And Not sResultKind Like "#" And Len(aParts(1)) <= LNG_MAX_CHECKED)
        If bChecked Then
            pvAdd "if (!g) {"
            pvAddFirstCall uProgram, aParts, sTypes, sArguments, lPos
            pvAdd "} else {"
        End If
        sFunction = sFunction & "(" & Mid$(sArguments, 3) & ")"
        If bStatus Then
            m_cTemps.Add "vb_i4 y"
            pvAdd "y = " & sFunction & ";"
        ElseIf lResult < 0 Or bResult Then
            pvAdd sFunction & ";"
        ElseIf sResultKind = "V" Then
            pvAdd "RELEASE_VAR(" & sResult & ") *(vb_variant *)(" & sResult & ") = " & sFunction & ";"
        ElseIf sResultKind Like "#" Then
            pvAdd "{ vb_i8 w = " & sFunction & "; COPY_BYTES(P(" & sResult & "), &w, " & sResultKind & "); }"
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
        sValue = "0, 0"
        If InStr(aParts(0), "M") <> 0 Then
            '--- a function of a module has no object that knows more about the error
            eType = uProgram.Procedures(m_lProcedure).Locals(0).DataType
            sValue = pvGetLocalValue(0) & ", " & IIf(eType >= LNG_TYPE_FIRST, "CLASS(" & eType & ")->interface_id", "0")
        End If
        pvAdd "CHECK(" & lPos & ", own_take_status(" & sValue & ", " & pvGetNameText(aParts(2)) & ", y))"
    End If
End Sub

'--- a program with threads creates its own classes with the functions that know only registered ones
Private Function pvGetReplacement(aParts() As String) As String
    If m_bIsThreaded Then
        If IsNativeFunction(Join(aParts, "|"), "ole32", "CLSIDFromProgID") Then
            pvGetReplacement = "own_class_from_name"
        ElseIf IsNativeFunction(Join(aParts, "|"), "ole32", "CoCreateInstance") Then
            pvGetReplacement = "own_create_by_id"
        End If
    End If
End Function

'--- the text of a call is described in mdNative.AddNativeCall
Public Function IsNativeFunction(sCall As String, sLibrary As String, sName As String) As Boolean
    Dim aParts()        As String

    aParts = Split(sCall, "|")
    If aParts(2) = sName Then
        IsNativeFunction = (LCase$(aParts(3)) = sLibrary Or LCase$(aParts(3)) = sLibrary & ".dll")
    End If
End Function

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
    pvAdd "CHECK(" & lPos & ", own_call_first((vb_ptr)f, " & Abs(InStr(aParts(0), "C") <> 0) & ", """ & Left$(aParts(1), Len(aParts(1)) - 1) & "L"", " & lCount & ", " & IIf(InStr(aParts(0), "H") <> 0, 3, pvGetResultCode(sKind)) & ", w))"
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
    Case "N"
        pvGetResultCode = 20
    Case "L", "O", "I", "B"
        pvGetResultCode = 3
    Case Else
        pvGetResultCode = IIf(GetPointerSize() = 8, 20, 3)
    End Select
End Function

'--- the value on top is the address of a variable with this type
Private Sub pvSetArray(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum, sData As String)
    If GetTypeKind(uProgram.Types, eType) = ucsKndArray Then
        With m_aStack(m_lDepth - 1)
            .ArrayType = eType
            If uProgram.Types(eType).DimCount > 0 Then
                .ArrayData = sData
            End If
        End With
    End If
End Sub

Private Sub pvSetFieldArray(uProgram As UcsProgram, ByVal lField As Long)
    pvSetArray uProgram, uProgram.Types(lField \ LNG_TYPE_FACTOR).Fields(lField Mod LNG_TYPE_FACTOR).DataType, vbNullString
End Sub

Private Function pvGetDimensions(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As Long
    If GetTypeKind(uProgram.Types, eType) = ucsKndArray Then
        pvGetDimensions = uProgram.Types(eType).DimCount
    End If
End Function

'--- the elements of a local array with fixed bounds, in the frame or in memory of their own
Private Function pvGetLocalData(uProgram As UcsProgram, ByVal lSlot As Long) As String
    Dim lDims           As Long

    lDims = pvGetDimensions(uProgram, uProgram.Procedures(m_lProcedure).Locals(lSlot).DataType)
    If m_aInline(lSlot) <> 0 Then
        pvGetLocalData = "(b + " & m_aInline(lSlot) & " + VB_HEAD(" & lDims & "))"
    ElseIf lDims > 0 And Not m_bHasHandler Then
        pvGetLocalData = "ad" & lSlot
    End If
End Function

'--- the address of an array element
Private Sub pvGenerateElement(uProgram As UcsProgram, ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long)
    Dim lDims           As Long
    Dim lFirst          As Long
    Dim lIdx            As Long
    Dim lCount          As Long
    Dim sBase           As String
    Dim sName           As String
    Dim eArray          As UcsDataTypeEnum
    Dim sSize           As String
    Dim lTable          As Long

    m_bHasFailures = True
    If eOpcode = ucsOpcFixedRef Then
        lDims = uProgram.Types(lOperand).DimCount
    Else
        lDims = lOperand
    End If
    lFirst = m_lDepth - lDims
    sBase = m_aStack(lFirst - 1).Text
    eArray = m_aStack(lFirst - 1).ArrayType
    lTable = m_aStack(lFirst - 1).Table
    sSize = "A_SIZE(v)"
    If eOpcode = ucsOpcElementRef And eArray <> 0 Then
        If uProgram.Types(eArray).DimCount = lDims Then
            '--- the bounds are known
            eOpcode = ucsOpcFixedRef
            lOperand = eArray
            sBase = m_aStack(lFirst - 1).ArrayData
            If LenB(sBase) = 0 Then
                sBase = "A_DATA(P(" & m_aStack(lFirst - 1).Text & "))"
            End If
        Else
            sSize = GetTypeSize(uProgram.Types, uProgram.Types(eArray).ElementType)
        End If
    End If
    m_lDepth = lFirst - 1
    sName = pvPushTemp(ucsTypRef)
    m_aStack(m_lDepth - 1).Table = lTable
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
        pvAdd sName & " = A_DATA(v) + (vb_ptr)((vb_uptr)n * " & sSize & "); }"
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
        pvAdd "{ vb_ptr w = P(" & pvGetPlace(lLeft) & "); CHECK(" & lPos & ", vb_concat(" & pvGetPlace(lLeft) & ", " & pvGetText(lLeft) & ", " & pvGetText(lLeft + 1) & ")) if (w != 0) f_SysFreeString(w); }"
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
    If m_aStack(lValue).Owner = ucsOwnBorrowed Then
        If InStr(m_aStack(lValue).Text, "(vb_ptr)t") <> 1 Then
            '--- the text can be a part of the variable that grows
            pvOwnText lValue
        End If
    End If
    pvAdd "CHECK(" & lPos & ", vb_append(" & m_aStack(lValue + 1).Text & ", " & pvGetText(lValue) & "))"
    pvReleaseText lValue
    m_lDepth = lValue
End Sub

'--- functions that the C code can do. The conditions leave rare cases and most errors to the runtime
Private Function pvGenerateBuiltin(uProgram As UcsProgram, ByVal eBuiltin As UcsBuiltinEnum, ByVal lPos As Long) As Boolean
    Dim lPops           As Long
    Dim ePush           As UcsDataTypeEnum
    Dim lFirst          As Long
    Dim sLine           As String
    Dim sName           As String
    Dim lMarked         As Long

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
        sName = pvGetTempName(ucsTypRef, lFirst)
        pvNeedTemp ucsTypRef, sName
        pvNeedShort lFirst
        m_bHasFailures = True
        sLine = Choose(1 - (eBuiltin = ucsBltRight) - 2 * (eBuiltin = ucsBltMid), "LEFT", "RIGHT", "MID") & "_TEXT(" & sName & ", x" & lFirst & ", " & pvGetPlace(lFirst) & ", " & pvGetText(lFirst) & ", " & m_aStack(lFirst + 1).Text
        If eBuiltin = ucsBltMid Then
            sLine = sLine & ", " & m_aStack(lFirst + 2).Text
        End If
        sLine = sLine & ", " & lPos & ")"
        If m_aStack(lFirst).Owner <> ucsOwnBorrowed Then
            sLine = "{ vb_ptr w = P(" & pvGetPlace(lFirst) & "); " & sLine & " if (w != 0) f_SysFreeString(w); }"
        End If
        pvAdd sLine
        m_lDepth = lFirst
        pvPushText sName, ucsOwnMaybe, HasTemp:=True
    Case ucsBltChrW
        sName = pvGetTempName(ucsTypRef, lFirst)
        pvNeedTemp ucsTypRef, sName
        pvNeedShort lFirst
        m_bHasFailures = True
        pvAdd "{ vb_i4 v = " & m_aStack(lFirst).Text & "; if (v < -32768 || v > 65535) FAIL(" & lPos & ", VB_ERR_CALL) CHARACTER(" & sName & ", x" & lFirst & ", v) }"
        m_lDepth = lFirst
        pvPushText sName, ucsOwnBorrowed, HasTemp:=True
    Case ucsBltChr
        sName = pvGetTempName(ucsTypRef, lFirst)
        pvNeedTemp ucsTypRef, sName
        pvNeedShort lFirst
        lMarked = m_lMarked
        pvAdd "if ((vb_u4)" & m_aStack(lFirst).Text & " < 128) { P(" & pvGetPlace(lFirst) & ") = 0; CHARACTER(" & sName & ", x" & lFirst & ", " & m_aStack(lFirst).Text & ") } else {"
        pvExecute uProgram, lPos, Harmless:=True
        pvMergeMark lMarked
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
        If pvFindBound(uProgram, lFirst, eBuiltin = ucsBltUBound, sLine) Then
            m_lDepth = lFirst
            pvPush ucsTypLong, sLine
            Exit Function
        End If
        sName = pvGetResultTemp(ucsTypLong, lPops)
        m_bHasFailures = True
        pvAdd "{ vb_ptr v = P(" & m_aStack(lFirst).Text & "); vb_i4 n = " & m_aStack(lFirst + 1).Text & "; if (v == 0 || n < 1 || n > VT(v)) FAIL(" & lPos & ", VB_ERR_SUBSCRIPT) n = VT(v) - n; " & sName & " = A_FIRST(v, n)" & IIf(eBuiltin = ucsBltUBound, " + A_COUNT(v, n) - 1", vbNullString) & "; }"
        m_lDepth = lFirst
        pvPushTemp ucsTypLong
    Case Else
        pvGenerateBuiltin = False
    End Select
End Function

'--- a bound of an array that never changes
Private Function pvFindBound(uProgram As UcsProgram, ByVal lIndex As Long, ByVal bUpper As Boolean, sText As String) As Boolean
    Dim eArray          As UcsDataTypeEnum
    Dim sDimension      As String

    eArray = m_aStack(lIndex).ArrayType
    sDimension = m_aStack(lIndex + 1).Text
    If eArray <> 0 And Len(sDimension) = 1 Then
        If sDimension Like "[1-9]" And uProgram.Types(eArray).DimCount >= Val(sDimension) Then
            sText = pvGetLong(uProgram.Types(eArray).Bounds(2 * (Val(sDimension) - 1) - bUpper))
            pvFindBound = True
        End If
    End If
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

'--- instructions for a String, an object or a Variant. False if the runtime has to do it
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
        If eType = ucsTypObj And Not m_aIsShared(lOperand) Then
            pvPushTemp ucsTypObj
            m_aStack(m_lDepth - 1).Text = pvGetLocalValue(lOperand)
            m_aStack(m_lDepth - 1).Owner = ucsOwnBorrowed
            pvGenerateOwned = True
        ElseIf eType = ucsTypVar And Not m_aIsShared(lOperand) Then
            pvPushTemp ucsTypVar
            m_aStack(m_lDepth - 1).Text = pvGetLocal(lOperand)
            m_aStack(m_lDepth - 1).Owner = ucsOwnBorrowed
            pvGenerateOwned = True
        Else
            pvGenerateOwned = pvGenerateLoad(uProgram, lPos, eType, IIf(pvIsValue(lOperand, eType), "l" & lOperand, pvGetLocal(lOperand)), IsValue:=pvIsValue(lOperand, eType))
        End If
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
        Case ucsTypVar
            pvAdd "RELEASE_VAR(" & pvGetPlace(m_lDepth) & ")"
        End Select
    End If
End Function

'--- a parameter without a copy is a value and has no address
Private Function pvIsValue(ByVal lSlot As Long, ByVal eType As UcsDataTypeEnum) As Boolean
    pvIsValue = ((eType = ucsTypStr Or eType = ucsTypObj) And Not m_aInMemory(lSlot))
End Function

Private Function pvGenerateLoad(uProgram As UcsProgram, ByVal lPos As Long, ByVal eType As UcsDataTypeEnum, ByVal sAddress As String, Optional ByVal IsIndirect As Boolean, Optional ByVal IsValue As Boolean) As Boolean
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
        pvPushText IIf(IsValue, sAddress, "P(" & sAddress & ")"), ucsOwnBorrowed, HasTemp:=bTemp
    Case ucsTypObj
        m_lDepth = lPlace
        pvPushTemp ucsTypObj
        pvAdd IIf(IsValue, "LOAD_VALUE", "LOAD_OBJECT") & "(" & pvGetPlace(lPlace) & ", " & sAddress & ")"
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
    Case ucsTypVar
        pvExecuteElse uProgram, lPos, "vb_store_var(" & sAddress & ", " & pvGetPlace(lPlace) & ")"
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

'--- mostly the result is needed for a jump only, by the instruction at lTest
Private Sub pvCompareVariants(uProgram As UcsProgram, ByVal eFamily As UcsOpcodeEnum, ByVal lPos As Long, ByVal lTest As Long)
    Dim lLeft           As Long
    Dim sPlaces         As String
    Dim sOperator       As String
    Dim sName           As String

    lLeft = m_lDepth - 2
    sPlaces = pvGetStackValue(lLeft) & ", " & pvGetStackValue(lLeft + 1)
    sOperator = pvGetComparison(eFamily)
    sName = pvGetResultTemp(ucsTypBool, 2)
    If uProgram.Procedures(m_lProcedure).Code(lTest) = ucsOpcTestVar And Not m_aTargets(lTest) Then
        pvOwnTexts lLeft
        pvAdd "if (vb_compare_var(" & sPlaces & ", &" & sName & ")) {"
        pvReleaseArguments lLeft
        pvAdd sName & " = -(" & sName & sOperator & "0);"
        pvAdd "} else {"
        pvExecute uProgram, lPos, Harmless:=True
        pvExecute uProgram, lTest, Harmless:=True
        pvAdd "}"
        m_lNext = lTest + 1
    Else
        pvAdd "if (vb_compare_var(" & sPlaces & ", &" & sName & ")) {"
        pvReleaseArguments lLeft
        pvAdd "VAR_BOOL(" & pvGetPlace(lLeft) & ", -(" & sName & sOperator & "0))"
        pvAdd "} else {"
        pvExecute uProgram, lPos
        pvAdd "}"
    End If
End Sub

Private Function pvCalculateVariants(uProgram As UcsProgram, ByVal eFamily As UcsOpcodeEnum, ByVal lPos As Long) As Boolean
    Dim lLeft           As Long
    Dim sPlaces         As String
    Dim sOperator       As String

    lLeft = m_lDepth - 2
    If eFamily = (ucsOpcNegVar And LNG_OPCODE_FAMILY) Or eFamily = (ucsOpcNotVar And LNG_OPCODE_FAMILY) Then
        Exit Function
    End If
    If LenB(pvGetComparison(eFamily)) <> 0 Then
        pvCompareVariants uProgram, eFamily, lPos, lPos + 1
        pvCalculateVariants = True
        Exit Function
    End If
    sPlaces = pvGetStackValue(lLeft) & ", " & pvGetStackValue(lLeft + 1)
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
    pvExecuteElse uProgram, lPos, "vb_" & sOperator & ", " & pvGetPlace(lLeft) & ", " & sPlaces & ")"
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
        If pvGetSlotAccess(eFrom) = "I4" Then
            pvAdd "PUT_I4(" & sSlot & " + 8, " & m_aStack(lPlace).Text & ")"
        Else
            pvAdd pvGetSlotAccess(eFrom) & "(" & sSlot & " + 8) = " & m_aStack(lPlace).Text & ";"
        End If
        pvAdd "I8(" & sSlot & ") = " & GetVariantKind(eFrom) & ";"
    ElseIf eTo = ucsTypVar And (eSlot = ucsTypStr Or eSlot = ucsTypObj) And Not IsDirectType(uProgram.Types, eFrom) Then
        pvOwnText lPlace
        pvAdd "P(" & sSlot & " + 8) = P(" & sSlot & "); I4(" & sSlot & ") = " & GetVariantKind(eSlot) & ";"
    ElseIf eTo = ucsTypStr And (eFrom = ucsTypLong Or eFrom = ucsTypInt Or eFrom = ucsTypByte) Then
        sName = pvGetTempName(ucsTypRef, lPlace)
        pvNeedTemp ucsTypRef, sName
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
    If m_aInline(lSlot) <> 0 Then
        m_bUsesSlots = True
        sSlot = "b + " & m_aInline(lSlot)
        If bStore Then
            m_lDepth = m_lDepth - 1
            pvAdd "own_move_record(" & eType & ", " & sSlot & ", P(" & pvGetPlace(m_lDepth) & "));"
        Else
            pvAdd "own_clear(" & eType & ", " & sSlot & ");"
        End If
        Exit Sub
    ElseIf Not HasOwnedValue(eType) Then
        Exit Sub
    End If
    sSlot = pvGetLocal(lSlot)
    pvOwnShared 0, m_lDepth - 1
    pvAdd pvGetRelease(uProgram, eType, sSlot)
    If bStore Then
        m_lDepth = m_lDepth - 1
        pvAdd "P(" & sSlot & ") = P(" & pvGetPlace(m_lDepth) & ");"
    Else
        pvAdd "CLEAR(" & sSlot & ")"
    End If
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

'--- instructions that have a member for each type. False if the runtime has to do it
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
            pvChangeTable pvGetTable(lOperand)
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
            pvChangeTable uTop.Table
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
        m_bUsesSlots = True
        pvGetPointer = "P(b + " & lSlot * m_lSlotSize & ")"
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
        ElseIf eType = ucsTypPtr Then
            pvAdd "SUB_PTR(" & sName & ", 0, " & uRight.Text & ", " & lPos & ")"
        ElseIf eType = ucsTypCur Then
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
        sMacro = Split("ADD_PTR SUB_PTR MUL_PTR - IDIV_PTR MOD_PTR")(lIdx) & "(%1, %2, %3, %4)"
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
        sMacro = Split("ADD_I8(%1, %2, %3, %4)|SUB_I8(%1, %2, %3, %4)|MUL_I8(%1, %2, %3, %4)", "|")(lIdx)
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
            sText = IIf(eFrom = ucsTypPtr, uTop.Text, "((vb_i8)" & uTop.Text & ")")
        ElseIf eFrom = ucsTypSng Or eFrom = ucsTypDbl Or eFrom = ucsTypDate Then
            sMacro = "ROUND_I8(%1, %2, %4)"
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
        If eFrom = ucsTypPtr Then
            sText = "((vb_r4)vb_wide_r8(" & uTop.Text & "))"
        ElseIf bWhole Then
            sText = "((vb_r4)" & uTop.Text & ")"
        ElseIf eFrom = ucsTypSng Then
            sText = uTop.Text
        ElseIf eFrom <> ucsTypCur Then
            sMacro = "NARROW_R4(%1, %2, %4)"
        End If
    Case ucsTypDbl
        If eFrom = ucsTypPtr Then
            sText = "vb_wide_r8(" & uTop.Text & ")"
        ElseIf bWhole Or eFrom = ucsTypSng Then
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
    Dim sFunction       As String

    lFirst = m_lDepth - uProgram.Procedures(lCallee).ParamCount
    pvOwnShared 0, m_lDepth - 1
    If bMethod Then
        m_bHasFailures = True
        pvAdd "if (" & pvGetStackValue(lFirst) & " == 0) FAIL(" & lPos & ", VB_ERR_NOTHING)"
    End If
    If Not m_aInfo(lCallee).HasCode Then
        pvAddMissing uProgram.Procedures(lCallee).Name
    End If
    sFunction = IIf(m_aInfo(lCallee).CanChange, "o", "p") & lCallee
    If bMethod And m_aInfo(lCallee).Foreign <> 0 Then
        '--- the object can be one that machine code has made
        sFunction = "(own_is_own(" & pvGetStackValue(lFirst) & ") ? p" & lCallee & " : p" & m_aInfo(lCallee).Foreign & ")"
    End If
    pvAddCall uProgram, lPos, sFunction, lCallee, lFirst
End Sub

'--- the class of the object chooses the procedure
Private Sub pvGenerateVirtual(uProgram As UcsProgram, ByVal lPos As Long, ByVal lCallee As Long)
    Dim lFirst          As Long

    lFirst = m_lDepth - uProgram.Procedures(lCallee).ParamCount
    pvOwnShared 0, m_lDepth - 1
    m_bHasFailures = True
    pvAdd "{ vb_ptr f;"
    If m_aInfo(lCallee).Foreign <> 0 Then
        pvAdd "f = (vb_ptr)p" & m_aInfo(lCallee).Foreign & ";"
        pvAdd "if (P(" & pvGetPlace(lFirst) & ") == 0 || own_is_own(P(" & pvGetPlace(lFirst) & ")))"
    End If
    pvAdd "CHECK(" & lPos & ", own_find_code(P(" & pvGetPlace(lFirst) & "), " & lCallee & ", &f))"
    pvAddCall uProgram, lPos, "((" & pvGetSignature(uProgram, lCallee, "(*)") & ")f)", lCallee, lFirst
    pvAdd "}"
End Sub

'--- the values of the expression from First on are the arguments
Private Sub pvAddCall(uProgram As UcsProgram, ByVal lPos As Long, sFunction As String, ByVal lCallee As Long, ByVal lFirst As Long)
    Dim lIdx            As Long
    Dim sArguments      As String

    For lIdx = lFirst To m_lDepth - 1
        sArguments = sArguments & ", " & pvGetStackValue(lIdx)
    Next
    pvAddCallText uProgram, lPos, sFunction, sArguments, lFirst, pvGetResultType(uProgram, lCallee), uProgram.Procedures(lCallee).IsLibrary
End Sub

'--- a value as C code has it, for a Variant its address
Private Function pvGetStackValue(ByVal lIndex As Long) As String
    Select Case m_aStack(lIndex).DataType
    Case ucsTypVar
        pvGetStackValue = IIf(m_aStack(lIndex).Owner = ucsOwnBorrowed, m_aStack(lIndex).Text, pvGetPlace(lIndex))
    Case ucsTypStr
        pvGetStackValue = pvGetText(lIndex)
    Case ucsTypObj
        pvGetStackValue = IIf(m_aStack(lIndex).Owner = ucsOwnBorrowed, m_aStack(lIndex).Text, "P(" & pvGetPlace(lIndex) & ")")
    Case Else
        If pvIsNumber(m_aStack(lIndex).DataType) Then
            pvGetStackValue = m_aStack(lIndex).Text
        Else
            pvGetStackValue = "P(" & pvGetPlace(lIndex) & ")"
        End If
    End Select
End Function

'--- the arguments are released after the call. The result can need the place of the first one, so it has to wait
Private Sub pvAddCallText(uProgram As UcsProgram, ByVal lPos As Long, sFunction As String, ByVal sArguments As String, ByVal lFirst As Long, ByVal eResult As UcsDataTypeEnum, ByVal bLibrary As Boolean)
    Dim bOwned          As Boolean
    Dim lIdx            As Long
    Dim sName           As String
    Dim sPlace          As String

    pvMarkPosition uProgram, lPos, IsLibrary:=bLibrary
    For lIdx = lFirst To m_lDepth - 1
        If m_aStack(lIdx).DataType = ucsTypStr Or m_aStack(lIdx).DataType = ucsTypObj Or m_aStack(lIdx).DataType = ucsTypVar Then
            bOwned = bOwned Or m_aStack(lIdx).Owner <> ucsOwnBorrowed
        Else
            bOwned = bOwned Or Not pvIsNumber(m_aStack(lIdx).DataType)
        End If
    Next
    sArguments = Mid$(sArguments, 3)
    If eResult = ucsTypNone Then
        pvAdd sFunction & "(" & sArguments & ");"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
    ElseIf pvIsNumber(eResult) Then
        sName = pvGetTempName(eResult, lFirst)
        pvNeedTemp eResult, sName
        pvAdd sName & " = " & sFunction & "(" & sArguments & ");"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
        pvPushTemp eResult
    ElseIf eResult = ucsTypVar Then
        sPlace = pvGetPlace(IIf(bOwned, m_lDepth, lFirst))
        pvAdd sFunction & "(" & sArguments & IIf(LenB(sArguments) <> 0, ", ", vbNullString) & sPlace & ");"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
        pvPushTemp ucsTypVar
        If bOwned Then
            pvAdd "MOVE(" & pvGetPlace(lFirst) & ", " & sPlace & ")"
        End If
    ElseIf bOwned Then
        pvAdd "{ vb_ptr z = " & sFunction & "(" & sArguments & ");"
        pvReleaseArguments lFirst
        m_lDepth = lFirst
        pvPushTemp eResult
        pvAdd "P(" & pvGetPlace(lFirst) & ") = z; }"
    Else
        pvAdd "P(" & pvGetPlace(lFirst) & ") = " & sFunction & "(" & sArguments & ");"
        m_lDepth = lFirst
        pvPushTemp eResult
    End If
End Sub

'--- On Error and Resume, see vb_handler in runtime.h
Private Sub pvGenerateHandling(ByVal eOpcode As UcsOpcodeEnum, ByVal lOperand As Long, ByVal lPos As Long)
    Select Case eOpcode
    Case ucsOpcSetLine
        If m_bHasHandler Then
            pvAdd "frame.f.line = " & lOperand & ";"
        End If
    Case ucsOpcOnError, ucsOpcOnErrorNext, ucsOpcOnErrorOff
        If m_bHasHandler Then
            pvAdd "frame.f.target = " & IIf(eOpcode = ucsOpcOnError, CStr(lOperand), IIf(eOpcode = ucsOpcOnErrorNext, "VB_NEXT", "0")) & ";"
        End If
        pvAdd "own_clear_error();"
    Case Else
        m_bHasFailures = True
        pvAdd "if (!frame.f.handled) FAIL(" & lPos & ", VB_ERR_RESUME)"
        pvAdd "frame.f.handled = 0;"
        pvAdd "own_clear_error();"
        If eOpcode = ucsOpcResumeAt Then
            pvJumpTo lOperand, vbNullString
        Else
            pvAdd "p = " & IIf(eOpcode = ucsOpcResume, "frame.f.at", "own_next(xl" & m_lProcedure & ", frame.f.at)") & ";"
            pvAdd "goto again;"
        End If
        m_bReachable = False
    End Select
End Sub

'--- the parts around the instructions

Private Sub pvGenerateStart(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim vElem           As Variant
    Dim cValues         As Collection
    Dim lFirst          As Long

    If m_lConstants > 0 Then
        Set cValues = New Collection
        For lIdx = 0 To m_lConstants - 1
            cValues.Add pvGetLong(m_aConstants(lIdx))
        Next
        cLines.Add "    static VB_ALIGN const vb_i4 k[] = { " & ConcatCollection(cValues, ", ") & " };"
    End If
    With uProgram.Procedures(lProcedure)
        If m_bUsesSlots Then
            cLines.Add "    struct { " & IIf(m_bHasHandler, "vb_handler f; ", IIf(m_bHasFrame, "vb_frame f; ", vbNullString)) & "vb_ptr s[" & m_lInline \ GetPointerSize() & "]; } frame;"
        End If
        For lIdx = .ParamCount To .LocalCount - 1
            If Not m_aInMemory(lIdx) Then
                cLines.Add "    " & pvGetTypeText(pvGetSlotType(uProgram, lProcedure, lIdx)) & " l" & lIdx & " = 0;"
            End If
        Next
        For lIdx = .ParamCount To .LocalCount - 1
            If m_aInline(lIdx) = 0 And pvGetDimensions(uProgram, .Locals(lIdx).DataType) > 0 And Not .Locals(lIdx).IsByRef And Not m_bHasHandler Then
                cLines.Add "    vb_ptr ad" & lIdx & ";"
            End If
        Next
        For Each vElem In m_cTemps
            cLines.Add "    " & vElem & ";"
        Next
        cLines.Add "    vb_i4 e = 0, p = 0;"
        If m_bIsThreaded And Not .IsLibrary And .ParamCount > 0 Then
            pvAddFarCall uProgram, lProcedure, cLines
        End If
        If m_bHasCalls Then
            If Not .IsLibrary Then
                lFirst = m_lStart + pvFindDeepest(uProgram.Procedures(lProcedure), lProcedure)
            End If
            If pvIsRareCall(uProgram.Procedures(lProcedure)) Then
                m_cBody.Add "    VB_CHECK_STACK(" & lFirst & ")", After:=m_lCallBlock
            Else
                cLines.Add "    VB_CHECK_STACK(" & lFirst & ")"
            End If
        End If
        For lIdx = 0 To .LocalCount - 1
            If m_aInMemory(lIdx) Then
                eType = pvGetSlotType(uProgram, lProcedure, lIdx)
                If lIdx < .ParamCount Then
                    pvAddParameter eType, "b + " & lIdx * m_lSlotSize, "l" & lIdx, m_aIsCopied(lIdx), cLines
                ElseIf m_aInline(lIdx) <> 0 Then
                    cLines.Add "    own_zero(b + " & m_aInline(lIdx) & pvGetZeroSize(uProgram, .Locals(lIdx).DataType) & ");"
                    If eType = ucsTypArr Then
                        cLines.Add "    P(b + " & lIdx * m_lSlotSize & ") = own_place_array(" & .Locals(lIdx).DataType & ", b + " & m_aInline(lIdx) & ");"
                    Else
                        cLines.Add "    P(b + " & lIdx * m_lSlotSize & ") = b + " & m_aInline(lIdx) & ";"
                    End If
                Else
                    cLines.Add "    CLEAR(b + " & lIdx * m_lSlotSize & ")"
                    If Not .Locals(lIdx).IsByRef Then
                        If pvNeedsMemory(uProgram.Types, .Locals(lIdx).DataType) Then
                            cLines.Add "    P(b + " & lIdx * m_lSlotSize & ") = own_allocate(" & .Locals(lIdx).DataType & ");"
                            If eType = ucsTypArr And Not m_bHasHandler Then
                                cLines.Add "    ad" & lIdx & " = A_DATA(P(b + " & lIdx * m_lSlotSize & "));"
                            End If
                        End If
                    End If
                End If
            End If
        Next
    End With
    If m_bHasFrame Then
        cLines.Add "    VB_ENTER(" & pvGetFrame() & ", xp" & lProcedure & ")"
    End If
    If m_bHasHandler Then
        cLines.Add "    frame.f.target = frame.f.handled = frame.f.at = frame.f.line = 0;"
        cLines.Add "    if (own_enter(frame.f.registers)) goto caught;"
    End If
End Sub

'--- a public method can have an object of another thread, which gets the call through COM
Private Sub pvAddFarCall(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim eClass          As UcsDataTypeEnum
    Dim lMember         As Long
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sArguments      As String
    Dim sCall           As String

    eClass = uProgram.Procedures(lProcedure).Locals(0).DataType
    If Not pvIsClass(uProgram, eClass) Then
        Exit Sub
    End If
    For lIdx = 1 To uProgram.Types(eClass).MethodCount
        If uProgram.Types(eClass).Methods(lIdx).Procedure = lProcedure And uProgram.Types(eClass).Methods(lIdx).IsPublic Then
            lMember = lIdx
        End If
    Next
    If lMember = 0 Then
        Exit Sub
    End If
    For lIdx = 1 To uProgram.Procedures(lProcedure).ParamCount - 1
        eType = pvGetSlotType(uProgram, lProcedure, lIdx)
        If pvIsNumber(eType) And Not uProgram.Procedures(lProcedure).Locals(lIdx).IsByRef Or eType = ucsTypStr Or eType = ucsTypObj Then
            sArguments = sArguments & "(vb_ptr)&l" & lIdx & ", "
        Else
            sArguments = sArguments & "l" & lIdx & ", "
        End If
    Next
    sCall = "own_call_far(l0, " & eClass & ", " & lMember & ", a, "
    eType = pvGetResultType(uProgram, lProcedure)
    If eType = ucsTypNone Then
        sCall = sCall & "0); return;"
    ElseIf eType = ucsTypVar Then
        sCall = sCall & "r); return;"
    Else
        sCall = sCall & "(vb_ptr)w); return " & pvGetValueAccess(eType) & "((vb_ptr)w);"
    End If
    cLines.Add "    if (l0 != 0 && !own_is_own(l0)) { vb_ptr a[] = { " & sArguments & "0 }; VB_ALIGN vb_i4 w[VB_SLOT / 4]; " & sCall & " }"
End Sub

'--- all calls are in one row of instructions, which the procedure does not repeat and can leave out. Only there it needs to
'--- check the stack
Private Function pvIsRareCall(uProcedure As UcsProcedure) As Boolean
    Dim lPos            As Long

    If m_lCallBlock <= 0 Or m_bUsesSlots Or m_bHasFrame Then
        Exit Function
    End If
    Do While lPos < uProcedure.CodeSize
        If GetOpcodeOperand(uProcedure.Code(lPos)) = ucsOpdTarget Then
            If lPos >= m_lCallStart And uProcedure.Code(lPos + 1) <= m_lCallStart Then
                Exit Function
            End If
        End If
        lPos = lPos + 2 + (GetOpcodeOperand(uProcedure.Code(lPos)) = ucsOpdNone)
    Loop
    pvIsRareCall = True
End Function

'--- the call that most likely has used the whole stack: of the procedure itself, or the first one
Private Function pvFindDeepest(uProcedure As UcsProcedure, ByVal lProcedure As Long) As Long
    Dim lPos            As Long

    If uProcedure.StatementCount > 0 Then
        pvFindDeepest = uProcedure.Statements(1).Position
    End If
    Do While lPos < uProcedure.CodeSize
        Select Case uProcedure.Code(lPos)
        Case ucsOpcCall, ucsOpcCallMethod
            If uProcedure.Code(lPos + 1) = lProcedure Then
                pvFindDeepest = lPos
                Exit Do
            End If
        End Select
        lPos = lPos + 2 + (GetOpcodeOperand(uProcedure.Code(lPos)) = ucsOpdNone)
    Loop
End Function

'--- the second argument for a UDT, or for the descriptor of an array and its elements
Private Function pvGetZeroSize(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As String
    Dim lDims           As Long

    lDims = pvGetDimensions(uProgram, eType)
    If lDims > 0 Then
        pvGetZeroSize = " + VB_HEAD(" & lDims & ")"
    End If
    pvGetZeroSize = pvGetZeroSize & ", " & GetTypeSize(uProgram.Types, eType)
End Function

'--- a parameter in a slot. Without a copy the slot only shows where the value of the caller is
Private Sub pvAddParameter(ByVal eType As UcsDataTypeEnum, sSlot As String, sName As String, ByVal bCopied As Boolean, cLines As Collection)
    If pvIsNumber(eType) Then
        cLines.Add "    " & pvGetSlotAccess(eType) & "(" & sSlot & ") = " & sName & ";"
    ElseIf bCopied And eType = ucsTypStr Then
        cLines.Add "    P(" & sSlot & ") = vb_copy(" & sName & ");"
    ElseIf bCopied And eType = ucsTypObj Then
        cLines.Add "    LOAD_VALUE(" & sSlot & ", " & sName & ")"
    ElseIf bCopied And eType = ucsTypVar Then
        cLines.Add "    own_load_var(" & sSlot & ", " & sName & ");"
    Else
        cLines.Add "    P(" & sSlot & ") = " & sName & ";"
    End If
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
    Dim lIdx            As Long
    Dim lResult         As Long
    Dim eResult         As UcsDataTypeEnum

    cLines.Add "done:;"
    If m_bHasFrame Then
        cLines.Add "    vb_frames = " & pvGetFrame() & ".previous;"
    End If
    If m_bHasHandler Then
        cLines.Add "    if (frame.f.handled) own_clear_error();"
    End If
    With uProgram.Procedures(lProcedure)
        lResult = .ResultSlot
        For lIdx = .ParamCount To .LocalCount - 1
            If lIdx <> lResult Then
                pvAddRelease uProgram, .Locals(lIdx), lIdx, cLines
            End If
        Next
        For lIdx = 0 To .ParamCount - 1
            If m_aIsCopied(lIdx) Then
                pvAddRelease uProgram, .Locals(lIdx), lIdx, cLines
            End If
        Next
    End With
    If lResult < 0 Then
        cLines.Add "    return;"
    Else
        eResult = pvGetSlotType(uProgram, lProcedure, lResult)
        If eResult = ucsTypVar Then
            cLines.Add "    MOVE(r, b + " & lResult * m_lSlotSize & ")"
            cLines.Add "    return;"
        ElseIf Not m_aInMemory(lResult) Then
            cLines.Add "    return l" & lResult & ";"
        Else
            cLines.Add "    return " & IIf(pvIsNumber(eResult), pvGetNumberAccess(eResult), "P") & "(b + " & lResult * m_lSlotSize & ");"
        End If
    End If
    If m_bHasFailures Then
        cLines.Add "fail:;"
        If m_bHasFrame Then
            cLines.Add "    " & pvGetFrame() & ".position = p;"
        End If
        cLines.Add "    own_raise(" & IIf(uProgram.Procedures(lProcedure).IsLibrary, "0", m_lStart & " + p") & ", e);"
    End If
    If m_bHasHandler Then
        cLines.Add "caught:;"
        cLines.Add "    frame.f.at = own_handle(xl" & lProcedure & ", (vb_i4)frame.f.f.position, frame.f.error);"
        cLines.Add "    vb_err.line = frame.f.line;"
        If m_bHasKept Then
            cLines.Add "    own_release_kept(xk" & lProcedure & ", frame.f.at, b);"
        End If
        cLines.Add "    if (frame.f.target == VB_NEXT) p = own_next(xl" & lProcedure & ", frame.f.at); else { p = frame.f.target; frame.f.handled = 1; }"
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

Private Sub pvAddRelease(uProgram As UcsProgram, uVariable As UcsVariable, ByVal lSlot As Long, cLines As Collection)
    If uVariable.IsByRef Or Not HasOwnedValue(uVariable.DataType) Then
        Exit Sub
    ElseIf m_aInline(lSlot) = 0 Then
        cLines.Add "    " & pvGetRelease(uProgram, uVariable.DataType, "b + " & lSlot * m_lSlotSize)
    ElseIf IsOwnedType(uProgram.Types, uVariable.DataType) Then
        If GetSlotType(uProgram.Types, uVariable.DataType) = ucsTypArr Then
            cLines.Add "    own_release_array(P(b + " & lSlot * m_lSlotSize & "));"
        Else
            cLines.Add "    own_clear(" & uVariable.DataType & ", b + " & m_aInline(lSlot) & ");"
        End If
    End If
End Sub

'--- functions of the runtime

'--- the arrays of g_uMem start at the address 0, so an index is an address divided by the size of an element
Private Sub pvReadMemory(uProgram As UcsProgram, ByVal bAll As Boolean)
    Dim lIdx            As Long
    Dim sPlace          As String
    Dim lField          As Long

    Set m_cMemory = New Collection
    Set m_cMemoryPlaces = New Collection
    Set m_cMemoryTypes = New Collection
    For lIdx = 0 To uProgram.GlobalCount - 1
        If uProgram.Globals(lIdx).Name = STR_MEMORY And (bAll Or IsLibraryFile(uProgram.Files(uProgram.Globals(lIdx).File))) Then
            sPlace = "G(" & m_aOffsets(lIdx) & ")"
            m_cMemoryPlaces.Add sPlace
            m_cMemoryTypes.Add uProgram.Globals(lIdx).DataType
            With uProgram.Types(uProgram.Globals(lIdx).DataType)
                For lField = 1 To .FieldCount
                    m_cMemory.Add Array("(" & sPlace & " + " & .Fields(lField).Offset & ")", pvGetStride(uProgram, .Fields(lField)))
                Next
            End With
        End If
    Next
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

'--- the variable with this type, empty for another type
Private Function pvFindMemoryPlace(ByVal eType As UcsDataTypeEnum) As String
    Dim lIdx            As Long

    For lIdx = 1 To m_cMemoryTypes.Count
        If m_cMemoryTypes.Item(lIdx) = eType Then
            pvFindMemoryPlace = m_cMemoryPlaces.Item(lIdx)
            Exit For
        End If
    Next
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

'--- a letter for each value, which has to be released when the instruction fails unless it is a number
Private Function pvGetStackState() As String
    Dim lIdx            As Long

    For lIdx = 0 To m_lDepth - 1
        pvGetStackState = pvGetStackState & IIf(m_aStack(lIdx).Owner = ucsOwnBorrowed, "-", Mid$("---------sov-a", m_aStack(lIdx).DataType + 1, 1))
    Next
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
    cLines.Add "static const vb_i4 xl" & lProcedure & "[] = { " & ConcatCollection(cValues, " ") & " -1, -1 };"
End Sub

'--- a function of the C headers executes the instruction, with its arguments from the place of the first one on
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
        sCall = LCase$(Replace(Replace(GetBuiltinName(lOperand), ".", "_"), ":", vbNullString))
        If sCall = STR_CREATE_CLASS Then
            '--- Class_Initialize can fail
            pvMarkPosition uProgram, lPos
        End If
        sCall = "x_" & sCall & "(" & sPlace & ")"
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
    Case ucsOpcCompareTyped
        sCall = "x_compare_typed(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcIsSame
        sCall = "x_is_same(" & sPlace & ")"
    Case ucsOpcLike
        sCall = "x_like(" & sPlace & ")"
    Case ucsOpcEachStart
        sCall = "x_each_start(" & pvGetLocal(lOperand) & ", " & sPlace & ")"
    Case ucsOpcEachNext
        sCall = "x_each_next(" & pvGetLocal(lOperand) & ", " & sPlace & ")"
    Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateRef, ucsOpcLateStore
        sCall = "x_late(" & sPlace & ", " & IIf(eOpcode = ucsOpcLateStore, 2, Abs(eOpcode = ucsOpcLateRef)) & ", &" & pvGetCallName(uProgram.Procedures(m_lProcedure), lOperand) & ")"
    Case ucsOpcNewObject, ucsOpcCastObject, ucsOpcEnsureObject
        sCall = IIf(eOpcode = ucsOpcNewObject, "x_new", IIf(eOpcode = ucsOpcCastObject, "x_cast", "x_ensure"))
        If pvIsCollection(uProgram, lOperand) Then
            sCall = sCall & "_collection(" & sPlace & ")"
        Else
            If eOpcode <> ucsOpcCastObject Then
                pvMarkPosition uProgram, lPos
            End If
            sCall = sCall & "(" & sPlace & ", " & lOperand & ")"
        End If
    Case ucsOpcFileGet, ucsOpcFilePut
        pvMarkPosition uProgram, lPos, IsLibrary:=True
        pvAdd "p" & pvFindOwnProcedure(uProgram, IIf(eOpcode = ucsOpcFileGet, STR_GET_VALUE, STR_PUT_VALUE)) & "(I4(" & sPlace & "), I4(" & pvGetPlace(lFirst + 1) & "), " & lOperand & ", P(" & pvGetPlace(lFirst + 2) & "));"
        m_lDepth = lFirst
        Exit Sub
    Case ucsOpcRecordToAnsi, ucsOpcAnsiToRecord
        pvMarkPosition uProgram, lPos, IsLibrary:=True
        If eOpcode = ucsOpcRecordToAnsi Then
            pvAdd "{ vb_ptr z = 0; p" & pvFindOwnProcedure(uProgram, STR_TO_ANSI) & "(P(" & sPlace & "), " & lOperand & ", (vb_ptr)&z); P(" & sPlace & ") = z; }"
        Else
            pvAdd "p" & pvFindOwnProcedure(uProgram, STR_FROM_ANSI) & "(" & sPlace & ", " & lOperand & ", P(" & pvGetPlace(lFirst + 1) & "));"
            pvAdd "RELEASE_TEXT(" & sPlace & ")"
        End If
        m_lDepth = lFirst
        pvPushSlot ePush
        Exit Sub
    Case ucsOpcLoadFixed, ucsOpcStoreFixed
        sCall = "x_" & IIf(eOpcode = ucsOpcLoadFixed, "load", "store") & "_fixed(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcCompareText, ucsOpcLikeText
        sCall = "x_" & IIf(eOpcode = ucsOpcCompareText, "compare", "like") & "_text(" & sPlace & ")"
    Case ucsOpcMethodAddress
        sCall = "x_method_address(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcPushConstRef
        pvPush ucsTypRef, pvGetConstantArray(uProgram.Procedures(m_lProcedure), lOperand)
        Exit Sub
    Case ucsOpcTypeOfVar
        sCall = "x_type_of_var(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcRecordToVar
        m_bHasRecords = True
        sCall = "x_record_to_var(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcVarRecord
        sCall = "x_var_record(" & sPlace & ", " & lOperand & ")"
    Case ucsOpcTypeOf, ucsOpcStoreSink, ucsOpcStoreSinkElement
        sCall = "x_" & Switch(eOpcode = ucsOpcTypeOf, "type_of", eOpcode = ucsOpcStoreSink, "store_sink", eOpcode = ucsOpcStoreSinkElement, "store_sink_element") & "(" & sPlace & ", " & lOperand & ")"
    Case Else
        sCall = pvGetOwnCall(uProgram, eOpcode, lOperand, sPlace)
    End Select
    If LenB(sCall) = 0 Then
        pvAddMissing GetOpcodeName(eOpcode)
    Else
        m_bHasFailures = True
        m_aDrops(lPos) = pvGetOwnedState(pvGetStackState())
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
        ElseIf (lOperand = ucsTypObj And eType = ucsTypObj Or IsDirectType(uProgram.Types, lOperand)) Then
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

'--- a built-in function that is a procedure of src/Runtime. What it gets ByRef needs a place
Private Sub pvCallRuntime(uProgram As UcsProgram, ByVal lPos As Long, ByVal lCallee As Long, ByVal lFirst As Long, ByVal ePush As UcsDataTypeEnum)
    Dim lIdx            As Long
    Dim sArguments      As String

    For lIdx = 0 To uProgram.Procedures(lCallee).ParamCount - 1
        pvOwnShared lFirst + lIdx, lFirst + lIdx
        If uProgram.Procedures(lCallee).Locals(lIdx).IsByRef Then
            pvOwnText lFirst + lIdx
            If pvIsNumber(m_aStack(lFirst + lIdx).DataType) Then
                pvAdd pvGetSlotAccess(m_aStack(lFirst + lIdx).DataType) & "(" & pvGetPlace(lFirst + lIdx) & ") = " & m_aStack(lFirst + lIdx).Text & ";"
            End If
            sArguments = sArguments & ", " & pvGetPlace(lFirst + lIdx)
        Else
            sArguments = sArguments & ", " & pvGetStackValue(lFirst + lIdx)
        End If
    Next
    pvAddCallText uProgram, lPos, "p" & lCallee, sArguments, lFirst, pvGetResultType(uProgram, lCallee), True
    If ePush <> ucsTypNone Then
        m_aStack(m_lDepth - 1).DataType = ePush
    End If
End Sub

'--- the procedure of src/Runtime that does a built-in function, 0 if there is none
Public Function FindRuntimeProcedure(uProgram As UcsProgram, ByVal eBuiltin As UcsBuiltinEnum) As Long
    Dim sName           As String

    FindRuntimeProcedure = m_aRuntime(eBuiltin)
    If FindRuntimeProcedure >= 0 Then
        Exit Function
    End If
    sName = Replace(Replace(Replace(GetBuiltinName(eBuiltin), ".", vbNullString), ":", vbNullString), "_", vbNullString)
    m_aRuntime(eBuiltin) = pvSearchOwnProcedure(uProgram, IIf(eBuiltin = ucsBltInStr, "FindText", "Own" & sName))
    FindRuntimeProcedure = m_aRuntime(eBuiltin)
End Function

'--- the numbers that were found are for this program. A large one asks for each of them many thousand times
Public Sub StartRuntimeSearch()
    Dim lIdx            As Long

    ReDim m_aRuntime(0 To GetBuiltinCount()) As Long
    For lIdx = 0 To UBound(m_aRuntime)
        m_aRuntime(lIdx) = -1
    Next
    m_lOwn = 0
    ReDim m_aOwnNames(0 To 15) As String
    ReDim m_aOwnNumbers(0 To 15) As Long
End Sub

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
    m_aLibraryTexts(3) = uPackage.ThreadingModel
End Sub

Private Function pvFindOwnProcedure(uProgram As UcsProgram, sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lOwn - 1
        If m_aOwnNames(lIdx) = sName Then
            pvFindOwnProcedure = m_aOwnNumbers(lIdx)
            Exit Function
        End If
    Next
    pvFindOwnProcedure = pvSearchOwnProcedure(uProgram, sName)
    If m_lOwn > UBound(m_aOwnNames) Then
        ReDim Preserve m_aOwnNames(0 To 2 * m_lOwn) As String
        ReDim Preserve m_aOwnNumbers(0 To 2 * m_lOwn) As Long
    End If
    m_aOwnNames(m_lOwn) = sName
    m_aOwnNumbers(m_lOwn) = pvFindOwnProcedure
    m_lOwn = m_lOwn + 1
End Function

'--- when there is a library they are in it, and the program can have others with the same names
Private Function pvSearchOwnProcedure(uProgram As UcsProgram, sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 1 To uProgram.ProcedureCount
        If StrComp(uProgram.Procedures(lIdx).Name, sName, vbTextCompare) = 0 Then
            If uProgram.Procedures(lIdx).IsLibrary Then
                pvSearchOwnProcedure = lIdx
                Exit For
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
            If m_aStack(lIdx).Owner <> ucsOwnBorrowed Then
                pvAdd "RELEASE_OBJECT(" & pvGetPlace(lIdx) & ")"
            End If
        Case ucsTypVar
            If m_aStack(lIdx).Owner <> ucsOwnBorrowed Then
                pvAdd "RELEASE_VAR(" & pvGetPlace(lIdx) & ")"
            End If
        Case ucsTypArr
            pvAdd "own_release(T_ARR, " & pvGetPlace(lIdx) & ");"
        End Select
    Next
End Sub

'--- the functions for AddressOf with a method. The object of each one is in the list with the same number
Private Sub pvAddPool(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim sResult         As String
    Dim sParams         As String
    Dim sArguments      As String
    Dim cNames          As Collection

    sResult = pvGetCallbackResult(uProgram, lProcedure)
    With uProgram.Procedures(lProcedure)
        For lIdx = 1 To .ParamCount - 1
            eType = pvGetSlotType(uProgram, lProcedure, lIdx)
            sParams = sParams & ", " & pvGetOutsideType(eType) & " l" & lIdx
            sArguments = sArguments & ", l" & lIdx
        Next
        cLines.Add "static " & sResult & " z" & lProcedure & "(vb_i4 i" & sParams & ")"
        cLines.Add "{"
        cLines.Add "    vb_ptr self = u" & lProcedure & "o[i];"
        pvAddOutsideCall uProgram, lProcedure, "own_is_other_thread() || self == 0 || O_REFERENCES(self) <= 0", sResult, cLines, IsMethod:=True
        cLines.Add "}"
        Set cNames = New Collection
        For lIdx = 0 To m_lPoolSize - 1
            cLines.Add "static " & sResult & IIf(.IsCDecl, " VB_CDECL", " VB_CALL") & " z" & lProcedure & "_" & lIdx & "(" & IIf(LenB(sParams) = 0, "void", Mid$(sParams, 3)) & ") { " & IIf(sResult = "void", vbNullString, "return ") & "z" & lProcedure & "(" & lIdx & sArguments & "); }"
            cNames.Add "(void *)z" & lProcedure & "_" & lIdx
        Next
    End With
    cLines.Add "static void *const z" & lProcedure & "f[] = { " & ConcatCollection(cNames, ", ") & " };"
    m_lPools = m_lPools + 1
    cLines.Add "VB_CODE vb_pool u" & lProcedure & " = { " & IIf(m_bIsApartment, "(vb_ptr *)" & m_aInfo(lProcedure).PoolPlace, "u" & lProcedure & "o") & ", z" & lProcedure & "f, " & m_lPoolSize & ", " & lProcedure & ", " & IIf(m_lPools > 1, "&u" & m_lLastPool, "0") & " };"
    m_lLastPool = lProcedure
End Sub

'--- a call from another thread is refused, and the statement that has called the DLL gets an error
Private Sub pvAddCallback(uProgram As UcsProgram, ByVal lProcedure As Long, cLines As Collection)
    cLines.Add pvGetCallback(uProgram, lProcedure)
    cLines.Add "{"
    pvAddOutsideCall uProgram, lProcedure, "own_is_other_thread()", pvGetCallbackResult(uProgram, lProcedure), cLines
    cLines.Add "}"
End Sub

'--- whole numbers fill the register
Private Function pvGetCallbackResult(uProgram As UcsProgram, ByVal lProcedure As Long) As String
    Dim eResult         As UcsDataTypeEnum

    eResult = pvGetResultType(uProgram, lProcedure)
    pvGetCallbackResult = IIf(eResult >= ucsTypBool And eResult <= ucsTypLong, "vb_ptr", pvGetOutsideType(eResult))
End Function

'--- the function that Windows calls for a procedure used with AddressOf
Private Function pvGetCallback(uProgram As UcsProgram, ByVal lProcedure As Long) As String
    Dim lIdx            As Long

    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            pvGetCallback = pvGetCallback & ", " & pvGetOutsideType(pvGetSlotType(uProgram, lProcedure, lIdx)) & " l" & lIdx
        Next
        pvGetCallback = "VB_CODE " & pvGetCallbackResult(uProgram, lProcedure) & IIf(.IsCDecl, " VB_CDECL w", " VB_CALL w") & lProcedure & "(" & IIf(LenB(pvGetCallback) = 0, "void", Mid$(pvGetCallback, 3)) & ")"
    End With
End Function

'--- the tables of the program
Private Sub pvPrepareStart(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long

    cLines.Add "    vb_types = vb_type_list;"
    cLines.Add "    vb_places = vb_place_list;"
    cLines.Add "    vb_classes = vb_class_list;"
    cLines.Add "    vb_tables = vb_table_list;"
    cLines.Add "    vb_pools = " & IIf(m_lPools > 0, "&u" & m_lLastPool, "0") & ";"
    cLines.Add "    vb_type_count = " & UBound(uProgram.Types) - LNG_TYPE_FIRST + 1 & ";"
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).CanChange Then
            cLines.Add "    z" & lIdx & " = w" & lIdx & ";"
            cLines.Add "    y" & lIdx & " = I4((vb_ptr)w" & lIdx & ");"
        End If
    Next
    cLines.Add "    own_start();"
End Sub

'--- the module variables that are never without memory
Private Sub pvAddFixedArrays(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long

    For lIdx = 0 To uProgram.GlobalCount - 1
        If GetTypeKind(uProgram.Types, uProgram.Globals(lIdx).DataType) = ucsKndArray Then
            If pvNeedsMemory(uProgram.Types, uProgram.Globals(lIdx).DataType) Then
                cLines.Add "    P(G(" & m_aOffsets(lIdx) & ")) = own_place_array(" & uProgram.Globals(lIdx).DataType & ", (vb_ptr)ga" & lIdx & ");"
            End If
        End If
    Next
End Sub

'--- runs the program, shows the error that ends it and releases the module variables
Private Sub pvGenerateProgramStart(uProgram As UcsProgram, ByVal bWindowed As Boolean, cLines As Collection)
    Dim lIdx            As Long

    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).IsCallback Then
            pvAddCallback uProgram, lIdx, cLines
        End If
    Next
    pvAddTypes uProgram, cLines
    cLines.Add "VB_CODE void own_error_text(vb_ptr variable)"
    cLines.Add "{"
    cLines.Add "    P(variable) = p" & pvFindOwnProcedure(uProgram, STR_ERROR_TEXT) & "();"
    cLines.Add "}"
    cLines.Add "static void own_show_error(vb_i4 e)"
    cLines.Add "{"
    cLines.Add "    const vb_i4 *s = own_find_place();"
    cLines.Add "    vb_ptr f = vb_files[s[3]];"
    cLines.Add "    own_set_error(e);"
    cLines.Add "    p" & FindReportProcedure(uProgram) & "((vb_ptr)&f, s[1], s[2], e, " & Abs(bWindowed) & ");"
    cLines.Add "}"
    cLines.Add "VB_CODE void own_end_program(vb_i4 e)"
    cLines.Add "{"
    cLines.Add "    vb_handler c;"
    cLines.Add "    vb_failed = 1;"
    cLines.Add "    VB_CATCH(c)"
    cLines.Add "    if (!own_enter(c.registers)) own_show_error(e);"
    cLines.Add "    f_ExitProcess(1);"
    cLines.Add "}"
    If m_bIsLibrary Then
        Exit Sub
    End If
    If m_bIsThreaded Then
        pvGenerateThreadStart uProgram, cLines
    End If
    cLines.Add "static vb_i4 own_run_program(void)"
    cLines.Add "{"
    cLines.Add "    vb_i4 r = 0;"
    cLines.Add "#ifdef VB_LEAKS"
    For lIdx = 0 To uProgram.GlobalCount - 1
        '--- handles are still open
        If Not uProgram.Globals(lIdx).Name Like "m_h*" Then
            cLines.Add "    own_zero(G(" & m_aOffsets(lIdx) & "), " & GetGlobalSlots(uProgram.Types, uProgram.Globals(lIdx).DataType) * m_lSlotSize & ");"
        End If
    Next
    cLines.Add "#endif"
    pvAddFixedArrays uProgram, cLines
    cLines.Add "    " & IIf(uProgram.Procedures(uProgram.StartProcedure).ResultSlot >= 0, "r = ", vbNullString) & "p" & uProgram.StartProcedure & "();"
    cLines.Add "    vb_is_ending = 1;"
    For lIdx = 0 To uProgram.GlobalCount - 1
        If HasOwnedValue(uProgram.Globals(lIdx).DataType) Then
            cLines.Add "    own_release_field(" & uProgram.Globals(lIdx).DataType & ", G(" & m_aOffsets(lIdx) & "));"
        End If
    Next
    cLines.Add "    vb_is_ending = 0;"
    cLines.Add "    return r;"
    cLines.Add "}"
    cLines.Add "void VB_ENTRY " & STR_NATIVE_START & "(void)"
    cLines.Add "{"
    cLines.Add "    vb_handler c;"
    pvPrepareStart uProgram, cLines
    If m_bIsThreaded Then
        cLines.Add "    own_open_thread(0);"
    End If
    cLines.Add "    VB_CATCH(c)"
    cLines.Add "    if (own_enter(c.registers)) own_end_program(c.error);"
    cLines.Add "#ifdef VB_LEAKS"
    cLines.Add "    f_ExitProcess(own_find_leaks(own_run_program));"
    cLines.Add "#endif"
    cLines.Add "    f_ExitProcess(own_run_program());"
    cLines.Add "}"
    cLines.Add vbNullString
End Sub

'--- for each thread that calls the program
Private Sub pvGenerateThreadStart(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long

    cLines.Add "VB_CODE void own_open_thread(vb_i4 other)"
    cLines.Add "{"
    cLines.Add "    own_add_thread(" & m_lLocalSize + 16 & ", other);"
    cLines.Add "    if (!other) return;"
    pvAddFixedArrays uProgram, cLines
    cLines.Add "}"
    cLines.Add "VB_CODE void own_start_project(vb_i4 project)"
    cLines.Add "{"
    cLines.Add "    LOCAL(projects)[project >> 5 & 7] |= 1 << (project & 31);"
    cLines.Add "    switch (project) {"
    For lIdx = 1 To uProgram.ProjectCount
        If uProgram.ProjectMains(lIdx) <> 0 Then
            cLines.Add "    case " & lIdx + 1 & ": p" & uProgram.ProjectMains(lIdx) & "(); break;"
        End If
    Next
    cLines.Add "    }"
    cLines.Add "}"
End Sub

'--- the functions that Windows calls in a DLL. The registry needs no code of the program, the first class runs its start
Private Sub pvGenerateLibraryStart(uProgram As UcsProgram, cLines As Collection)
    Dim vElem           As Variant

    '--- the tables are the same for all threads, so it does not matter if two of them write these addresses at once
    cLines.Add "static void own_open_library(void)"
    cLines.Add "{"
    If m_bIsApartment Then
        cLines.Add "    vb_ptr memory;"
        cLines.Add "    if (own_get_local() != 0) return;"
    Else
        cLines.Add "    static vb_i4 done;"
        cLines.Add "    if (done) return;"
        cLines.Add "    done = 1;"
    End If
    cLines.Add "    vb_library_texts = vb_library_text_list;"
    cLines.Add "    vb_library_classes = vb_library_class_list;"
    cLines.Add "    vb_library_count = " & m_lShared & ";"
    pvPrepareStart uProgram, cLines
    If m_bIsApartment Then
        cLines.Add "    memory = NEW(VB_LOCAL_HEAD + " & m_lLocalSize + 16 & ");"
        cLines.Add "    TlsSetValue(vb_tls, memory);"
        cLines.Add "    own_start_thread();"
    End If
    pvAddFixedArrays uProgram, cLines
    cLines.Add "}"
    cLines.Add "VB_CODE vb_i4 own_is_ready(void)"
    cLines.Add "{"
    cLines.Add "    vb_handler c;"
    cLines.Add "    own_open_library();"
    cLines.Add "    if (LOCAL(state) != 0) return LOCAL(state) == 2;"
    cLines.Add "    LOCAL(state) = 1;"
    cLines.Add "    VB_CATCH(c)"
    cLines.Add "    if (own_enter(c.registers)) {"
    cLines.Add "        VB_LEAVE(c)"
    cLines.Add "        own_show_error(c.error);"
    cLines.Add "        return 0;"
    cLines.Add "    }"
    cLines.Add "    p" & uProgram.StartProcedure & "();"
    cLines.Add "    VB_LEAVE(c)"
    cLines.Add "    LOCAL(state) = 2;"
    cLines.Add "    return 1;"
    cLines.Add "}"
    cLines.Add "vb_i4 VB_ENTRY " & STR_NATIVE_START & "(vb_ptr c, vb_ptr i, vb_ptr r)"
    cLines.Add "{"
    cLines.Add "    P(r) = 0;"
    cLines.Add "    return own_is_ready() ? own_get_factory(c, i, (vb_ptr *)r) : (vb_i4)0x8000FFFF;"
    cLines.Add "}"
    If m_bIsApartment Then
        '--- as in VB6, objects in module variables are not released with their thread
        cLines.Add "vb_i4 VB_ENTRY vb_DllMain(vb_ptr module, vb_i4 reason, vb_ptr reserved)"
        cLines.Add "{"
        cLines.Add "    if (reason == 1) return (vb_tls = TlsAlloc()) >= 0;"
        cLines.Add "    if (reason == 3 && own_get_local() != 0) {"
        cLines.Add "        FREE(own_get_local());"
        cLines.Add "        TlsSetValue(vb_tls, 0);"
        cLines.Add "    }"
        cLines.Add "    if (reason == 0 && reserved == 0) TlsFree(vb_tls);"
        cLines.Add "    return 1;"
        cLines.Add "}"
    End If
    For Each vElem In Array("DllRegisterServer(void)|1, 0, 0", "DllUnregisterServer(void)|2, 0, 0", "DllInstall(vb_i4 install, vb_ptr text)|3, install, text")
        cLines.Add "vb_i4 VB_ENTRY vb_" & Split(vElem, "|")(0)
        cLines.Add "{"
        cLines.Add "    vb_handler c;"
        cLines.Add "    vb_i4 r;"
        cLines.Add "    own_open_library();"
        cLines.Add "    VB_CATCH(c)"
        cLines.Add "    if (own_enter(c.registers)) r = (vb_i4)0x80040201;"
        cLines.Add "    else r = p" & FindRegisterProcedure(uProgram) & "(" & Split(vElem, "|")(1) & ");"
        cLines.Add "    VB_LEAVE(c)"
        cLines.Add "    return r;"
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

    m_bHasRecords = False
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
        If uProgram.Types(eType).SlotCount > 0 Then
            pvAddSlots uProgram, eType, eType, cBody
        End If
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
    If m_bIsLibrary Then
        cShared.Add "0"
        cBody.Add "static const vb_ptr vb_library_text_list[] = { " & pvGetNameText(m_aLibraryTexts(0)) & ", " & pvGetNameText(m_aLibraryTexts(1)) & ", " & pvGetNameText(m_aLibraryTexts(2)) & ", " & pvGetNameText(m_aLibraryTexts(3)) & " };"
        cBody.Add "static const vb_shared *const vb_library_class_list[] = { " & ConcatCollection(cShared, ", ") & " };"
    End If
    For lIdx = 1 To uProgram.ProcedureCount
        If m_aInfo(lIdx).IsCallback Then
            pvListProcedure uProgram, lIdx, cBody
        End If
        If m_aInfo(lIdx).IsBound Then
            pvListProcedure uProgram, lIdx, cBody
        End If
    Next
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
            cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr r) { if (own_is_wrong_thread(self)) return VB_WRONG_THREAD; if (r == 0) return (vb_i4)0x80004003; " & pvGetAccess(eSlot) & "(r) = " & pvGetAccess(eSlot) & "(" & sPlace & "); return 0; }"
        Else
            cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr r) { if (own_is_wrong_thread(self)) return VB_WRONG_THREAD; return own_get_field(self, " & lField & ", r); }"
        End If
        Exit Sub
    End If
    If pvIsNumber(eSlot) Then
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, " & pvGetOutsideType(eSlot) & " l1) { if (own_is_wrong_thread(self)) return VB_WRONG_THREAD; " & pvGetAccess(eSlot) & "(" & sPlace & ") = l1; return 0; }"
    ElseIf eSlot = ucsTypVar Then
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_variant l1) { if (own_is_wrong_thread(self)) return VB_WRONG_THREAD; return own_put_field(self, " & lField & ", " & eKind & ", 12, (vb_ptr)&l1); }"
    Else
        sKind = "own_kind(" & eType & ")"
        If eSlot = ucsTypArr Then
            sKind = "0x2000 | own_kind(" & uProgram.Types(eType).ElementType & ")"
        End If
        cLines.Add "static vb_i4 VB_CALL " & sName & "(vb_ptr self, vb_ptr l1) { if (own_is_wrong_thread(self)) return VB_WRONG_THREAD; return own_put_field(self, " & lField & ", " & eKind & ", " & sKind & ", l1); }"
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
                ElseIf uProgram.Types(eType).SlotCount > 0 Then
                    pvAddSlots uProgram, eClass, eType, cLines
                    cTables.Add "{ " & eClass & ", " & eType & ", (void *const *)T" & eClass & "_" & eType & " }"
                End If
            Next
        End If
    Next
    cTables.Add "{ 0, 0, 0 }"
    cLines.Add "static const vb_table vb_table_list[] = { " & ConcatCollection(cTables, ", ") & " };"
End Sub

'--- the table of a class with the places of VB6, or what an object of the class has for a variable of another one, which it
'--- implements
Private Sub pvAddSlots(uProgram As UcsProgram, ByVal eClass As UcsDataTypeEnum, ByVal eType As UcsDataTypeEnum, cLines As Collection)
    Dim sName           As String
    Dim cMethods        As Collection
    Dim cJumps          As Collection
    Dim lSlot           As Long
    Dim lIdx            As Long
    Dim lProcedure      As Long
    Dim lField          As Long
    Dim eKind           As UcsMemberEnum

    sName = eClass & IIf(eClass <> eType, "_" & eType, vbNullString)
    Set cMethods = New Collection
    Set cJumps = New Collection
    If eClass = eType Then
        cMethods.Add "(void *)object_query, (void *)object_add_reference, (void *)object_release"
        cMethods.Add "(void *)object_info_count, (void *)object_info, (void *)object_find_names, (void *)object_invoke"
    Else
        cMethods.Add "(void *)view_query, (void *)view_add_reference, (void *)view_release"
        cMethods.Add "(void *)object_info_count, (void *)object_info, (void *)view_find_names, (void *)view_invoke"
    End If
    For lSlot = 1 To uProgram.Types(eType).SlotBase
        cMethods.Add "0"
    Next
    For lSlot = 0 To uProgram.Types(eType).SlotCount - 1
        lIdx = uProgram.Types(eType).Slots(lSlot)
        lProcedure = 0
        lField = 0
        If lIdx > 0 Then
            lProcedure = uProgram.Types(eType).Methods(lIdx).Procedure
            If eClass <> eType Then
                lProcedure = pvFindTarget(uProgram.Types(eClass), lProcedure)
            End If
        ElseIf lIdx < 0 Then
            ReadFieldSlot lIdx, lField, eKind
            If eClass <> eType Then
                lProcedure = pvFindAccessor(uProgram.Types(eClass), GetMemberPrefix(uProgram.Types(eType).Name) & uProgram.Types(eType).Fields(lField).Name, eKind)
                lField = 0
            End If
        End If
        If lProcedure <> 0 Then
            pvListProcedure uProgram, lProcedure, cLines
            pvAddOutsideMethod uProgram, "h" & sName & "_" & lSlot, lProcedure, True, 0, cLines
        ElseIf lField <> 0 Then
            pvAddOutsideField uProgram, "h" & sName & "_" & lSlot, eClass, lField, eKind, cLines
        End If
        If lProcedure <> 0 Or lField <> 0 Then
            cMethods.Add "(void *)&J" & sName & "[" & cJumps.Count & "].start[" & Abs(lIdx > 0) & "]"
            cJumps.Add "JUMP(h" & sName & "_" & lSlot & ")"
        Else
            cMethods.Add "0"
        End If
    Next
    If cJumps.Count > 0 Then
        cLines.Add "VB_JUMP static const vb_jump J" & sName & "[] = { " & ConcatCollection(cJumps, ", ") & " };"
    End If
    cLines.Add "static void *T" & sName & "[] = { " & ConcatCollection(cMethods, ", ") & ", 0, 0 };"
End Sub

Private Function pvFindTarget(uClass As UcsTypeInfo, ByVal lProcedure As Long) As Long
    Dim lIdx            As Long

    For lIdx = 1 To uClass.MethodCount
        If uClass.Methods(lIdx).Target = lProcedure Then
            pvFindTarget = uClass.Methods(lIdx).Procedure
            Exit For
        End If
    Next
End Function

Private Function pvFindAccessor(uClass As UcsTypeInfo, sName As String, ByVal eKind As UcsMemberEnum) As Long
    Dim lIdx            As Long

    For lIdx = 1 To uClass.MethodCount
        If uClass.Methods(lIdx).Kind = eKind And StrComp(uClass.Methods(lIdx).Name, sName, vbTextCompare) = 0 Then
            pvFindAccessor = uClass.Methods(lIdx).Procedure
            Exit For
        End If
    Next
End Function

'--- the procedure of the class for a method of the interface, 0 if there is none
Private Function pvFindLink(uClass As UcsTypeInfo, uInterface As UcsTypeInfo, ByVal lMethod As Long) As Long
    Dim sName           As String
    Dim lIdx            As Long

    sName = GetMemberPrefix(uInterface.Name) & uInterface.Methods(lMethod).Name
    For lIdx = 1 To uClass.MethodCount
        If uClass.Methods(lIdx).Kind = uInterface.Methods(lMethod).Kind Then
            If StrComp(uClass.Methods(lIdx).Name, sName, vbTextCompare) = 0 Then
                pvFindLink = uClass.Methods(lIdx).Procedure
                Exit For
            End If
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
    eResult = pvGetResultType(uProgram, lProcedure)
    With uProgram.Procedures(lProcedure)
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
        If m_bIsLibrary And sResult = "vb_i4" And bStatus Then
            cLines.Add "    if (own_is_wrong_thread(self)) return VB_WRONG_THREAD;"
        End If
        For lIdx = 1 To .ParamCount - 1
            If IsShared And pvIsClass(uProgram, .Locals(lIdx).DataType) Then
                If .Locals(lIdx).IsByRef Then
                    cLines.Add "    if (l" & lIdx & " != 0 && !own_fits(P(l" & lIdx & "), " & .Locals(lIdx).DataType & ")) return own_leave_error(VB_ERR_TYPE);"
                Else
                    cLines.Add "    if (!own_fits(l" & lIdx & ", " & .Locals(lIdx).DataType & ")) return own_leave_error(VB_ERR_TYPE);"
                End If
            End If
        Next
    End With
    cLines.Add "    {"
    pvAddOutsideCall uProgram, lProcedure, vbNullString, IIf(bStatus, vbNullString, sResult), cLines, IsMethod:=True, IsShared:=IsShared
    cLines.Add "    }"
    cLines.Add "}"
End Sub

Private Function pvIsClass(uProgram As UcsProgram, ByVal eType As UcsDataTypeEnum) As Boolean
    Select Case GetTypeKind(uProgram.Types, eType)
    Case ucsKndClass, ucsKndExternal
        pvIsClass = True
    End Select
End Function

'--- what a callback returns after the error that ends the program. One with four numbers can be for the messages of a window
Private Function pvGetIgnored(uProcedure As UcsProcedure, ByVal lFirst As Long, sResult As String) As String
    Dim lIdx            As Long
    Dim bNumbers        As Boolean

    If sResult = "void" Then
        Exit Function
    End If
    bNumbers = (uProcedure.ParamCount - lFirst = LNG_WINDOW_ARGUMENTS And sResult = "vb_ptr")
    For lIdx = lFirst To uProcedure.ParamCount - 1
        If uProcedure.Locals(lIdx).IsByRef Or uProcedure.Locals(lIdx).DataType < ucsTypBool Or uProcedure.Locals(lIdx).DataType > IIf(g_bX64, ucsTypPtr, ucsTypLong) Then
            bNumbers = False
        End If
    Next
    pvGetIgnored = IIf(bNumbers, " own_ignore_message(l" & lFirst & ", (vb_i4)l" & lFirst + 1 & ", l" & lFirst + 2 & ", l" & lFirst + 3 & ")", " none")
End Function

'--- the body of a function that others call. An error does not leave it: it ends the program, or without a Result it is a
'--- status. Refused is the condition for a call that is not made
Private Sub pvAddOutsideCall(uProgram As UcsProgram, ByVal lProcedure As Long, sRefused As String, sResult As String, cLines As Collection, Optional ByVal IsMethod As Boolean, Optional ByVal IsShared As Boolean)
    Dim lIdx            As Long
    Dim eType           As UcsDataTypeEnum
    Dim eResult         As UcsDataTypeEnum
    Dim bExternal       As Boolean
    Dim sArguments      As String
    Dim cBefore         As Collection
    Dim cAfter          As Collection
    Dim vElem           As Variant
    Dim sCall           As String

    Set cBefore = New Collection
    Set cAfter = New Collection
    eResult = pvGetResultType(uProgram, lProcedure)
    cLines.Add "    vb_handler c;"
    '--- a new thread has no place for it before the first call
    cLines.Add "    vb_i4 site" & IIf(LenB(sRefused) = 0, " = vb_site", vbNullString) & ";"
    If eResult <> ucsTypNone Then
        cLines.Add "    " & IIf(LenB(sResult) <> 0, sResult, pvGetOutsideType(eResult)) & " q;"
    End If
    If LenB(sRefused) <> 0 And eResult <> ucsTypNone Then
        cLines.Add "    static const " & sResult & " none;"
    End If
    With uProgram.Procedures(lProcedure)
        For lIdx = 0 To .ParamCount - 1
            eType = .Locals(lIdx).DataType
            bExternal = (IsShared And GetTypeKind(uProgram.Types, eType) = ucsKndExternal)
            If lIdx = 0 And IsMethod Then
                sArguments = "own_unview(self)"
            ElseIf .Locals(lIdx).IsByRef Then
                '--- a caller can leave out the address
                cLines.Add "    vb_ptr z" & lIdx & "[VB_SLOT / VB_WORD] = { 0 };"
                If bExternal Then
                    cBefore.Add "if (l" & lIdx & " != 0 && P(l" & lIdx & ") != 0) { z" & lIdx & "[0] = P(l" & lIdx & "); own_add_reference(z" & lIdx & "[0]); x_cast((vb_ptr)z" & lIdx & ", " & eType & "); }"
                    sArguments = sArguments & ", (vb_ptr)z" & lIdx
                    cAfter.Add "own_return_object(l" & lIdx & ", (vb_ptr)z" & lIdx & ");"
                Else
                    sArguments = sArguments & ", l" & lIdx & " != 0 ? l" & lIdx & " : (vb_ptr)z" & lIdx
                    If IsOwnedType(uProgram.Types, eType) And pvGetSlotTypeOf(uProgram, eType) <> ucsTypRec Then
                        cAfter.Add "if (l" & lIdx & " == 0) own_release(" & eType & ", (vb_ptr)z" & lIdx & ");"
                    End If
                End If
            ElseIf pvGetSlotTypeOf(uProgram, eType) = ucsTypVar Then
                cLines.Add "    vb_ptr z" & lIdx & "[VB_SLOT / VB_WORD] = { 0 };"
                sArguments = sArguments & ", own_take_variant((vb_ptr)&l" & lIdx & ", (vb_ptr)z" & lIdx & ")"
                cAfter.Add "RELEASE_VAR((vb_ptr)z" & lIdx & ")"
            ElseIf IsShared And pvIsClass(uProgram, eType) Then
                cLines.Add "    vb_ptr z" & lIdx & " = l" & lIdx & ";"
                cBefore.Add "own_add_reference(z" & lIdx & "); x_cast((vb_ptr)&z" & lIdx & ", " & eType & ");"
                sArguments = sArguments & ", z" & lIdx
                cAfter.Add "own_release_reference(z" & lIdx & ");"
            Else
                sArguments = sArguments & ", l" & lIdx
            End If
        Next
    End With
    If LenB(sRefused) <> 0 Then
        cLines.Add "    if (vb_failed) return" & pvGetIgnored(uProgram.Procedures(lProcedure), Abs(IsMethod), sResult) & ";"
        cLines.Add "    if (" & sRefused & ") return" & IIf(eResult = ucsTypNone, vbNullString, " none") & ";"
        cLines.Add "    site = vb_site;"
    End If
    If IsMethod Then
        '--- the caller of a method can release the object
        cBefore.Add "own_add_reference(self);"
        cAfter.Add "own_release_reference(self);"
    ElseIf Left$(sArguments, 2) = ", " Then
        sArguments = Mid$(sArguments, 3)
    End If
    cLines.Add "    VB_CATCH(c)"
    cLines.Add "    if (own_enter(c.registers)) {"
    If LenB(sResult) <> 0 Then
        cLines.Add "        own_end_program(c.error);"
        cLines.Add "    }"
    Else
        cLines.Add "        VB_LEAVE(c)"
        For Each vElem In cAfter
            cLines.Add "        " & vElem
        Next
        cLines.Add "        vb_site = site;"
        cLines.Add "        return own_leave_error(c.error);"
        cLines.Add "    }"
    End If
    For Each vElem In cBefore
        cLines.Add "    " & vElem
    Next
    sCall = "p" & lProcedure & "("
    If eResult = ucsTypVar Then
        sCall = sCall & sArguments & IIf(LenB(sArguments) <> 0, ", ", vbNullString) & "(vb_ptr)&q);"
    Else
        sCall = IIf(eResult = ucsTypNone, vbNullString, "q = ") & sCall & sArguments & ");"
    End If
    cLines.Add "    " & sCall
    cLines.Add "    VB_LEAVE(c)"
    cLines.Add "    vb_site = site;"
    For Each vElem In cAfter
        cLines.Add "    " & vElem
    Next
    If LenB(sResult) <> 0 Then
        If eResult = ucsTypRec Then
            '--- it does not fit in the registers
            cLines.Add "    if (q != 0) FREE(q);"
            cLines.Add "    q = 0;"
        End If
        cLines.Add "    return" & IIf(eResult = ucsTypNone, vbNullString, " q") & ";"
        Exit Sub
    End If
    eType = ucsTypNone
    If eResult <> ucsTypNone Then
        eType = uProgram.Procedures(lProcedure).Locals(uProgram.Procedures(lProcedure).ResultSlot).DataType
    End If
    Select Case eResult
    Case ucsTypNone
    Case ucsTypVar
        cLines.Add "    if (r != 0) *(vb_variant *)r = q; else RELEASE_VAR((vb_ptr)&q)"
    Case ucsTypRec
        cLines.Add "    if (q != 0) { if (r != 0) COPY_BYTES(r, q, " & GetTypeSize(uProgram.Types, eType) & "); FREE(q); }"
    Case Is >= ucsTypStr
        If IsShared And GetTypeKind(uProgram.Types, eType) = ucsKndExternal Then
            cLines.Add "    own_give_object((vb_ptr)&q);"
        End If
        cLines.Add "    if (r != 0) P(r) = q; else own_release(" & eType & ", (vb_ptr)&q);"
    Case Else
        cLines.Add "    if (r != 0) " & pvGetAccess(eResult) & "(r) = q;"
    End Select
    cLines.Add "    return 0;"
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
            IIf(LenB(sStart) <> 0, sStart, "0") & ", " & IIf(LenB(sEnd) <> 0, sEnd, "0") & ", " & IIf(LenB(.ClassId) <> 0, "g" & eType, "0") & ", " & IIf(LenB(.InterfaceId) <> 0, "h" & eType, "0") & ", " & pvGetShared(eType) & ", " & Abs(IsDirectType(uProgram.Types, eType)) & ", " & IIf(LenB(.ProgId) <> 0, pvGetNameText(.ProgId), "0") & ", " & .Project & ", " & IIf(.SlotCount > 0, "T" & eType, "0") & ", " & .SlotBase & " };"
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

Private Sub pvAddList(cLines As Collection, sName As String, cValues As Collection, Optional ByVal IsShared As Boolean)
    If cValues.Count > 0 Then
        cLines.Add IIf(IsShared, "VB_CODE", "static") & " const " & sName & "[] = { " & ConcatCollection(cValues, ", ") & " };"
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
        pvAddList cLines, "vb_param a" & lProcedure, cParams, IsShared:=m_aInfo(lProcedure).IsEvent
        pvAddEntry uProgram, lProcedure, cLines
        cLines.Add "static const vb_procedure q" & lProcedure & " = { e" & lProcedure & ", (vb_ptr)p" & lProcedure & ", " & .ParamCount & ", " & eResult & ", " & IIf(cParams.Count > 0, "a" & lProcedure, "0") & " };"
    End With
End Function

'--- the parts of vb_value
Private Function pvGetValueBits(vValue As Variant) As String
    Dim aBits(0 To 1)   As Long

    If VarType(vValue) = vbString Then
        pvGetValueBits = "8, " & pvGetNameText(CStr(vValue)) & ", { 0, 0 }"
    Else
        Select Case VarType(vValue)
        Case vbDouble, vbCurrency, vbDate, VT_I8
            Call CopyMemory(VarPtr(aBits(0)), VarPtr(vValue) + 8, 8)
        Case vbSingle, vbLong
            Call CopyMemory(VarPtr(aBits(0)), VarPtr(vValue) + 8, 4)
        Case Else
            Call CopyMemory(VarPtr(aBits(0)), VarPtr(vValue) + 8, 2)
        End Select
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

'--- where the statements of the program are in the source, for the message about an error
Private Sub pvAddPlaces(uProgram As UcsProgram, cLines As Collection)
    Dim lIdx            As Long
    Dim lStatement      As Long
    Dim cPlaces         As Collection
    Dim cFiles          As Collection

    Set cFiles = New Collection
    For lIdx = 1 To UBound(uProgram.Files)
        pvAddTextConstant cLines, "fn" & lIdx, uProgram.Files(lIdx)
        cFiles.Add "(vb_ptr)fn" & lIdx & ".s"
    Next
    cLines.Add "static const vb_ptr vb_files[] = { 0, " & ConcatCollection(cFiles, ", ") & " };"
    Set cPlaces = New Collection
    For lIdx = 1 To uProgram.ProcedureCount
        With uProgram.Procedures(lIdx)
            If m_aInfo(lIdx).HasCode And Not .IsLibrary Then
                For lStatement = 1 To .StatementCount
                    cPlaces.Add m_aInfo(lIdx).CodeStart + .Statements(lStatement).Position & ", " & .Statements(lStatement).Line & ", " & .Statements(lStatement).Column & ", " & .File & ","
                Next
            End If
        End With
    Next
    cLines.Add "static const vb_i4 vb_place_list[] = { " & ConcatCollection(cPlaces, " ") & " 0x7FFFFFFF };"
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

'--- for the functions that copy and release values, see vb_type in runtime.h
Private Sub pvAddTypes(uProgram As UcsProgram, cLines As Collection)
    Dim cTypes          As Collection
    Dim lType           As Long
    Dim sNames          As String
    Dim cValues         As Collection
    Dim lIdx            As Long
    Dim lKind           As Long
    Dim lCount          As Long

    Set cTypes = New Collection
    For lType = LNG_TYPE_FIRST To UBound(uProgram.Types)
        Set cValues = New Collection
        lCount = 0
        sNames = "0"
        With uProgram.Types(lType)
            Select Case .Kind
            Case ucsKndRecord
                lKind = 1
                lCount = .FieldCount
                For lIdx = 1 To .FieldCount
                    cValues.Add .Fields(lIdx).DataType & ", " & .Fields(lIdx).Offset
                Next
                If m_bHasRecords Then
                    sNames = pvAddFieldNames(uProgram, lType, cLines)
                End If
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
            cTypes.Add "    { " & lKind & ", " & GetTypeSize(uProgram.Types, lType) & ", " & Abs(IsOwnedType(uProgram.Types, lType)) & ", " & .ElementType & ", " & lCount & ", " & IIf(cValues.Count > 0, "y" & lType, "0") & ", " & sNames & " },"
        End With
    Next
    cLines.Add "static const vb_type vb_type_list[] = {"
    cLines.Add ConcatCollection(cTypes, vbCrLf)
    cLines.Add "    { 0, 0, 0, 0, 0, 0, 0 }"
    cLines.Add "};"
End Sub

'--- the name of a UDT and those of its fields, for access by name to a UDT in a Variant
Private Function pvAddFieldNames(uProgram As UcsProgram, ByVal lType As Long, cLines As Collection) As String
    Dim cNames          As Collection
    Dim lIdx            As Long

    Set cNames = New Collection
    With uProgram.Types(lType)
        cNames.Add pvGetNameText(.Name)
        For lIdx = 1 To .FieldCount
            cNames.Add pvGetNameText(.Fields(lIdx).Name)
        Next
    End With
    pvAddFieldNames = "y" & lType & "n"
    cLines.Add "static const vb_ptr " & pvAddFieldNames & "[] = { " & ConcatCollection(cNames, ", ") & " };"
End Function
