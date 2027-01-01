Attribute VB_Name = "mdProgram"
'=========================================================================
'
' VeryBasic
'
' Compiled program, the output of the compiler and the input of the VM
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- Role tells apart the variables without a name that belong to one statement
Public Type UcsVariable
    Name                As String
    File                As Long
    DataType            As UcsDataTypeEnum
    IsByRef             As Boolean
    Statement           As Long
    Role                As Long
    IsOptional          As Boolean
    IsParamArray        As Boolean
    Value               As Variant
End Type

'--- Skip is set for the first statement after an Else or ElseIf on line SkipLine. It is the statement after
'--- End If, where code from above that line continues. WithSlot is the variable of the With around it, or -1, and WithName
'--- the module when the With has one
Public Type UcsStatement
    Position            As Long
    Line                As Long
    Column              As Long
    Skip                As Long
    SkipLine            As Long
    WithSlot            As Long
    WithName            As String
End Type

Public Enum UcsTypeKindEnum
    ucsKndNone = 0
    ucsKndRecord
    ucsKndClass
    ucsKndArray
    ucsKndFixedString
    ucsKndExternal
    ucsKndSink
End Enum

'--- the values are those of IDispatch
Public Enum UcsMemberEnum
    ucsMbrMethod = 1
    ucsMbrGet = 2
    ucsMbrLet = 4
    ucsMbrSet = 8
End Enum

'--- NameId is known only to the compiler, Level and Source only to the debugger. An object gets the fields of a
'--- level above 0 when the class changes while it runs. Source is the field whose value a retyped one takes over
Public Type UcsFieldType
    Name                As String
    NameId              As Long
    DataType            As UcsDataTypeEnum
    Offset              As Long
    Level               As Long
    Source              As Long
    IsPublic            As Boolean
    IsNew               As Boolean
    IsDeleted           As Boolean
End Type

'--- Target is the procedure of the class that this one implements. In the type of a WithEvents variable it is the
'--- procedure of the event, or its number in a type library. An interface that a class implements has all its methods in
'--- the order of its table: Target is the number, ParamNames has commas, ArgSize is for x86, with HasStatus the result
'--- is an HRESULT. MemberId is a negative number from VB_UserMemId, by which COM knows the member
Public Type UcsMethodType
    Name                As String
    Kind                As UcsMemberEnum
    Procedure           As Long
    Target              As Long
    IsPublic            As Boolean
    IsDefault           As Boolean
    IsEnumerator        As Boolean
    MemberId            As Long
    HasStatus           As Boolean
    ArgSize             As Long
    ParamNames          As String
    Foreign             As Long
End Type

'--- a type of the program. Path is the name with the class where it is declared. Bounds has the lower and upper bound
'--- of each dimension, none for a dynamic array. ClassId and InterfaceId are for objects from a type library. A
'--- WithEvents variable has a type of its own with the procedures for its events, ElementType is what it was declared.
'--- Interfaces has the types that a class implements, BaseField is the field that Attribute VB_Base names, ObjectField
'--- the one with an object from a type library. In the type of a WithEvents variable BaseField is a type like it, for the
'--- events of that object. IsExposed and IsNotCreatable are for the classes of a DLL. IsDirect is set for an interface
'--- without IDispatch, FirstMethod is the place in its table after the methods that all interfaces have, 0 if no class
'--- implements it. Slots has what VB6 puts in the table of a class, from SlotBase on after those of IDispatch: the number of a
'--- method, or a negative one for a field, see GetFieldSlot. Foreign is the procedure that calls the method through the table
'--- of an object that is not one of the program
Public Type UcsTypeInfo
    Kind                As UcsTypeKindEnum
    Name                As String
    Path                As String
    File                As Long
    Size                As Long
    Align               As Long
    Pack                As Long
    IsOwned             As Boolean
    IsAddressed         As Boolean
    IsExposed           As Boolean
    IsNotCreatable      As Boolean
    ElementType         As UcsDataTypeEnum
    Bounds()            As Long
    DimCount            As Long
    Length              As Long
    Fields()            As UcsFieldType
    FieldCount          As Long
    Methods()           As UcsMethodType
    MethodCount         As Long
    Interfaces()        As Long
    InterfaceCount      As Long
    BaseField           As Long
    ObjectField         As Long
    Initialize          As Long
    Terminate           As Long
    ClassId             As String
    InterfaceId         As String
    ProgId              As String
    Project             As Long
    IsDirect            As Boolean
    FirstMethod         As Long
    SlotBase            As Long
    Slots()             As Long
    SlotCount           As Long
End Type

'--- slots are numbered from 0: parameters, then the result of a function, then other locals
Public Type UcsProcedure
    Name                As String
    File                As Long
    Code()              As Long
    CodeSize            As Long
    Statements()        As UcsStatement
    StatementCount      As Long
    Constants()         As Variant
    ConstantCount       As Long
    Locals()            As UcsVariable
    LocalCount          As Long
    ParamCount          As Long
    ResultSlot          As Long
    MaxStack            As Long
    StartLine           As Long
    EndLine             As Long
    HasErrors           As Boolean
    IsCDecl             As Boolean
    IsLibrary           As Boolean
End Type

Public Type UcsProgram
    Files()             As String
    Procedures()        As UcsProcedure
    ProcedureCount      As Long
    Globals()           As UcsVariable
    GlobalCount         As Long
    StartProcedure      As Long
    Types()             As UcsTypeInfo
    TypeCount           As Long
    ResourceFile        As String
    ProjectMains()      As Long
    ProjectCount        As Long
End Type

'--- IsMissing is set when a Variant without a value is passed for an argument that is left out
Public Type UcsBuiltinParam
    Name                As String
    DataType            As UcsDataTypeEnum
    IsOptional          As Boolean
    IsMissing           As Boolean
    KeepsNull           As Boolean
    Value               As Variant
End Type

Public Type UcsBuiltinType
    Name                As String
    DataType            As UcsDataTypeEnum
    Params()            As UcsBuiltinParam
    ParamCount          As Long
End Type

Public Type UcsConstantType
    Name                As String
    DataType            As UcsDataTypeEnum
    Value               As Variant
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- numbers of types
Public Const LNG_TYPE_FIRST             As Long = 64
Public Const LNG_TYPE_FACTOR            As Long = 65536
Private Const LNG_SLOT_KINDS            As Long = 16
'--- types of built-in functions
Public Const LNG_TYPE_SAME              As Long = -2
Public Const LNG_TYPE_STRINGS           As Long = -3
Public Const LNG_TYPE_REF               As Long = -4
Public Const LNG_TYPE_ARGUMENTS         As Long = -5
'--- roles of variables
Public Const LNG_ROLE_LIMIT             As Long = 1
Public Const LNG_ROLE_STEP              As Long = 2
Public Const LNG_ROLE_SELECT            As Long = 3
Public Const LNG_ROLE_WITH              As Long = 4
Public Const LNG_ROLE_EACH              As Long = 5
Public Const LNG_ROLE_ITEM              As Long = 6
Public Const LNG_ROLE_RETURN            As Long = 7
Public Const LNG_ROLE_SOURCE            As Long = 7
Public Const LNG_ROLE_LOCK              As Long = 8
Public Const LNG_ROLE_TEMP              As Long = 9
'--- names
Public Const STR_EVALUATE               As String = "Veb__Immediate"
Public Const STR_ME                     As String = "Me"
Public Const STR_WITH                   As String = "Veb__With"

Private m_aBuiltins()               As UcsBuiltinType
Private m_lBuiltins                 As Long
Private m_aConstants()              As UcsConstantType
Private m_lConstants                As Long

'=========================================================================
' Functions
'=========================================================================

Public Function GetBuiltinCount() As Long
    If m_lBuiltins = 0 Then
        ReDim m_aBuiltins(1 To ucsBltMax) As UcsBuiltinType
        ReDim m_aConstants(1 To 256) As UcsConstantType
        LoadBuiltins
        LoadConstants
        Debug.Assert m_lBuiltins = ucsBltMax - 1
    End If
    GetBuiltinCount = m_lBuiltins
End Function

Public Sub GetBuiltin(ByVal eBuiltin As UcsBuiltinEnum, uBuiltin As UcsBuiltinType)
    If GetBuiltinCount() > 0 Then
        uBuiltin = m_aBuiltins(eBuiltin)
    End If
End Sub

Public Function GetBuiltinName(ByVal eBuiltin As UcsBuiltinEnum) As String
    If GetBuiltinCount() > 0 Then
        GetBuiltinName = m_aBuiltins(eBuiltin).Name
    End If
End Function

Public Function FindBuiltin(sName As String) As UcsBuiltinEnum
    Dim lIdx            As Long

    For lIdx = 1 To GetBuiltinCount()
        If StrComp(m_aBuiltins(lIdx).Name, sName, vbTextCompare) = 0 Then
            FindBuiltin = lIdx
            Exit For
        End If
    Next
End Function

'--- values taken from the stack and the type of the one put there
Public Sub GetBuiltinStack(ByVal eBuiltin As UcsBuiltinEnum, lPops As Long, ePush As UcsDataTypeEnum)
    If GetBuiltinCount() > 0 Then
        lPops = m_aBuiltins(eBuiltin).ParamCount
        ePush = m_aBuiltins(eBuiltin).DataType
    End If
    If eBuiltin = ucsBltObjPtr Or eBuiltin = ucsBltStrPtr Or eBuiltin = ucsBltVarPtr Then
        ePush = GetPointerType()
    ElseIf ePush = LNG_TYPE_SAME Then
        ePush = ucsTypVar
    ElseIf ePush = LNG_TYPE_STRINGS Then
        ePush = ucsTypArr
    End If
End Sub

'--- in the table of a class: the property that stands for a public variable. Kind is that of UcsMemberEnum
Public Function GetFieldSlot(ByVal lField As Long, ByVal eKind As UcsMemberEnum) As Long
    GetFieldSlot = -(lField * LNG_SLOT_KINDS + eKind)
End Function

Public Sub ReadFieldSlot(ByVal lSlot As Long, lField As Long, eKind As UcsMemberEnum)
    lField = -lSlot \ LNG_SLOT_KINDS
    eKind = -lSlot Mod LNG_SLOT_KINDS
End Sub

Public Function GetBuiltinType(ByVal eBuiltin As UcsBuiltinEnum) As UcsDataTypeEnum
    GetBuiltinType = m_aBuiltins(eBuiltin).DataType
End Function

Public Function GetParamType(ByVal eBuiltin As UcsBuiltinEnum, ByVal lIndex As Long) As UcsDataTypeEnum
    GetParamType = m_aBuiltins(eBuiltin).Params(lIndex).DataType
End Function

Public Function GetConstantCount() As Long
    If GetBuiltinCount() > 0 Then
        GetConstantCount = m_lConstants
    End If
End Function

Public Sub GetConstant(ByVal lIndex As Long, uConstant As UcsConstantType)
    uConstant = m_aConstants(lIndex)
    '--- vbNullString in a UDT is copied as an empty text
    uConstant.Value = m_aConstants(lIndex).Value
End Sub

'--- the generated module calls these in the order of UcsBuiltinEnum. The format of sParams is described in builtins.txt
Public Sub AddBuiltin(sName As String, ByVal eType As UcsDataTypeEnum, sParams As String)
    Dim vElem           As Variant
    Dim aParts()        As String

    m_lBuiltins = m_lBuiltins + 1
    With m_aBuiltins(m_lBuiltins)
        .Name = sName
        .DataType = eType
        For Each vElem In Split(sParams, ",")
            ReDim Preserve .Params(0 To .ParamCount) As UcsBuiltinParam
            aParts = Split(vElem, "=")
            If InStr(aParts(0), ":") <> 0 Then
                .Params(.ParamCount).Name = Left$(aParts(0), InStr(aParts(0), ":") - 1)
                aParts(0) = Mid$(aParts(0), InStr(aParts(0), ":") + 1)
            End If
            If Right$(aParts(0), 1) = "*" Then
                .Params(.ParamCount).KeepsNull = True
                aParts(0) = Left$(aParts(0), Len(aParts(0)) - 1)
            End If
            .Params(.ParamCount).DataType = pvGetParamType(aParts(0))
            If UBound(aParts) > 0 Then
                .Params(.ParamCount).IsOptional = True
                pvSetDefault .Params(.ParamCount), aParts(1)
            End If
            .ParamCount = .ParamCount + 1
        Next
    End With
End Sub

Public Sub AddConstant(sName As String, ByVal eType As UcsDataTypeEnum, vValue As Variant)
    m_lConstants = m_lConstants + 1
    m_aConstants(m_lConstants).Name = sName
    m_aConstants(m_lConstants).DataType = eType
    m_aConstants(m_lConstants).Value = vValue
End Sub

'--- the values of constants. An array has the kind of its elements
Public Function CreateConstantArray(ByVal lKind As Long, ByVal lFirst As Long, ByVal lCount As Long) As Variant
    Dim vArray          As Variant
    Dim lLast           As Long

    lLast = lFirst + lCount - 1
    Select Case lKind
    Case vbBoolean
        ReDim vArray(lFirst To lLast) As Boolean
    Case vbByte
        ReDim vArray(lFirst To lLast) As Byte
    Case vbInteger
        ReDim vArray(lFirst To lLast) As Integer
    Case vbLong
        ReDim vArray(lFirst To lLast) As Long
    Case vbSingle
        ReDim vArray(lFirst To lLast) As Single
    Case vbDouble
        ReDim vArray(lFirst To lLast) As Double
    Case vbCurrency
        ReDim vArray(lFirst To lLast) As Currency
    Case vbDate
        ReDim vArray(lFirst To lLast) As Date
    Case vbString
        ReDim vArray(lFirst To lLast) As String
    End Select
    CreateConstantArray = vArray
End Function

Public Function IsSameConstant(vLeft As Variant, vRight As Variant) As Boolean
    Dim lIdx            As Long

    If VarType(vLeft) <> VarType(vRight) Then
        Exit Function
    ElseIf IsArray(vLeft) Then
        If LBound(vLeft) = LBound(vRight) And UBound(vLeft) = UBound(vRight) Then
            For lIdx = LBound(vLeft) To UBound(vLeft)
                If vLeft(lIdx) <> vRight(lIdx) Then
                    Exit Function
                End If
            Next
            IsSameConstant = True
        End If
    ElseIf IsEmpty(vLeft) Or IsNull(vLeft) Then
        IsSameConstant = True
    Else
        IsSameConstant = (vLeft = vRight)
    End If
End Function

Public Function IsNullText(vValue As Variant) As Boolean
    If VarType(vValue) = vbString Then
        IsNullText = (StrPtr(vValue) = 0)
    End If
End Function

Private Sub pvSetDefault(uParam As UcsBuiltinParam, sValue As String)
    Select Case uParam.DataType
    Case ucsTypVar
        uParam.IsMissing = True
    Case ucsTypBool
        uParam.Value = (sValue = "True")
    Case ucsTypLong
        uParam.Value = CLng(sValue)
    Case ucsTypStr
        uParam.Value = sValue
    Case ucsTypSng
        uParam.Value = CSng(Val(sValue))
    Case Else
        uParam.Value = Val(sValue)
    End Select
End Sub

'--- some types are only for built-in functions: that of the argument, String(), an address, all other arguments
Private Function pvGetParamType(sName As String) As UcsDataTypeEnum
    Select Case sName
    Case "Bool"
        pvGetParamType = ucsTypBool
    Case "Int"
        pvGetParamType = ucsTypInt
    Case "Long"
        pvGetParamType = ucsTypLong
    Case "Sng"
        pvGetParamType = ucsTypSng
    Case "Dbl"
        pvGetParamType = ucsTypDbl
    Case "Date"
        pvGetParamType = ucsTypDate
    Case "Str"
        pvGetParamType = ucsTypStr
    Case "Obj"
        pvGetParamType = ucsTypObj
    Case "Var"
        pvGetParamType = ucsTypVar
    Case "Ref"
        pvGetParamType = LNG_TYPE_REF
    Case Else
        pvGetParamType = LNG_TYPE_ARGUMENTS
    End Select
    Debug.Assert pvGetParamType <> LNG_TYPE_ARGUMENTS Or sName = "Arr"
End Function

Public Function GetResultType(uProcedure As UcsProcedure) As UcsDataTypeEnum
    GetResultType = ucsTypNone
    If uProcedure.ResultSlot >= 0 Then
        GetResultType = uProcedure.Locals(uProcedure.ResultSlot).DataType
    End If
End Function

Public Function FindStatement(uProcedure As UcsProcedure, ByVal lPosition As Long) As Long
    Dim lIdx            As Long

    For lIdx = uProcedure.StatementCount To 1 Step -1
        If uProcedure.Statements(lIdx).Position <= lPosition Then
            FindStatement = lIdx
            Exit Function
        End If
    Next
End Function
