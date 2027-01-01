Attribute VB_Name = "mdMessage"
'=========================================================================
'
' VeryBasic
'
' Messages between the debugger and the program, see doc/DEBUG-PROTOCOL.md
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsMessageEnum
    '--- from the debugger
    ucsMsgPatch = 1
    ucsMsgStart
    ucsMsgResume
    ucsMsgSetBreakpoints
    ucsMsgSetStatement
    ucsMsgGetLocals
    ucsMsgGetGlobals
    ucsMsgEvaluate
    ucsMsgQuit
    ucsMsgSetWatches
    ucsMsgSetIgnored
    ucsMsgGetVariables
    ucsMsgListItems
    ucsMsgGetStop
    '--- from the program
    ucsMsgHello = 101
    ucsMsgStopped
    ucsMsgEnded
    ucsMsgValues
    ucsMsgEvaluated
    ucsMsgPrinted
    ucsMsgItems
End Enum

Public Type UcsMessage
    Buffer()            As Byte
    Size                As Long
    Position            As Long
End Type

'=========================================================================
' API
'=========================================================================

'--- VARTYPE
Private Const VT_I8                         As Long = 20

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_PROTOCOL_VERSION       As Long = 12
Private Const LNG_MAX_SIZE              As Long = 268435456

Private Enum UcsVariableFlagEnum
    ucsVfgByRef = 1
    ucsVfgOptional = 2
    ucsVfgParamArray = 4
End Enum

Private Enum UcsMethodFlagEnum
    ucsMfgPublic = 1
    ucsMfgDefault = 2
    ucsMfgEnumerator = 4
    ucsMfgStatus = 8
End Enum

'=========================================================================
' Functions
'=========================================================================

Public Sub StartMessage(uMessage As UcsMessage, ByVal eMessage As UcsMessageEnum)
    ClearMessage uMessage
    AddLong uMessage, eMessage
End Sub

Public Sub ClearMessage(uMessage As UcsMessage)
    ReDim uMessage.Buffer(0 To 1023) As Byte
    uMessage.Size = 0
    uMessage.Position = 0
End Sub

Public Sub AddBytes(uMessage As UcsMessage, ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize <= 0 Then
        Exit Sub
    End If
    If uMessage.Size + lSize > UBound(uMessage.Buffer) + 1 Then
        ReDim Preserve uMessage.Buffer(0 To 2 * (uMessage.Size + lSize) - 1) As Byte
    End If
    Call CopyMemory(VarPtr(uMessage.Buffer(uMessage.Size)), lpData, lSize)
    uMessage.Size = uMessage.Size + lSize
End Sub

Public Sub AddWord(uMessage As UcsMessage, ByVal lValue As Long)
    AddBytes uMessage, VarPtr(lValue), 2
End Sub

Public Sub AddLong(uMessage As UcsMessage, ByVal lValue As Long)
    AddBytes uMessage, VarPtr(lValue), 4
End Sub

Public Sub AddPointer(uMessage As UcsMessage, ByVal lpValue As LongPtr)
    AddBytes uMessage, VarPtr(lpValue), LenB(lpValue)
End Sub

Public Sub AddText(uMessage As UcsMessage, sValue As String)
    AddLong uMessage, Len(sValue)
    AddBytes uMessage, StrPtr(sValue), LenB(sValue)
End Sub

Public Sub AddMessage(uMessage As UcsMessage, uPart As UcsMessage)
    AddBytes uMessage, VarPtr(uPart.Buffer(0)), uPart.Size
End Sub

'--- Empty is for a value that is missing
Public Sub AddValue(uMessage As UcsMessage, vValue As Variant)
    Dim baBuffer()      As Byte
    Dim lIdx            As Long
    Dim vItem           As Variant
    Dim lLow            As Long
    Dim lHigh           As Long

    AddLong uMessage, VarType(vValue)
    Select Case VarType(vValue)
    Case vbInteger, vbLong, vbBoolean, vbByte
        AddLong uMessage, CLng(vValue)
    Case vbSingle
        AddBytes uMessage, VarPtr(vValue) + 8, 4
    Case vbDouble, vbCurrency, vbDate
        AddBytes uMessage, VarPtr(vValue) + 8, 8
    Case VT_I8
        GetWideParts vValue, lLow, lHigh
        AddLong uMessage, lLow
        AddLong uMessage, lHigh
    Case vbString
        AddText uMessage, CStr(vValue)
    Case Is > vbArray
        AddLong uMessage, LBound(vValue)
        AddLong uMessage, UBound(vValue) - LBound(vValue) + 1
        If VarType(vValue) = vbArray + vbByte Then
            baBuffer = vValue
            AddBytes uMessage, VarPtr(baBuffer(LBound(baBuffer))), UBound(baBuffer) - LBound(baBuffer) + 1
        Else
            For lIdx = LBound(vValue) To UBound(vValue)
                '--- the element itself would be a reference, whose data is in another place
                vItem = vValue(lIdx)
                AddValue uMessage, vItem
            Next
        End If
    End Select
End Sub

Public Sub AddProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long

    With uProcedure
        AddLong uMessage, .CodeSize
        AddBytes uMessage, VarPtr(.Code(0)), .CodeSize * 4
        AddLong uMessage, .StatementCount
        For lIdx = 1 To .StatementCount
            AddLong uMessage, .Statements(lIdx).Position
            AddLong uMessage, .Statements(lIdx).Skip
        Next
        AddLong uMessage, .ConstantCount
        For lIdx = 0 To .ConstantCount - 1
            AddValue uMessage, .Constants(lIdx)
        Next
        AddLong uMessage, .LocalCount
        For lIdx = 0 To .LocalCount - 1
            AddText uMessage, .Locals(lIdx).Name
            AddLong uMessage, .Locals(lIdx).DataType
            AddLong uMessage, ucsVfgByRef * Abs(.Locals(lIdx).IsByRef) + ucsVfgOptional * Abs(.Locals(lIdx).IsOptional) + ucsVfgParamArray * Abs(.Locals(lIdx).IsParamArray)
            AddLong uMessage, .Locals(lIdx).Role
            AddLong uMessage, .Locals(lIdx).Statement
            AddValue uMessage, .Locals(lIdx).Value
        Next
        AddLong uMessage, .ParamCount
        AddLong uMessage, .ResultSlot
        AddLong uMessage, .MaxStack
        AddLong uMessage, Abs(.IsCDecl)
        AddLong uMessage, Abs(.IsLibrary)
    End With
End Sub

'--- the layout of a type comes from the compiler
Public Sub AddTypeInfo(uMessage As UcsMessage, uType As UcsTypeInfo)
    Dim lIdx            As Long

    With uType
        AddLong uMessage, .Kind
        AddText uMessage, .Name
        AddLong uMessage, .Size
        AddLong uMessage, .Align
        AddLong uMessage, Abs(.IsOwned)
        AddLong uMessage, .ElementType
        AddLong uMessage, .Length
        AddLong uMessage, .DimCount
        For lIdx = 0 To 2 * .DimCount - 1
            AddLong uMessage, .Bounds(lIdx)
        Next
        AddLong uMessage, .FieldCount
        For lIdx = 1 To .FieldCount
            AddText uMessage, IIf(.Fields(lIdx).IsDeleted, vbNullString, .Fields(lIdx).Name)
            AddLong uMessage, .Fields(lIdx).DataType
            AddLong uMessage, .Fields(lIdx).Offset
            AddLong uMessage, .Fields(lIdx).Level
            AddLong uMessage, .Fields(lIdx).Source
            AddLong uMessage, Abs(.Fields(lIdx).IsPublic)
        Next
        AddLong uMessage, .FirstMethod
        AddLong uMessage, .MethodCount
        For lIdx = 1 To .MethodCount
            AddText uMessage, .Methods(lIdx).Name
            AddLong uMessage, .Methods(lIdx).Kind
            AddLong uMessage, .Methods(lIdx).Procedure
            AddLong uMessage, .Methods(lIdx).Target
            AddLong uMessage, .Methods(lIdx).MemberId
            AddLong uMessage, .Methods(lIdx).Foreign
            AddLong uMessage, ucsMfgPublic * Abs(.Methods(lIdx).IsPublic) + ucsMfgDefault * Abs(.Methods(lIdx).IsDefault) + ucsMfgEnumerator * Abs(.Methods(lIdx).IsEnumerator) + ucsMfgStatus * Abs(.Methods(lIdx).HasStatus)
            If .FirstMethod <> 0 Then
                AddLong uMessage, .Methods(lIdx).ArgSize
                AddText uMessage, .Methods(lIdx).ParamNames
            End If
        Next
        AddLong uMessage, .InterfaceCount
        For lIdx = 1 To .InterfaceCount
            AddLong uMessage, .Interfaces(lIdx)
        Next
        AddLong uMessage, .BaseField
        AddLong uMessage, .ObjectField
        AddLong uMessage, .Initialize
        AddLong uMessage, .Terminate
        AddText uMessage, .ClassId
        AddText uMessage, .InterfaceId
        AddText uMessage, .ProgId
        AddLong uMessage, Abs(.IsDirect)
        AddLong uMessage, .SlotBase
        AddLong uMessage, .SlotCount
        For lIdx = 0 To .SlotCount - 1
            AddLong uMessage, .Slots(lIdx)
        Next
    End With
End Sub

Public Function ReadLong(uMessage As UcsMessage) As Long
    pvReadBytes uMessage, VarPtr(ReadLong), 4
End Function

Public Function ReadPointer(uMessage As UcsMessage) As LongPtr
    pvReadBytes uMessage, VarPtr(ReadPointer), LenB(ReadPointer)
End Function

Public Function ReadText(uMessage As UcsMessage) As String
    Dim lSize           As Long
    Dim sText           As String

    lSize = ReadLong(uMessage)
    If lSize > 0 And lSize <= (uMessage.Size - uMessage.Position) \ 2 Then
        sText = String$(lSize, 0)
        pvReadBytes uMessage, StrPtr(sText), LenB(sText)
        ReadText = sText
    ElseIf lSize = 0 Then
        ReadText = ""
    End If
End Function

Public Function ReadValue(uMessage As UcsMessage) As Variant
    Dim sngValue        As Single
    Dim dblValue        As Double
    Dim cyValue         As Currency
    Dim dValue          As Date
    Dim lLow            As Long
    Dim lKind           As Long

    lKind = ReadLong(uMessage)
    Select Case lKind
    Case vbInteger
        ReadValue = CInt(ReadLong(uMessage))
    Case vbLong
        ReadValue = ReadLong(uMessage)
    Case vbBoolean
        ReadValue = CBool(ReadLong(uMessage))
    Case vbByte
        ReadValue = CByte(ReadLong(uMessage))
    Case vbNull
        ReadValue = Null
    Case vbSingle
        pvReadBytes uMessage, VarPtr(sngValue), 4
        ReadValue = sngValue
    Case vbDouble
        pvReadBytes uMessage, VarPtr(dblValue), 8
        ReadValue = dblValue
    Case vbCurrency
        pvReadBytes uMessage, VarPtr(cyValue), 8
        ReadValue = cyValue
    Case vbDate
        pvReadBytes uMessage, VarPtr(dValue), 8
        ReadValue = dValue
    Case VT_I8
        lLow = ReadLong(uMessage)
        ReadValue = CreateWide(lLow, ReadLong(uMessage))
    Case vbString
        ReadValue = ReadText(uMessage)
    Case Is > vbArray
        ReadValue = pvReadArray(uMessage, lKind - vbArray)
    End Select
End Function

Private Function pvReadArray(uMessage As UcsMessage, ByVal lKind As Long) As Variant
    Dim lFirst          As Long
    Dim lCount          As Long
    Dim baBuffer()      As Byte
    Dim vArray          As Variant
    Dim lIdx            As Long

    lFirst = ReadLong(uMessage)
    lCount = ReadLong(uMessage)
    If lKind = vbByte Then
        ReDim baBuffer(lFirst To lFirst + lCount - 1) As Byte
        pvReadBytes uMessage, VarPtr(baBuffer(lFirst)), lCount
        pvReadArray = baBuffer
    Else
        vArray = CreateConstantArray(lKind, lFirst, lCount)
        For lIdx = lFirst To lFirst + lCount - 1
            vArray(lIdx) = ReadValue(uMessage)
        Next
        pvReadArray = vArray
    End If
End Function

Public Sub ReadProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long
    Dim lFlags          As Long

    With uProcedure
        .CodeSize = ReadLong(uMessage)
        ReDim .Code(0 To .CodeSize) As Long
        pvReadBytes uMessage, VarPtr(.Code(0)), .CodeSize * 4
        .StatementCount = ReadLong(uMessage)
        ReDim .Statements(1 To .StatementCount + 1) As UcsStatement
        For lIdx = 1 To .StatementCount
            .Statements(lIdx).Position = ReadLong(uMessage)
            .Statements(lIdx).Skip = ReadLong(uMessage)
        Next
        .ConstantCount = ReadLong(uMessage)
        ReDim .Constants(0 To .ConstantCount) As Variant
        For lIdx = 0 To .ConstantCount - 1
            .Constants(lIdx) = ReadValue(uMessage)
        Next
        .LocalCount = ReadLong(uMessage)
        ReDim .Locals(0 To .LocalCount) As UcsVariable
        For lIdx = 0 To .LocalCount - 1
            .Locals(lIdx).Name = ReadText(uMessage)
            .Locals(lIdx).DataType = ReadLong(uMessage)
            lFlags = ReadLong(uMessage)
            .Locals(lIdx).IsByRef = ((lFlags And ucsVfgByRef) <> 0)
            .Locals(lIdx).IsOptional = ((lFlags And ucsVfgOptional) <> 0)
            .Locals(lIdx).IsParamArray = ((lFlags And ucsVfgParamArray) <> 0)
            .Locals(lIdx).Role = ReadLong(uMessage)
            .Locals(lIdx).Statement = ReadLong(uMessage)
            .Locals(lIdx).Value = ReadValue(uMessage)
        Next
        .ParamCount = ReadLong(uMessage)
        .ResultSlot = ReadLong(uMessage)
        .MaxStack = ReadLong(uMessage)
        .IsCDecl = (ReadLong(uMessage) <> 0)
        .IsLibrary = (ReadLong(uMessage) <> 0)
    End With
End Sub

Public Sub ReadTypeInfo(uMessage As UcsMessage, uType As UcsTypeInfo)
    Dim lIdx            As Long
    Dim lFlags          As Long

    With uType
        .Kind = ReadLong(uMessage)
        .Name = ReadText(uMessage)
        .Size = ReadLong(uMessage)
        .Align = ReadLong(uMessage)
        .IsOwned = (ReadLong(uMessage) <> 0)
        .ElementType = ReadLong(uMessage)
        .Length = ReadLong(uMessage)
        .DimCount = ReadLong(uMessage)
        ReDim .Bounds(0 To 2 * .DimCount) As Long
        For lIdx = 0 To 2 * .DimCount - 1
            .Bounds(lIdx) = ReadLong(uMessage)
        Next
        .FieldCount = ReadLong(uMessage)
        ReDim .Fields(1 To .FieldCount + 1) As UcsFieldType
        For lIdx = 1 To .FieldCount
            .Fields(lIdx).Name = ReadText(uMessage)
            .Fields(lIdx).DataType = ReadLong(uMessage)
            .Fields(lIdx).Offset = ReadLong(uMessage)
            .Fields(lIdx).Level = ReadLong(uMessage)
            .Fields(lIdx).Source = ReadLong(uMessage)
            .Fields(lIdx).IsPublic = (ReadLong(uMessage) <> 0)
        Next
        .FirstMethod = ReadLong(uMessage)
        .MethodCount = ReadLong(uMessage)
        ReDim .Methods(1 To .MethodCount + 1) As UcsMethodType
        For lIdx = 1 To .MethodCount
            .Methods(lIdx).Name = ReadText(uMessage)
            .Methods(lIdx).Kind = ReadLong(uMessage)
            .Methods(lIdx).Procedure = ReadLong(uMessage)
            .Methods(lIdx).Target = ReadLong(uMessage)
            .Methods(lIdx).MemberId = ReadLong(uMessage)
            .Methods(lIdx).Foreign = ReadLong(uMessage)
            lFlags = ReadLong(uMessage)
            .Methods(lIdx).IsPublic = ((lFlags And ucsMfgPublic) <> 0)
            .Methods(lIdx).IsDefault = ((lFlags And ucsMfgDefault) <> 0)
            .Methods(lIdx).IsEnumerator = ((lFlags And ucsMfgEnumerator) <> 0)
            .Methods(lIdx).HasStatus = ((lFlags And ucsMfgStatus) <> 0)
            If .FirstMethod <> 0 Then
                .Methods(lIdx).ArgSize = ReadLong(uMessage)
                .Methods(lIdx).ParamNames = ReadText(uMessage)
            End If
        Next
        .InterfaceCount = ReadLong(uMessage)
        ReDim .Interfaces(1 To .InterfaceCount + 1) As Long
        For lIdx = 1 To .InterfaceCount
            .Interfaces(lIdx) = ReadLong(uMessage)
        Next
        .BaseField = ReadLong(uMessage)
        .ObjectField = ReadLong(uMessage)
        .Initialize = ReadLong(uMessage)
        .Terminate = ReadLong(uMessage)
        .ClassId = ReadText(uMessage)
        .InterfaceId = ReadText(uMessage)
        .ProgId = ReadText(uMessage)
        .IsDirect = (ReadLong(uMessage) <> 0)
        .SlotBase = ReadLong(uMessage)
        .SlotCount = ReadLong(uMessage)
        ReDim .Slots(0 To .SlotCount) As Long
        For lIdx = 0 To .SlotCount - 1
            .Slots(lIdx) = ReadLong(uMessage)
        Next
    End With
End Sub

'--- returns False when the other side is gone
Public Function SendPipeMessage(ByVal hPipe As LongPtr, uMessage As UcsMessage) As Boolean
    Dim lWritten        As Long

    If WriteFile(hPipe, VarPtr(uMessage.Size), 4, lWritten, 0) <> 0 Then
        SendPipeMessage = (WriteFile(hPipe, VarPtr(uMessage.Buffer(0)), uMessage.Size, lWritten, 0) <> 0)
    End If
End Function

Public Function ReceivePipeMessage(ByVal hPipe As LongPtr, uMessage As UcsMessage) As Boolean
    Dim lSize           As Long

    If Not pvReadPipe(hPipe, VarPtr(lSize), 4) Then
        Exit Function
    End If
    If lSize < 4 Or lSize > LNG_MAX_SIZE Then
        Exit Function
    End If
    ReDim uMessage.Buffer(0 To lSize - 1) As Byte
    uMessage.Size = lSize
    uMessage.Position = 0
    ReceivePipeMessage = pvReadPipe(hPipe, VarPtr(uMessage.Buffer(0)), lSize)
End Function

Private Function pvReadPipe(ByVal hPipe As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long) As Boolean
    Dim lRead           As Long

    Do While lSize > 0
        If ReadFile(hPipe, lpBuffer, lSize, lRead, 0) = 0 Or lRead = 0 Then
            Exit Function
        End If
        lpBuffer = lpBuffer + lRead
        lSize = lSize - lRead
    Loop
    pvReadPipe = True
End Function

'--- what is missing at the end of a message stays zero
Private Sub pvReadBytes(uMessage As UcsMessage, ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize > 0 And uMessage.Position + lSize <= uMessage.Size Then
        Call CopyMemory(lpData, VarPtr(uMessage.Buffer(uMessage.Position)), lSize)
        uMessage.Position = uMessage.Position + lSize
    End If
End Sub
