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
    '--- from the program
    ucsMsgHello = 101
    ucsMsgStopped
    ucsMsgEnded
    ucsMsgValues
    ucsMsgEvaluated
End Enum

Public Type UcsMessage
    Buffer()            As Byte
    Size                As Long
    Position            As Long
End Type

'=========================================================================
' API
'=========================================================================

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As Long)
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_PROTOCOL_VERSION       As Long = 2

Private Const LNG_MAX_SIZE              As Long = 268435456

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

Public Sub AddLong(uMessage As UcsMessage, ByVal lValue As Long)
    pvAddBytes uMessage, VarPtr(lValue), 4
End Sub

Public Sub AddText(uMessage As UcsMessage, sValue As String)
    AddLong uMessage, Len(sValue)
    pvAddBytes uMessage, StrPtr(sValue), LenB(sValue)
End Sub

Public Sub AddMessage(uMessage As UcsMessage, uPart As UcsMessage)
    pvAddBytes uMessage, VarPtr(uPart.Buffer(0)), uPart.Size
End Sub

'--- numbers of up to 4 bytes are never in the constant table
Public Sub AddValue(uMessage As UcsMessage, vValue As Variant)
    AddLong uMessage, VarType(vValue)
    Select Case VarType(vValue)
    Case vbSingle
        pvAddBytes uMessage, VarPtr(vValue) + 8, 4
    Case vbDouble, vbCurrency, vbDate
        pvAddBytes uMessage, VarPtr(vValue) + 8, 8
    Case vbString
        AddText uMessage, CStr(vValue)
    End Select
End Sub

Public Sub AddProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long

    With uProcedure
        AddLong uMessage, .CodeSize
        pvAddBytes uMessage, VarPtr(.Code(0)), .CodeSize * 4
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
            AddLong uMessage, .Locals(lIdx).DataType
            AddLong uMessage, Abs(.Locals(lIdx).IsByRef)
        Next
        AddLong uMessage, .ParamCount
        AddLong uMessage, .ResultSlot
        AddLong uMessage, .MaxStack
    End With
End Sub

Public Function ReadLong(uMessage As UcsMessage) As Long
    pvReadBytes uMessage, VarPtr(ReadLong), 4
End Function

Public Function ReadText(uMessage As UcsMessage) As String
    Dim lSize           As Long
    Dim sText           As String

    lSize = ReadLong(uMessage)
    If lSize > 0 And lSize <= (uMessage.Size - uMessage.Position) \ 2 Then
        sText = String$(lSize, 0)
        pvReadBytes uMessage, StrPtr(sText), LenB(sText)
        ReadText = sText
    End If
End Function

Public Function ReadValue(uMessage As UcsMessage) As Variant
    Dim sngValue        As Single
    Dim dblValue        As Double
    Dim cyValue         As Currency
    Dim dValue          As Date

    Select Case ReadLong(uMessage)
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
    Case vbString
        ReadValue = ReadText(uMessage)
    End Select
End Function

Public Sub ReadProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long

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
            .Locals(lIdx).DataType = ReadLong(uMessage)
            .Locals(lIdx).IsByRef = (ReadLong(uMessage) <> 0)
        Next
        .ParamCount = ReadLong(uMessage)
        .ResultSlot = ReadLong(uMessage)
        .MaxStack = ReadLong(uMessage)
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

Private Sub pvAddBytes(uMessage As UcsMessage, ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize <= 0 Then
        Exit Sub
    End If
    If uMessage.Size + lSize > UBound(uMessage.Buffer) + 1 Then
        ReDim Preserve uMessage.Buffer(0 To 2 * (uMessage.Size + lSize) - 1) As Byte
    End If
    Call CopyMemory(VarPtr(uMessage.Buffer(uMessage.Size)), lpData, lSize)
    uMessage.Size = uMessage.Size + lSize
End Sub

'--- what is missing at the end of a message stays zero
Private Sub pvReadBytes(uMessage As UcsMessage, ByVal lpData As LongPtr, ByVal lSize As Long)
    If lSize > 0 And uMessage.Position + lSize <= uMessage.Size Then
        Call CopyMemory(lpData, VarPtr(uMessage.Buffer(uMessage.Position)), lSize)
        uMessage.Position = uMessage.Position + lSize
    End If
End Sub
