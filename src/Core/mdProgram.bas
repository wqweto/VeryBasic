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

Public Enum UcsBuiltinEnum
    ucsBltNone = 0
    ucsBltConsoleWrite
    ucsBltConsoleWriteLine
    ucsBltConsoleWriteError
    ucsBltConsoleReadLine
End Enum

'--- Role tells apart the variables without a name that belong to one statement
Public Type UcsVariable
    Name                As String
    DataType            As UcsDataTypeEnum
    IsByRef             As Boolean
    Statement           As Long
    Role                As Long
End Type

'--- Skip is set for the first statement after an Else or ElseIf on line SkipLine. It is the statement after
'--- End If, where code from above that line continues
Public Type UcsStatement
    Position            As Long
    Line                As Long
    Column              As Long
    Skip                As Long
    SkipLine            As Long
End Type

'--- slots are numbered from 0: parameters, then the result of a function, then other locals
Public Type UcsProcedure
    Name                As String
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
End Type

Public Type UcsProgram
    FileName            As String
    Procedures()        As UcsProcedure
    ProcedureCount      As Long
    Globals()           As UcsVariable
    GlobalCount         As Long
    StartProcedure      As Long
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function FindBuiltin(sModule As String, sName As String) As UcsBuiltinEnum
    Select Case LCase$(sModule & "." & sName)
    Case "console.write"
        FindBuiltin = ucsBltConsoleWrite
    Case "console.writeline"
        FindBuiltin = ucsBltConsoleWriteLine
    Case "console.writeerror"
        FindBuiltin = ucsBltConsoleWriteError
    Case "console.readline"
        FindBuiltin = ucsBltConsoleReadLine
    End Select
End Function

Public Function GetBuiltinName(ByVal eBuiltin As UcsBuiltinEnum) As String
    Select Case eBuiltin
    Case ucsBltConsoleWrite
        GetBuiltinName = "Console.Write"
    Case ucsBltConsoleWriteLine
        GetBuiltinName = "Console.WriteLine"
    Case ucsBltConsoleWriteError
        GetBuiltinName = "Console.WriteError"
    Case ucsBltConsoleReadLine
        GetBuiltinName = "Console.ReadLine"
    End Select
End Function

'--- values taken from the stack and the type of the one put there
Public Sub GetBuiltinStack(ByVal eBuiltin As UcsBuiltinEnum, lPops As Long, ePush As UcsDataTypeEnum)
    If eBuiltin = ucsBltConsoleReadLine Then
        lPops = 0
        ePush = ucsTypStr
    Else
        lPops = 1
        ePush = ucsTypNone
    End If
End Sub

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
