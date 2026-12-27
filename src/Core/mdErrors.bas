Attribute VB_Name = "mdErrors"
'=========================================================================
'
' VeryBasic
'
' Error numbers and texts, list of compile errors
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsErrorEnum
    ucsErrNone = 0
    '--- run-time errors, numbered as in VB6
    ucsErrInvalidCall = 5
    ucsErrOverflow = 6
    ucsErrDivisionByZero = 11
    ucsErrTypeMismatch = 13
    ucsErrOutOfStack = 28
    ucsErrPastEndOfFile = 62
    ucsErrLoopNotStarted = 92
    '--- compile errors
    ucsErrInvalidCharacter = 1001
    ucsErrExpected = 1002
    ucsErrUnexpected = 1003
    ucsErrOpenString = 1004
    ucsErrInvalidNumber = 1005
    ucsErrInvalidDate = 1006
    ucsErrNotSupported = 1007
    ucsErrNotDeclared = 1010
    ucsErrAlreadyDeclared = 1011
    ucsErrMissingType = 1012
    ucsErrUnknownType = 1013
    ucsErrArgumentCount = 1014
    ucsErrByRefType = 1015
    ucsErrNotVariable = 1016
    ucsErrNotProcedure = 1017
    ucsErrNoValue = 1018
    ucsErrNotConstant = 1019
    ucsErrConstantFailed = 1020
    ucsErrExitOutside = 1021
    ucsErrNotClosed = 1022
    ucsErrNoMain = 1023
    ucsErrMainAndCode = 1024
    ucsErrNextVariable = 1025
    ucsErrLoopVariable = 1026
    ucsErrMainArguments = 1027
    ucsErrCannotRead = 1028
End Enum

Public Type UcsDiagnostic
    Number              As UcsErrorEnum
    Line                As Long
    Column              As Long
    Text                As String
End Type

Public Type UcsDiagnostics
    Count               As Long
    Items()             As UcsDiagnostic
End Type

'=========================================================================
' Functions
'=========================================================================

Public Function GetErrorText(ByVal eNumber As UcsErrorEnum) As String
    Select Case eNumber
    Case ucsErrInvalidCall
        GetErrorText = "Invalid procedure call or argument"
    Case ucsErrOverflow
        GetErrorText = "Overflow"
    Case ucsErrDivisionByZero
        GetErrorText = "Division by zero"
    Case ucsErrTypeMismatch
        GetErrorText = "Type mismatch"
    Case ucsErrOutOfStack
        GetErrorText = "Out of stack space"
    Case ucsErrPastEndOfFile
        GetErrorText = "Input past end of file"
    Case ucsErrLoopNotStarted
        GetErrorText = "For loop not initialized"
    Case ucsErrInvalidCharacter
        GetErrorText = "Invalid character '%1'"
    Case ucsErrExpected
        GetErrorText = "Expected: %1"
    Case ucsErrUnexpected
        GetErrorText = "Unexpected '%1'"
    Case ucsErrOpenString
        GetErrorText = "Closing quote is missing"
    Case ucsErrInvalidNumber
        GetErrorText = "Number '%1' is invalid or out of range"
    Case ucsErrInvalidDate
        GetErrorText = "Invalid date '%1'"
    Case ucsErrNotSupported
        GetErrorText = "'%1' is not supported yet"
    Case ucsErrNotDeclared
        GetErrorText = "'%1' is not declared"
    Case ucsErrAlreadyDeclared
        GetErrorText = "'%1' is already declared"
    Case ucsErrMissingType
        GetErrorText = "Type of '%1' is missing, add As"
    Case ucsErrUnknownType
        GetErrorText = "Unknown type '%1'"
    Case ucsErrArgumentCount
        GetErrorText = "Wrong number of arguments for '%1'"
    Case ucsErrByRefType
        GetErrorText = "ByRef argument type mismatch, '%1' expected"
    Case ucsErrNotVariable
        GetErrorText = "'%1' is not a variable"
    Case ucsErrNotProcedure
        GetErrorText = "'%1' is not a procedure"
    Case ucsErrNoValue
        GetErrorText = "'%1' does not return a value"
    Case ucsErrNotConstant
        GetErrorText = "Constant expression required"
    Case ucsErrConstantFailed
        GetErrorText = "Constant expression failed: %1"
    Case ucsErrExitOutside
        GetErrorText = "'%1' is outside of its block"
    Case ucsErrNotClosed
        GetErrorText = "'%1' is missing"
    Case ucsErrNoMain
        GetErrorText = "The program has no Main"
    Case ucsErrMainAndCode
        GetErrorText = "Code outside procedures cannot be combined with Main"
    Case ucsErrNextVariable
        GetErrorText = "Next does not match For, '%1' expected"
    Case ucsErrLoopVariable
        GetErrorText = "For needs a numeric variable"
    Case ucsErrMainArguments
        GetErrorText = "Main cannot have parameters and can only return Long"
    Case ucsErrCannotRead
        GetErrorText = "Cannot read '%1'"
    End Select
End Function

Public Sub AddDiagnostic(uDiags As UcsDiagnostics, ByVal eNumber As UcsErrorEnum, ByVal lLine As Long, ByVal lColumn As Long, Optional Param As String)
    If uDiags.Count = 0 Then
        ReDim uDiags.Items(1 To 16) As UcsDiagnostic
    ElseIf uDiags.Count = UBound(uDiags.Items) Then
        ReDim Preserve uDiags.Items(1 To 2 * uDiags.Count) As UcsDiagnostic
    End If
    uDiags.Count = uDiags.Count + 1
    With uDiags.Items(uDiags.Count)
        .Number = eNumber
        .Line = lLine
        .Column = lColumn
        .Text = Replace(GetErrorText(eNumber), "%1", Param)
    End With
End Sub

'--- by line and column, equal places keep their order
Public Sub SortDiagnostics(uDiags As UcsDiagnostics)
    Dim lIdx            As Long
    Dim uItem           As UcsDiagnostic
    Dim lJdx            As Long

    For lIdx = 2 To uDiags.Count
        uItem = uDiags.Items(lIdx)
        lJdx = lIdx - 1
        Do While lJdx > 0
            If uDiags.Items(lJdx).Line < uItem.Line Or (uDiags.Items(lJdx).Line = uItem.Line And uDiags.Items(lJdx).Column <= uItem.Column) Then
                Exit Do
            End If
            uDiags.Items(lJdx + 1) = uDiags.Items(lJdx)
            lJdx = lJdx - 1
        Loop
        uDiags.Items(lJdx + 1) = uItem
    Next
End Sub

Public Function FormatError(sFile As String, ByVal lLine As Long, ByVal lColumn As Long, ByVal eNumber As UcsErrorEnum, sText As String) As String
    FormatError = sFile & "(" & lLine & "," & lColumn & "): error " & eNumber & ": " & sText
End Function
