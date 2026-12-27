Attribute VB_Name = "mdPackage"
'=========================================================================
'
' VeryBasic
'
' A compiled program as it is kept in a built file. Written by mdBuild and
' read by the stubs
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Type UcsPackage
    Title               As String
    IsWindowed          As Boolean
    Program             As UcsProgram
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- the resource with the package
Public Const LNG_PACKAGE_RESOURCE       As Long = 1
'--- instead of a library, for functions that the linker has put in the file. Their name is a number
Public Const STR_LINKED_LIBRARY         As String = "*"
'--- the section with the data of the linked code. It starts with a header, see mdNative, then come the addresses of
'--- the functions and the data of the callbacks
Public Const STR_NATIVE_SECTION         As String = ".vebd"

Private Const LNG_PACKAGE_VERSION       As Long = 1

'=========================================================================
' Functions
'=========================================================================

Public Sub WritePackage(uMessage As UcsMessage, uPackage As UcsPackage)
    Dim lIdx            As Long

    ClearMessage uMessage
    AddLong uMessage, LNG_PACKAGE_VERSION
    AddLong uMessage, LNG_BYTECODE_FORMAT
    AddText uMessage, uPackage.Title
    AddLong uMessage, Abs(uPackage.IsWindowed)
    With uPackage.Program
        AddLong uMessage, UBound(.Files)
        For lIdx = 1 To UBound(.Files)
            AddText uMessage, .Files(lIdx)
        Next
        AddLong uMessage, UBound(.Types)
        For lIdx = LNG_TYPE_FIRST To UBound(.Types)
            AddTypeInfo uMessage, .Types(lIdx)
        Next
        AddLong uMessage, .GlobalCount
        For lIdx = 0 To .GlobalCount - 1
            AddLong uMessage, .Globals(lIdx).DataType
        Next
        AddLong uMessage, .ProcedureCount
        For lIdx = 1 To .ProcedureCount
            pvAddProcedure uMessage, .Procedures(lIdx)
        Next
        AddLong uMessage, .StartProcedure
    End With
End Sub

'--- False if it was made by another version
Public Function ReadPackage(uMessage As UcsMessage, uPackage As UcsPackage) As Boolean
    Dim lIdx            As Long
    Dim lCount          As Long

    If ReadLong(uMessage) <> LNG_PACKAGE_VERSION Then
        Exit Function
    ElseIf ReadLong(uMessage) <> LNG_BYTECODE_FORMAT Then
        Exit Function
    End If
    uPackage.Title = ReadText(uMessage)
    uPackage.IsWindowed = (ReadLong(uMessage) <> 0)
    With uPackage.Program
        lCount = ReadLong(uMessage)
        ReDim .Files(1 To lCount) As String
        For lIdx = 1 To lCount
            .Files(lIdx) = ReadText(uMessage)
        Next
        lCount = ReadLong(uMessage)
        ReDim .Types(LNG_TYPE_FIRST To lCount) As UcsTypeInfo
        For lIdx = LNG_TYPE_FIRST To lCount
            ReadTypeInfo uMessage, .Types(lIdx)
        Next
        .GlobalCount = ReadLong(uMessage)
        ReDim .Globals(0 To .GlobalCount) As UcsVariable
        For lIdx = 0 To .GlobalCount - 1
            .Globals(lIdx).DataType = ReadLong(uMessage)
        Next
        .ProcedureCount = ReadLong(uMessage)
        ReDim .Procedures(1 To .ProcedureCount + 1) As UcsProcedure
        For lIdx = 1 To .ProcedureCount
            pvReadProcedure uMessage, .Procedures(lIdx)
        Next
        .StartProcedure = ReadLong(uMessage)
    End With
    ReadPackage = True
End Function

'--- a procedure and the places of its statements in the source, for error messages
Private Sub pvAddProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long

    AddProcedure uMessage, uProcedure
    AddLong uMessage, uProcedure.File
    For lIdx = 1 To uProcedure.StatementCount
        AddLong uMessage, uProcedure.Statements(lIdx).Line
        AddLong uMessage, uProcedure.Statements(lIdx).Column
    Next
End Sub

Private Sub pvReadProcedure(uMessage As UcsMessage, uProcedure As UcsProcedure)
    Dim lIdx            As Long

    ReadProcedure uMessage, uProcedure
    uProcedure.File = ReadLong(uMessage)
    For lIdx = 1 To uProcedure.StatementCount
        uProcedure.Statements(lIdx).Line = ReadLong(uMessage)
        uProcedure.Statements(lIdx).Column = ReadLong(uMessage)
    Next
End Sub
