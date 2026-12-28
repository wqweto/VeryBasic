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

'--- a class of a DLL that other programs can use. Each method in its interface has a number for COM in Members, which
'--- only the type library needs, the number of the method or field in Targets, and what it does with it in Kinds
Public Type UcsSharedClassType
    DataType            As UcsDataTypeEnum
    Name                As String
    ClassId             As String
    InterfaceId         As String
    IsCreatable         As Boolean
    Members()           As Long
    Targets()           As Long
    Kinds()             As UcsMemberEnum
    MemberCount         As Long
End Type

'--- LibraryName and what follows it are for a DLL
Public Type UcsPackage
    Title               As String
    IsWindowed          As Boolean
    Program             As UcsProgram
    LibraryName         As String
    LibraryId           As String
    Classes()           As UcsSharedClassType
    ClassCount          As Long
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- the resource with the package, its type has a name of its own
Public Const STR_PACKAGE_TYPE           As String = "VERYBASIC"
Public Const LNG_PACKAGE_RESOURCE       As Long = 1
'--- instead of a library, for functions that the linker has put in the file. Their name is a number
Public Const STR_LINKED_LIBRARY         As String = "*"
'--- the section with the data of the linked code. It starts with a header, see mdNative, then come the addresses of
'--- the functions and the data of the callbacks
Public Const STR_NATIVE_SECTION         As String = ".vebd"

'--- the first number of a member that is a field, methods come before it
Public Const LNG_FIELD_ID               As Long = &H10000

Private Const LNG_PACKAGE_VERSION       As Long = 2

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
    AddText uMessage, uPackage.LibraryName
    AddText uMessage, uPackage.LibraryId
    AddLong uMessage, uPackage.ClassCount
    For lIdx = 1 To uPackage.ClassCount
        pvAddClass uMessage, uPackage.Classes(lIdx)
    Next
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
    uPackage.LibraryName = ReadText(uMessage)
    uPackage.LibraryId = ReadText(uMessage)
    uPackage.ClassCount = ReadLong(uMessage)
    ReDim uPackage.Classes(0 To uPackage.ClassCount) As UcsSharedClassType
    For lIdx = 1 To uPackage.ClassCount
        pvReadClass uMessage, uPackage.Classes(lIdx)
    Next
    ReadPackage = True
End Function

'--- its number among the classes that other programs can use, 0 if it is not there
Public Function FindSharedClass(uPackage As UcsPackage, ByVal eType As UcsDataTypeEnum) As Long
    Dim lIdx            As Long

    For lIdx = 1 To uPackage.ClassCount
        If uPackage.Classes(lIdx).DataType = eType Then
            FindSharedClass = lIdx
            Exit For
        End If
    Next
End Function

'--- a procedure without code that has the name, the parameters without Me, and the result of a method or a field
Public Sub GetSharedMember(uPackage As UcsPackage, ByVal lClass As Long, ByVal lSlot As Long, uMember As UcsProcedure)
    Dim eType           As UcsDataTypeEnum
    Dim lTarget         As Long
    Dim uField          As UcsFieldType
    Dim lProcedure      As Long
    Dim lIdx            As Long

    eType = uPackage.Classes(lClass).DataType
    lTarget = uPackage.Classes(lClass).Targets(lSlot)
    uMember.ParamCount = 0
    uMember.ResultSlot = -1
    If lTarget > LNG_FIELD_ID Then
        uField = uPackage.Program.Types(eType).Fields(lTarget - LNG_FIELD_ID)
        uMember.Name = uField.Name
        ReDim uMember.Locals(0 To 0) As UcsVariable
        uMember.Locals(0).DataType = uField.DataType
        If uPackage.Classes(lClass).Kinds(lSlot) = ucsMbrGet Then
            uMember.ResultSlot = 0
        Else
            uMember.ParamCount = 1
        End If
        Exit Sub
    End If
    uMember.Name = uPackage.Program.Types(eType).Methods(lTarget).Name
    lProcedure = uPackage.Program.Types(eType).Methods(lTarget).Procedure
    With uPackage.Program.Procedures(lProcedure)
        uMember.ParamCount = .ParamCount - 1
        ReDim uMember.Locals(0 To uMember.ParamCount) As UcsVariable
        For lIdx = 0 To uMember.ParamCount - 1
            uMember.Locals(lIdx) = .Locals(lIdx + 1)
        Next
        If .ResultSlot >= 0 Then
            uMember.ResultSlot = uMember.ParamCount
            uMember.Locals(uMember.ParamCount).DataType = .Locals(.ResultSlot).DataType
        End If
    End With
End Sub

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

Private Sub pvAddClass(uMessage As UcsMessage, uClass As UcsSharedClassType)
    Dim lIdx            As Long

    AddLong uMessage, uClass.DataType
    AddText uMessage, uClass.Name
    AddText uMessage, uClass.ClassId
    AddText uMessage, uClass.InterfaceId
    AddLong uMessage, Abs(uClass.IsCreatable)
    AddLong uMessage, uClass.MemberCount
    For lIdx = 0 To uClass.MemberCount - 1
        AddLong uMessage, uClass.Targets(lIdx)
        AddLong uMessage, uClass.Kinds(lIdx)
    Next
End Sub

Private Sub pvReadClass(uMessage As UcsMessage, uClass As UcsSharedClassType)
    Dim lIdx            As Long

    uClass.DataType = ReadLong(uMessage)
    uClass.Name = ReadText(uMessage)
    uClass.ClassId = ReadText(uMessage)
    uClass.InterfaceId = ReadText(uMessage)
    uClass.IsCreatable = (ReadLong(uMessage) <> 0)
    uClass.MemberCount = ReadLong(uMessage)
    ReDim uClass.Targets(0 To uClass.MemberCount) As Long
    ReDim uClass.Kinds(0 To uClass.MemberCount) As UcsMemberEnum
    For lIdx = 0 To uClass.MemberCount - 1
        uClass.Targets(lIdx) = ReadLong(uMessage)
        uClass.Kinds(lIdx) = ReadLong(uMessage)
    Next
End Sub
