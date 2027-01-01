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
    ucsErrReturnWithoutGoSub = 3
    ucsErrInvalidCall = 5
    ucsErrOverflow = 6
    ucsErrOutOfMemory = 7
    ucsErrSubscript = 9
    ucsErrArrayLocked = 10
    ucsErrDivisionByZero = 11
    ucsErrTypeMismatch = 13
    ucsErrOutOfStringSpace = 14
    ucsErrTooComplex = 16
    ucsErrCannotPerform = 17
    ucsErrUserInterrupt = 18
    ucsErrResumeWithoutError = 20
    ucsErrOutOfStack = 28
    ucsErrNotDefinedCall = 35
    ucsErrTooManyClients = 47
    ucsErrLoadingLibrary = 48
    ucsErrBadConvention = 49
    ucsErrOtherThread = 51
    ucsErrBadFile = 52
    ucsErrFileNotFound = 53
    ucsErrBadFileMode = 54
    ucsErrFileOpen = 55
    ucsErrDevice = 57
    ucsErrFileExists = 58
    ucsErrBadLength = 59
    ucsErrDiskFull = 61
    ucsErrPastEndOfFile = 62
    ucsErrBadRecord = 63
    ucsErrTooManyFiles = 67
    ucsErrNoDevice = 68
    ucsErrPermissionDenied = 70
    ucsErrDiskNotReady = 71
    ucsErrOtherDrive = 74
    ucsErrPathAccess = 75
    ucsErrPathNotFound = 76
    ucsErrObjectNotSet = 91
    ucsErrLoopNotStarted = 92
    ucsErrInvalidPattern = 93
    ucsErrInvalidNull = 94
    ucsErrFriendCall = 97
    ucsErrAborted = 287
    ucsErrBadResource = 325
    ucsErrNoResource = 326
    ucsErrNoElement = 340
    ucsErrBadElementIndex = 341
    ucsErrAlreadyLoaded = 360
    ucsErrCannotUnload = 362
    ucsErrInvalidValue = 380
    ucsErrObjectRequired = 424
    ucsErrCannotCreate = 429
    ucsErrNoInterface = 430
    ucsErrNoClassFile = 432
    ucsErrNoMember = 438
    ucsErrAutomation = 440
    ucsErrNoDefaultValue = 443
    ucsErrNoAction = 445
    ucsErrNoNamedArguments = 446
    ucsErrNoLocale = 447
    ucsErrNoSuchNamed = 448
    ucsErrNotOptional = 449
    ucsErrWrongArguments = 450
    ucsErrNoObjectResult = 451
    ucsErrNoEntryPoint = 453
    ucsErrKeyExists = 457
    ucsErrInvalidVariable = 458
    ucsErrNoEventSource = 459
    ucsErrMissingField = 461
    ucsErrNoServer = 462
    ucsErrInvalidPicture = 481
    ucsErrInvalidPictureType = 485
    ucsErrAssertion = 1000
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
    ucsErrNoLabel = 1029
    ucsErrNoSuchArgument = 1030
    ucsErrWrongType = 1031
    ucsErrNoField = 1032
    ucsErrOutsideWith = 1033
    ucsErrRecursiveType = 1034
    ucsErrOutsideClass = 1035
    ucsErrAmbiguousName = 1036
    ucsErrNotArray = 1037
    ucsErrMissingBounds = 1038
    ucsErrReadOnly = 1039
    ucsErrMustBeByRef = 1040
    ucsErrCodeInImport = 1041
    ucsErrNotLinked = 1043
    ucsErrNoLibrary = 1044
    ucsErrNoEvents = 1045
    ucsErrWrongHandler = 1046
    ucsErrNoEvent = 1047
    ucsErrNotImplemented = 1048
    ucsErrNoEnd = 1049
    ucsErrNoResourceFile = 1050
    ucsErrNoClassPart = 1051
    ucsErrNoPictureFile = 1052
    ucsErrOnlyResources = 1053
    ucsErrNotCompressed = 1054
    ucsErrOtherProject = 1055
    ucsErrOnlyX64 = 1056
    ucsWrnFirst = 2000
    ucsWrnAnsiFunction = 2001
    ucsWrnConvention = 2002
    ucsWrnCallbackText = 2003
    ucsWrnAttribute = 2004
    ucsWrnStatement = 2005
    ucsWrnPointer = 2006
    ucsWrnResource = 2007
    ucsWrnReadOnly = 2008
    ucsWrnNoDefault = 2009
    ucsWrnSameResource = 2010
    ucsWrnFails = 2011
    '--- not errors of the program: it ends, and objects wait to be released
    ucsErrEnded = 9998
    ucsErrPending = 9999
End Enum

'--- File is the number of the source file in the program
Public Type UcsDiagnostic
    Number              As UcsErrorEnum
    File                As Long
    Line                As Long
    Column              As Long
    Text                As String
End Type

Public Type UcsDiagnostics
    Count               As Long
    Items()             As UcsDiagnostic
End Type

'--- what the program sees as Err and Erl. IsRaised is set when Err.Raise has already filled it
Public Type UcsErrorState
    Number              As Long
    Source              As String
    Description         As String
    HelpFile            As String
    HelpContext         As Long
    LastDllError        As Long
    Line                As Long
    IsRaised            As Boolean
End Type

'=========================================================================
' API
'=========================================================================

'--- for FormatMessage
Private Const FORMAT_MESSAGE_MAX_WIDTH_MASK As Long = &HFF
Private Const FORMAT_MESSAGE_IGNORE_INSERTS As Long = &H200
Private Const FORMAT_MESSAGE_FROM_SYSTEM    As Long = &H1000

Private Declare Function FormatMessage Lib "kernel32" Alias "FormatMessageW" (ByVal dwFlags As Long, ByVal lpSource As LongPtr, ByVal dwMessageId As Long, ByVal dwLanguageId As Long, ByVal lpBuffer As LongPtr, ByVal nSize As Long, ByVal lpArguments As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_FACILITY_VB            As Long = &H800A0000
Public Const LNG_FACILITY_MASK          As Long = &HFFFF0000
Public Const LNG_MAX_ERROR              As Long = &HFFFF&

Public g_uErr                       As UcsErrorState

'=========================================================================
' Functions
'=========================================================================

Public Function GetErrorText(ByVal eNumber As UcsErrorEnum) As String
    Select Case eNumber
    Case ucsErrAssertion
        GetErrorText = "Debug.Assert found False"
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
    Case ucsErrNoLabel
        GetErrorText = "Label '%1' is not defined"
    Case ucsErrNoSuchArgument
        GetErrorText = "There is no parameter '%1'"
    Case ucsErrWrongType
        GetErrorText = "Type mismatch, '%1' expected"
    Case ucsErrNoField
        GetErrorText = "There is no member '%1'"
    Case ucsErrOutsideWith
        GetErrorText = "A reference that starts with a dot is outside of With"
    Case ucsErrRecursiveType
        GetErrorText = "Type '%1' contains itself"
    Case ucsErrOutsideClass
        GetErrorText = "'%1' is valid only in a class"
    Case ucsErrAmbiguousName
        GetErrorText = "'%1' is declared in more than one file, add the name of the file in front"
    Case ucsErrNotArray
        GetErrorText = "'%1' is not an array"
    Case ucsErrMissingBounds
        GetErrorText = "'%1' has a fixed size"
    Case ucsErrReadOnly
        GetErrorText = "'%1' cannot be assigned"
    Case ucsErrMustBeByRef
        GetErrorText = "'%1' must be ByRef"
    Case ucsErrCodeInImport
        GetErrorText = "An imported file cannot have code outside procedures"
    Case ucsErrNotLinked
        GetErrorText = "Cannot link %1"
    Case ucsErrNoEnd
        GetErrorText = "End cannot be used in a DLL"
    Case ucsErrNoResourceFile
        GetErrorText = "'%1' is not a 32-bit resource file"
    Case ucsErrNoClassPart
        GetErrorText = "There is no class '%1' in this file or in a file that imports it"
    Case ucsErrNoPictureFile
        GetErrorText = "'%1' does not have a picture of this type"
    Case ucsErrOtherProject
        GetErrorText = "'%1' is already a file of a project and cannot start another one"
    Case ucsErrOnlyX64
        GetErrorText = "%1 needs a program for 64-bit Windows, use --x64"
    Case ucsErrOnlyResources
        GetErrorText = "Only attributes of Res can be in a file with resources"
    Case ucsErrNotCompressed
        GetErrorText = "Cannot compress %1"
    Case ucsErrNoLibrary
        GetErrorText = "Type library '%1' is not found"
    Case ucsErrNoEvents
        GetErrorText = "'%1' has no events"
    Case ucsErrWrongHandler
        GetErrorText = "The parameters of '%1' do not match what it stands for"
    Case ucsErrNoEvent
        GetErrorText = "There is no event '%1' in this class"
    Case ucsErrNotImplemented
        GetErrorText = "Procedure '%1' is missing"
    Case ucsWrnAnsiFunction
        GetErrorText = "'%1' takes ANSI text but gets Unicode. Use the function that ends in W or Declare Ansi"
    Case ucsWrnConvention
        GetErrorText = "'%1' is passed to a function with the other calling convention"
    Case ucsWrnCallbackText
        GetErrorText = "'%1' has a String parameter. Code outside the program passes the address of its text, which is a LongPtr"
    Case ucsWrnAttribute
        GetErrorText = "Attribute '%1' is not known"
    Case ucsWrnStatement
        GetErrorText = "'%1' is the statement here, write [%1] for the procedure"
    Case ucsWrnPointer
        GetErrorText = "A LongPtr has 64 bits in an x64 program, too many for %1"
    Case ucsWrnReadOnly
        GetErrorText = "'%1' cannot be assigned, this will be error 438 when the program runs"
    Case ucsWrnSameResource
        GetErrorText = "Other resources come before some of this file, which have the same type and number: %1"
    Case ucsWrnFails
        GetErrorText = "VB6 accepts this, but it is an error when the program runs: %1"
    Case ucsWrnNoDefault
        GetErrorText = "An object of class '%1' has no value, this will be an error when the program runs. Objects are assigned with Set"
    Case ucsWrnResource
        GetErrorText = "'%1' does nothing here, it belongs in a file for veb res"
    Case Else
        GetErrorText = pvGetRunTimeText(eNumber)
    End Select
End Function

'--- the texts of VB6
Private Function pvGetRunTimeText(ByVal lNumber As Long) As String
    Select Case lNumber
    Case ucsErrNone
        pvGetRunTimeText = vbNullString
    Case ucsErrReturnWithoutGoSub
        pvGetRunTimeText = "Return without GoSub"
    Case ucsErrInvalidCall
        pvGetRunTimeText = "Invalid procedure call or argument"
    Case ucsErrOverflow
        pvGetRunTimeText = "Overflow"
    Case ucsErrOutOfMemory
        pvGetRunTimeText = "Out of memory"
    Case ucsErrSubscript
        pvGetRunTimeText = "Subscript out of range"
    Case ucsErrArrayLocked
        pvGetRunTimeText = "This array is fixed or temporarily locked"
    Case ucsErrDivisionByZero
        pvGetRunTimeText = "Division by zero"
    Case ucsErrTypeMismatch
        pvGetRunTimeText = "Type mismatch"
    Case ucsErrOutOfStringSpace
        pvGetRunTimeText = "Out of string space"
    Case ucsErrTooComplex
        pvGetRunTimeText = "Expression too complex"
    Case ucsErrCannotPerform
        pvGetRunTimeText = "Can't perform requested operation"
    Case ucsErrUserInterrupt
        pvGetRunTimeText = "User interrupt occurred"
    Case ucsErrResumeWithoutError
        pvGetRunTimeText = "Resume without error"
    Case ucsErrOutOfStack
        pvGetRunTimeText = "Out of stack space"
    Case ucsErrNotDefinedCall
        pvGetRunTimeText = "Sub or Function not defined"
    Case ucsErrTooManyClients
        pvGetRunTimeText = "Too many DLL application clients"
    Case ucsErrLoadingLibrary
        pvGetRunTimeText = "Error in loading DLL"
    Case ucsErrBadConvention
        pvGetRunTimeText = "Bad DLL calling convention"
    Case ucsErrOtherThread
        pvGetRunTimeText = "A callback was called on another thread"
    Case ucsErrBadFile
        pvGetRunTimeText = "Bad file name or number"
    Case ucsErrFileNotFound
        pvGetRunTimeText = "File not found"
    Case ucsErrBadFileMode
        pvGetRunTimeText = "Bad file mode"
    Case ucsErrFileOpen
        pvGetRunTimeText = "File already open"
    Case ucsErrDevice
        pvGetRunTimeText = "Device I/O error"
    Case ucsErrFileExists
        pvGetRunTimeText = "File already exists"
    Case ucsErrBadLength
        pvGetRunTimeText = "Bad record length"
    Case ucsErrDiskFull
        pvGetRunTimeText = "Disk full"
    Case ucsErrPastEndOfFile
        pvGetRunTimeText = "Input past end of file"
    Case ucsErrBadRecord
        pvGetRunTimeText = "Bad record number"
    Case ucsErrTooManyFiles
        pvGetRunTimeText = "Too many files"
    Case ucsErrNoDevice
        pvGetRunTimeText = "Device unavailable"
    Case ucsErrPermissionDenied
        pvGetRunTimeText = "Permission denied"
    Case ucsErrDiskNotReady
        pvGetRunTimeText = "Disk not ready"
    Case ucsErrOtherDrive
        pvGetRunTimeText = "Can't rename with different drive"
    Case ucsErrPathAccess
        pvGetRunTimeText = "Path/File access error"
    Case ucsErrPathNotFound
        pvGetRunTimeText = "Path not found"
    Case ucsErrObjectNotSet
        pvGetRunTimeText = "Object variable or With block variable not set"
    Case ucsErrLoopNotStarted
        pvGetRunTimeText = "For loop not initialized"
    Case ucsErrInvalidPattern
        pvGetRunTimeText = "Invalid pattern string"
    Case ucsErrInvalidNull
        pvGetRunTimeText = "Invalid use of Null"
    Case ucsErrFriendCall
        pvGetRunTimeText = "Can not call friend procedure on an object which is not an instance of the defining class"
    Case ucsErrBadResource
        pvGetRunTimeText = "Invalid format in resource file"
    Case ucsErrNoResource
        pvGetRunTimeText = "Resource with identifier '%1' not found"
    Case ucsErrNoElement
        pvGetRunTimeText = "Control array element doesn't exist"
    Case ucsErrBadElementIndex
        pvGetRunTimeText = "Invalid control array index"
    Case ucsErrAlreadyLoaded
        pvGetRunTimeText = "Object already loaded"
    Case ucsErrCannotUnload
        pvGetRunTimeText = "Can't unload controls created at design time"
    Case ucsErrInvalidValue
        pvGetRunTimeText = "Invalid property value"
    Case ucsErrObjectRequired
        pvGetRunTimeText = "Object required"
    Case ucsErrCannotCreate
        pvGetRunTimeText = "ActiveX component can't create object"
    Case ucsErrNoInterface
        pvGetRunTimeText = "Class does not support Automation or does not support expected interface"
    Case ucsErrNoClassFile
        pvGetRunTimeText = "File name or class name not found during Automation operation"
    Case ucsErrNoMember
        pvGetRunTimeText = "Object doesn't support this property or method"
    Case ucsErrAutomation
        pvGetRunTimeText = "Automation error"
    Case ucsErrNoDefaultValue
        pvGetRunTimeText = "Automation object does not have a default value"
    Case ucsErrNoAction
        pvGetRunTimeText = "Object doesn't support this action"
    Case ucsErrNoNamedArguments
        pvGetRunTimeText = "Object doesn't support named arguments"
    Case ucsErrNoLocale
        pvGetRunTimeText = "Object doesn't support current locale setting"
    Case ucsErrNoSuchNamed
        pvGetRunTimeText = "Named argument not found"
    Case ucsErrNotOptional
        pvGetRunTimeText = "Argument not optional"
    Case ucsErrWrongArguments
        pvGetRunTimeText = "Wrong number of arguments or invalid property assignment"
    Case ucsErrNoObjectResult
        pvGetRunTimeText = "Property let procedure not defined and property get procedure did not return an object"
    Case ucsErrNoEntryPoint
        pvGetRunTimeText = "Can't find DLL entry point %1 in %2"
    Case ucsErrKeyExists
        pvGetRunTimeText = "This key is already associated with an element of this collection"
    Case ucsErrInvalidVariable
        pvGetRunTimeText = "Variable uses an Automation type not supported in Visual Basic"
    Case ucsErrNoEventSource
        pvGetRunTimeText = "Object or class does not support the set of events"
    Case ucsErrMissingField
        pvGetRunTimeText = "Method or data member not found"
    Case ucsErrNoServer
        pvGetRunTimeText = "The remote server machine does not exist or is unavailable"
    Case ucsErrInvalidPicture
        pvGetRunTimeText = "Invalid picture"
    Case ucsErrInvalidPictureType
        pvGetRunTimeText = "Invalid picture type"
    Case Is < 0
        pvGetRunTimeText = pvGetSystemText(lNumber)
    Case Else
        pvGetRunTimeText = "Application-defined or object-defined error"
    End Select
End Function

'--- an HRESULT that is not an error of VB6
Private Function pvGetSystemText(ByVal lNumber As Long) As String
    Dim sText           As String

    sText = String$(1024, 0)
    sText = Left$(sText, FormatMessage(FORMAT_MESSAGE_FROM_SYSTEM Or FORMAT_MESSAGE_IGNORE_INSERTS Or FORMAT_MESSAGE_MAX_WIDTH_MASK, 0, lNumber, 0, StrPtr(sText), Len(sText), 0))
    pvGetSystemText = "Automation error"
    If LenB(sText) <> 0 Then
        pvGetSystemText = pvGetSystemText & vbCrLf & sText
    End If
End Function

Public Sub ClearError()
    Dim uEmpty          As UcsErrorState

    uEmpty.LastDllError = g_uErr.LastDllError
    uEmpty.Line = g_uErr.Line
    g_uErr = uEmpty
End Sub

Public Sub SetError(ByVal lNumber As Long, ByVal lLine As Long)
    If Not g_uErr.IsRaised Then
        ClearError
        g_uErr.Number = lNumber
        g_uErr.Description = GetErrorText(lNumber)
    End If
    g_uErr.IsRaised = False
    g_uErr.Line = lLine
End Sub

Public Sub AddDiagnostic(uDiags As UcsDiagnostics, ByVal eNumber As UcsErrorEnum, ByVal lLine As Long, ByVal lColumn As Long, Optional Param As String, Optional ByVal File As Long = 1)
    If uDiags.Count = 0 Then
        ReDim uDiags.Items(1 To 16) As UcsDiagnostic
    ElseIf uDiags.Count = UBound(uDiags.Items) Then
        ReDim Preserve uDiags.Items(1 To 2 * uDiags.Count) As UcsDiagnostic
    End If
    uDiags.Count = uDiags.Count + 1
    With uDiags.Items(uDiags.Count)
        .Number = eNumber
        .File = File
        .Line = lLine
        .Column = lColumn
        .Text = Replace(GetErrorText(eNumber), "%1", Param)
    End With
End Sub

'--- by file, line and column, equal places keep their order
Public Sub SortDiagnostics(uDiags As UcsDiagnostics)
    Dim lIdx            As Long
    Dim uItem           As UcsDiagnostic
    Dim lJdx            As Long

    For lIdx = 2 To uDiags.Count
        uItem = uDiags.Items(lIdx)
        lJdx = lIdx - 1
        Do While lJdx > 0
            If Not pvIsBefore(uItem, uDiags.Items(lJdx)) Then
                Exit Do
            End If
            uDiags.Items(lJdx + 1) = uDiags.Items(lJdx)
            lJdx = lJdx - 1
        Loop
        uDiags.Items(lJdx + 1) = uItem
    Next
End Sub

Private Function pvIsBefore(uLeft As UcsDiagnostic, uRight As UcsDiagnostic) As Boolean
    If uLeft.File <> uRight.File Then
        pvIsBefore = (uLeft.File < uRight.File)
    ElseIf uLeft.Line <> uRight.Line Then
        pvIsBefore = (uLeft.Line < uRight.Line)
    Else
        pvIsBefore = (uLeft.Column < uRight.Column)
    End If
End Function

Public Function FormatError(sFile As String, ByVal lLine As Long, ByVal lColumn As Long, ByVal eNumber As UcsErrorEnum, sText As String) As String
    FormatError = sFile & "(" & lLine & "," & lColumn & "): " & IIf(eNumber > ucsWrnFirst And eNumber < ucsErrPending, "warning ", "error ") & eNumber & ": " & sText
End Function
