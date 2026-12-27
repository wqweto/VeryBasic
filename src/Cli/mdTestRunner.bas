Attribute VB_Name = "mdTestRunner"
'=========================================================================
'
' VeryBasic
'
' veb test: runs the procedures of a program that are tests
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_PASSED                As String = "%1 ok"
Private Const STR_FAILED                As String = "%1 FAILED"
Private Const STR_TOTAL                 As String = "%1 passed, %2 failed"
Private Const STR_ERR_NO_TESTS          As String = "error: no tests, they are procedures without parameters like Sub TestName()"
Private Const STR_ERR_NO_MATCH          As String = "error: no test is named '%1'"

'=========================================================================
' Functions
'=========================================================================

'--- Name can be a pattern of Like. Each test gets new module variables with their initial values
Public Function RunTests(sFile As String, Optional Name As String) As Boolean
    Dim oCompiler       As cCompiler
    Dim uDiags          As UcsDiagnostics
    Dim uProgram        As UcsProgram
    Dim cTests          As Collection
    Dim vElem           As Variant
    Dim lPassed         As Long
    Dim lFailed         As Long

    Set oCompiler = New cCompiler
    If Not oCompiler.CompileFile(sFile, Testing:=True) Then
        oCompiler.frGetDiagnostics uDiags
        PrintDiagnostics oCompiler, uDiags
        Exit Function
    End If
    oCompiler.frGetProgram uProgram
    Set cTests = oCompiler.frGetTests()
    For Each vElem In cTests
        If LenB(Name) = 0 Or LCase$(uProgram.Procedures(vElem).Name) Like LCase$(Name) Then
            If pvRunTest(oCompiler, uProgram, vElem) Then
                lPassed = lPassed + 1
            Else
                lFailed = lFailed + 1
            End If
        End If
    Next
    If cTests.Count = 0 Then
        WriteErrorOutput STR_ERR_NO_TESTS & vbCrLf
    ElseIf lPassed + lFailed = 0 Then
        WriteErrorOutput Replace(STR_ERR_NO_MATCH, "%1", Name) & vbCrLf
    Else
        WriteOutput Replace(Replace(STR_TOTAL, "%1", lPassed), "%2", lFailed) & vbCrLf
        RunTests = (lFailed = 0)
    End If
End Function

Private Function pvRunTest(oCompiler As cCompiler, uProgram As UcsProgram, ByVal lTest As Long) As Boolean
    Dim uFault          As UcsFault
    Dim lIdx            As Long

    pvRunTest = RunTest(uProgram, lTest, uFault)
    WriteOutput Replace(IIf(pvRunTest, STR_PASSED, STR_FAILED), "%1", uProgram.Procedures(lTest).Name) & vbCrLf
    If Not pvRunTest Then
        WriteOutput "    " & uFault.Text & vbCrLf
        For lIdx = 1 To UBound(uProgram.Files)
            If uProgram.Files(lIdx) = uFault.File Then
                WriteOutput "    " & Trim$(Split(Replace(oCompiler.frGetText(lIdx), vbCr, vbNullString), vbLf)(uFault.Line - 1)) & vbCrLf
                Exit For
            End If
        Next
    End If
End Function
