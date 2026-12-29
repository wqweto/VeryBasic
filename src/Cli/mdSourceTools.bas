Attribute VB_Name = "mdSourceTools"
'=========================================================================
'
' VeryBasic
'
' veb fmt and veb new
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

'--- new program
Private Const STR_START_FILE            As String = "main.veb"
Private Const STR_PROGRAM               As String = "Attribute App.Title = ""%1""" & vbCrLf & vbCrLf & _
                                                    "Sub Main()" & vbCrLf & _
                                                    "    Console.WriteLine GetGreeting(""world"")" & vbCrLf & _
                                                    "End Sub" & vbCrLf & vbCrLf & _
                                                    "Private Function GetGreeting(sName As String) As String" & vbCrLf & _
                                                    "    GetGreeting = ""Hello, "" & sName & ""!""" & vbCrLf & _
                                                    "End Function" & vbCrLf & vbCrLf & _
                                                    "'--- veb test runs it" & vbCrLf & _
                                                    "Private Sub TestGetGreeting()" & vbCrLf & _
                                                    "    Debug.Assert GetGreeting(""test"") = ""Hello, test!""" & vbCrLf & _
                                                    "End Sub" & vbCrLf
Private Const STR_LIBRARY               As String = "Attribute App.Title = ""%1""" & vbCrLf & _
                                                    "Attribute App.Type = ""DLL""" & vbCrLf & vbCrLf & _
                                                    "'--- other programs can use it" & vbCrLf & _
                                                    "Class cGreeter" & vbCrLf & _
                                                    "    Attribute VB_Exposed = True" & vbCrLf & vbCrLf & _
                                                    "    Public Function GetGreeting(sName As String) As String" & vbCrLf & _
                                                    "        GetGreeting = ""Hello, "" & sName & ""!""" & vbCrLf & _
                                                    "    End Function" & vbCrLf & _
                                                    "End Class" & vbCrLf & vbCrLf & _
                                                    "'--- veb test runs it" & vbCrLf & _
                                                    "Private Sub TestGetGreeting()" & vbCrLf & _
                                                    "    Dim oGreeter As New cGreeter" & vbCrLf & vbCrLf & _
                                                    "    Debug.Assert oGreeter.GetGreeting(""test"") = ""Hello, test!""" & vbCrLf & _
                                                    "End Sub" & vbCrLf
'--- messages
Private Const STR_FORMATTED             As String = "%1 formatted"
Private Const STR_NOT_FORMATTED         As String = "%1 is not formatted"
Private Const STR_CREATED               As String = "%1 created"
Private Const STR_ERR_WRITE             As String = "error: cannot write %1"
Private Const STR_ERR_CREATE            As String = "error: cannot create %1"
Private Const STR_ERR_NO_NAME           As String = "error: a name is missing, for example 'veb new shop'"

'=========================================================================
' Functions
'=========================================================================

'--- with CheckOnly and PrintOnly the files stay as they are. CheckOnly gives False if some of them would change
Public Function FormatFiles(cFiles As Collection, ByVal CheckOnly As Boolean, ByVal PrintOnly As Boolean) As Boolean
    Dim vElem           As Variant
    Dim sFile           As String
    Dim sText           As String
    Dim uTree           As UcsSyntaxTree
    Dim uDiags          As UcsDiagnostics
    Dim sFormatted      As String
    Dim lIdx            As Long

    FormatFiles = True
    For Each vElem In cFiles
        sFile = vElem
        uDiags.Count = 0
        If ReadSourceFile(sFile, sText) Then
            ParseSource sText, uTree, uDiags
        Else
            AddDiagnostic uDiags, ucsErrCannotRead, 1, 1, Param:=sFile
        End If
        If uDiags.Count > 0 Then
            SortDiagnostics uDiags
            For lIdx = 1 To uDiags.Count
                With uDiags.Items(lIdx)
                    WriteErrorOutput FormatError(sFile, .Line, .Column, .Number, .Text) & vbCrLf
                End With
            Next
            FormatFiles = False
        Else
            sFormatted = FormatSource(sText)
            If PrintOnly Then
                WriteOutput sFormatted
            ElseIf sFormatted <> sText Then
                If CheckOnly Then
                    WriteOutput Replace(STR_NOT_FORMATTED, "%1", sFile) & vbCrLf
                    FormatFiles = False
                ElseIf WriteSourceFile(sFile, sFormatted) Then
                    WriteOutput Replace(STR_FORMATTED, "%1", sFile) & vbCrLf
                Else
                    WriteErrorOutput Replace(STR_ERR_WRITE, "%1", sFile) & vbCrLf
                    FormatFiles = False
                End If
            End If
        End If
    Next
End Function

'--- a folder with a file to start from. A folder that is already there is left alone
Public Function CreateSource(sFolder As String, ByVal IsLibrary As Boolean) As Boolean
    Dim sPath           As String
    Dim sTitle          As String

    If LenB(sFolder) = 0 Then
        WriteErrorOutput STR_ERR_NO_NAME & vbCrLf
        Exit Function
    End If
    sPath = GetFullPath(sFolder)
    If CreateDirectory(StrPtr(sPath), 0) = 0 Then
        WriteErrorOutput Replace(STR_ERR_CREATE, "%1", sFolder) & vbCrLf
        Exit Function
    End If
    sTitle = Mid$(sPath, InStrRev(sPath, "\") + 1)
    If Not WriteSourceFile(sPath & "\" & STR_START_FILE, Replace(IIf(IsLibrary, STR_LIBRARY, STR_PROGRAM), "%1", sTitle)) Then
        WriteErrorOutput Replace(STR_ERR_WRITE, "%1", sFolder & "\" & STR_START_FILE) & vbCrLf
        Exit Function
    End If
    WriteOutput Replace(STR_CREATED, "%1", sFolder & "\" & STR_START_FILE) & vbCrLf
    CreateSource = True
End Function
