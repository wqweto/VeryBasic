Attribute VB_Name = "mdLibraryFiles"
'=========================================================================
'
' VeryBasic
'
' The files of the standard library. Generated from src/Std by
' make-library.ps1, do not edit
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Functions
'=========================================================================

'--- the name is without a folder and an extension
Public Function GetLibraryText(sName As String, sText As String) As Boolean
    sText = vbNullString
    Select Case LCase$(sName)
    Case "app"
        pvAddApp1 sText
    Case "console"
        pvAddConsole1 sText
        pvAddConsole2 sText
        pvAddConsole3 sText
    End Select
    GetLibraryText = (LenB(sText) <> 0)
End Function

Private Sub pvAddApp1(sText As String)
    sText = sText & "Attribute VB_Name = ""App""" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "' VeryBasic standard library" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "' The program itself. The compiler puts the values of Attribute App.* and" & vbCrLf
    sText = sText & "' the file that runs in the places between @ signs, a built program has no" & vbCrLf
    sText = sText & "' file there and asks Windows" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "Option Explicit" & vbCrLf
    sText = sText & "DefObj A-Z" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' API" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Declare Function GetModuleFileName Lib ""kernel32"" Alias ""GetModuleFileNameW"" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long" & vbCrLf
    sText = sText & "Private Declare Function GetModuleHandle Lib ""kernel32"" Alias ""GetModuleHandleW"" (ByVal lpModuleName As LongPtr) As LongPtr" & vbCrLf
    sText = sText & "#If @Library@ Then" & vbCrLf
    sText = sText & "Private Declare Function GetModuleHandleEx Lib ""kernel32"" Alias ""GetModuleHandleExW"" (ByVal dwFlags As Long, ByVal lpModuleName As LongPtr, phModule As LongPtr) As Long" & vbCrLf
    sText = sText & "#End If" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' Constants and member variables" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Const Comments               As String = ""@Comments@""" & vbCrLf
    sText = sText & "Public Const CompanyName            As String = ""@CompanyName@""" & vbCrLf
    sText = sText & "Public Const LegalCopyright         As String = ""@LegalCopyright@""" & vbCrLf
    sText = sText & "Public Const Major                  As Integer = @Major@" & vbCrLf
    sText = sText & "Public Const Minor                  As Integer = @Minor@" & vbCrLf
    sText = sText & "Public Const ProductName            As String = ""@ProductName@""" & vbCrLf
    sText = sText & "Public Const Revision               As Integer = @Revision@" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Const STR_FILE              As String = ""@File@""" & vbCrLf
    sText = sText & "Private Const STR_TITLE             As String = ""@Title@""" & vbCrLf
    sText = sText & "Private Const LNG_MAX_PATH          As Long = 32768" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' Properties" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'--- without a backslash at the end, except for the root of a drive" & vbCrLf
    sText = sText & "Public Property Get Path() As String" & vbCrLf
    sText = sText & "    Path = Left$(pvGetFile(), InStrRev(pvGetFile(), ""\""))" & vbCrLf
    sText = sText & "    If Len(Path) > 3 Then" & vbCrLf
    sText = sText & "        Path = Left$(Path, Len(Path) - 1)" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Property" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Property Get EXEName() As String" & vbCrLf
    sText = sText & "    EXEName = Mid$(pvGetFile(), InStrRev(pvGetFile(), ""\"") + 1)" & vbCrLf
    sText = sText & "    If InStrRev(EXEName, ""."") > 1 Then" & vbCrLf
    sText = sText & "        EXEName = Left$(EXEName, InStrRev(EXEName, ""."") - 1)" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Property" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Property Get Title() As String" & vbCrLf
    sText = sText & "    Title = STR_TITLE" & vbCrLf
    sText = sText & "    If LenB(Title) = 0 Then" & vbCrLf
    sText = sText & "        Title = EXEName" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Property" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Property Get hInstance() As LongPtr" & vbCrLf
    sText = sText & "#If @Library@ Then" & vbCrLf
    sText = sText & "    '--- the module of an address, without a reference" & vbCrLf
    sText = sText & "    GetModuleHandleEx 6, AddressOf pvGetFile, hInstance" & vbCrLf
    sText = sText & "#Else" & vbCrLf
    sText = sText & "    hInstance = GetModuleHandle(0)" & vbCrLf
    sText = sText & "#End If" & vbCrLf
    sText = sText & "End Property" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' Functions" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Function pvGetFile() As String" & vbCrLf
    sText = sText & "    pvGetFile = STR_FILE" & vbCrLf
    sText = sText & "    If LenB(pvGetFile) = 0 Then" & vbCrLf
    sText = sText & "        pvGetFile = String$(LNG_MAX_PATH, 0)" & vbCrLf
    sText = sText & "        pvGetFile = Left$(pvGetFile, GetModuleFileName(hInstance, StrPtr(pvGetFile), LNG_MAX_PATH))" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Function" & vbCrLf
End Sub

Private Sub pvAddConsole1(sText As String)
    sText = sText & "Attribute VB_Name = ""Console""" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "' VeryBasic standard library" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "' Unicode input and output, for the console or for files and pipes" & vbCrLf
    sText = sText & "'" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "Option Explicit" & vbCrLf
    sText = sText & "DefObj A-Z" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' API" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'--- for GetStdHandle" & vbCrLf
    sText = sText & "Private Const STD_ERROR_HANDLE              As Long = -12" & vbCrLf
    sText = sText & "Private Const STD_OUTPUT_HANDLE             As Long = -11" & vbCrLf
    sText = sText & "Private Const STD_INPUT_HANDLE              As Long = -10" & vbCrLf
    sText = sText & "'--- for WideCharToMultiByte" & vbCrLf
    sText = sText & "Private Const CP_UTF8                       As Long = 65001" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Declare Function GetConsoleCP Lib ""kernel32"" () As Long" & vbCrLf
    sText = sText & "Private Declare Function GetConsoleMode Lib ""kernel32"" (ByVal hConsoleHandle As LongPtr, lpMode As Long) As Long" & vbCrLf
    sText = sText & "Private Declare Function GetConsoleOutputCP Lib ""kernel32"" () As Long" & vbCrLf
    sText = sText & "Private Declare Function GetStdHandle Lib ""kernel32"" (ByVal nStdHandle As Long) As LongPtr" & vbCrLf
    sText = sText & "Private Declare Function MultiByteToWideChar Lib ""kernel32"" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long" & vbCrLf
    sText = sText & "Private Declare Function ReadConsole Lib ""kernel32"" Alias ""ReadConsoleW"" (ByVal hConsoleInput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToRead As Long, lpNumberOfCharsRead As Long, ByVal pInputControl As LongPtr) As Long" & vbCrLf
    sText = sText & "Private Declare Function ReadFile Lib ""kernel32"" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToRead As Long, lpNumberOfBytesRead As Long, ByVal lpOverlapped As LongPtr) As Long" & vbCrLf
    sText = sText & "Private Declare Function WideCharToMultiByte Lib ""kernel32"" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long" & vbCrLf
    sText = sText & "Private Declare Function WriteConsole Lib ""kernel32"" Alias ""WriteConsoleW"" (ByVal hConsoleOutput As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfCharsToWrite As Long, lpNumberOfCharsWritten As Long, ByVal lpReserved As LongPtr) As Long" & vbCrLf
    sText = sText & "Private Declare Function WriteFile Lib ""kernel32"" (ByVal hFile As LongPtr, ByVal lpBuffer As LongPtr, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' Constants and member variables" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Const ERR_PAST_END_OF_FILE      As Long = 62" & vbCrLf
    sText = sText & "Private Const LNG_CONSOLE_CHUNK         As Long = 8000" & vbCrLf
    sText = sText & "Private Const LNG_INPUT_CHUNK           As Long = 4096" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private m_baInput()                 As Byte" & vbCrLf
    sText = sText & "Private m_lInputPos                 As Long" & vbCrLf
    sText = sText & "Private m_lInputSize                As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & "' Functions" & vbCrLf
    sText = sText & "'=========================================================================" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Sub Write(Optional ByVal Text As String)" & vbCrLf
    sText = sText & "    pvWriteText STD_OUTPUT_HANDLE, Text" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Sub WriteLine(Optional ByVal Text As String)" & vbCrLf
    sText = sText & "    pvWriteText STD_OUTPUT_HANDLE, Text & vbCrLf" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Public Sub WriteError(Optional ByVal Text As String)" & vbCrLf
    sText = sText & "    pvWriteText STD_ERROR_HANDLE, Text & vbCrLf" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "'--- error 62 at the end of the input" & vbCrLf
    sText = sText & "Public Function ReadLine() As String" & vbCrLf
    sText = sText & "    Dim hInput          As LongPtr" & vbCrLf
    sText = sText & "    Dim lMode           As Long" & vbCrLf
    sText = sText & "    Dim bFound          As Boolean" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    hInput = GetStdHandle(STD_INPUT_HANDLE)" & vbCrLf
    sText = sText & "    If GetConsoleMode(hInput, lMode) <> 0 Then" & vbCrLf
    sText = sText & "        bFound = pvReadConsoleLine(hInput, ReadLine)" & vbCrLf
    sText = sText & "    Else" & vbCrLf
    sText = sText & "        bFound = pvReadFileLine(hInput, ReadLine)" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    If Not bFound Then" & vbCrLf
    sText = sText & "        Err.Raise ERR_PAST_END_OF_FILE" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Function" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Function pvReadConsoleLine(ByVal hInput As LongPtr, sText As String) As Boolean" & vbCrLf
    sText = sText & "    Dim sBuffer         As String" & vbCrLf
    sText = sText & "    Dim lRead           As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    sText = vbNullString" & vbCrLf
    sText = sText & "    Do" & vbCrLf
    sText = sText & "        sBuffer = String$(LNG_INPUT_CHUNK, 0)" & vbCrLf
    sText = sText & "        If ReadConsole(hInput, StrPtr(sBuffer), Len(sBuffer), lRead, 0) = 0 Or lRead = 0 Then" & vbCrLf
    sText = sText & "            Exit Do" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        pvReadConsoleLine = True" & vbCrLf
    sText = sText & "        sText = sText & Left$(sBuffer, lRead)" & vbCrLf
    sText = sText & "    Loop While Right$(sText, 1) <> vbLf" & vbCrLf
    sText = sText & "    '--- Ctrl+Z at the start of a line ends the input" & vbCrLf
    sText = sText & "    If Left$(sText, 1) = ChrW$(26) Then" & vbCrLf
    sText = sText & "        pvReadConsoleLine = False" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    sText = pvTrimLineBreak(sText)" & vbCrLf
    sText = sText & "End Function" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Function pvReadFileLine(ByVal hInput As LongPtr, sText As String) As Boolean" & vbCrLf
    sText = sText & "    Dim baLine()        As Byte" & vbCrLf
End Sub

Private Sub pvAddConsole2(sText As String)
    sText = sText & "    Dim lSize           As Long" & vbCrLf
    sText = sText & "    Dim lCodePage       As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    ReDim baLine(0 To LNG_INPUT_CHUNK - 1) As Byte" & vbCrLf
    sText = sText & "    Do" & vbCrLf
    sText = sText & "        If m_lInputPos = m_lInputSize Then" & vbCrLf
    sText = sText & "            If m_lInputSize = 0 Then" & vbCrLf
    sText = sText & "                ReDim m_baInput(0 To LNG_INPUT_CHUNK - 1) As Byte" & vbCrLf
    sText = sText & "            End If" & vbCrLf
    sText = sText & "            m_lInputPos = 0" & vbCrLf
    sText = sText & "            If ReadFile(hInput, VarPtr(m_baInput(0)), LNG_INPUT_CHUNK, m_lInputSize, 0) = 0 Then" & vbCrLf
    sText = sText & "                m_lInputSize = 0" & vbCrLf
    sText = sText & "            End If" & vbCrLf
    sText = sText & "            If m_lInputSize = 0 Then" & vbCrLf
    sText = sText & "                Exit Do" & vbCrLf
    sText = sText & "            End If" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        If lSize > UBound(baLine) Then" & vbCrLf
    sText = sText & "            ReDim Preserve baLine(0 To 2 * lSize - 1) As Byte" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        baLine(lSize) = m_baInput(m_lInputPos)" & vbCrLf
    sText = sText & "        lSize = lSize + 1" & vbCrLf
    sText = sText & "        m_lInputPos = m_lInputPos + 1" & vbCrLf
    sText = sText & "    Loop While baLine(lSize - 1) <> 10" & vbCrLf
    sText = sText & "    If lSize > 0 Then" & vbCrLf
    sText = sText & "        lCodePage = GetConsoleCP()" & vbCrLf
    sText = sText & "        If lCodePage = 0 Then" & vbCrLf
    sText = sText & "            lCodePage = CP_UTF8" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        sText = String$(MultiByteToWideChar(lCodePage, 0, VarPtr(baLine(0)), lSize, 0, 0), 0)" & vbCrLf
    sText = sText & "        Call MultiByteToWideChar(lCodePage, 0, VarPtr(baLine(0)), lSize, StrPtr(sText), Len(sText))" & vbCrLf
    sText = sText & "        sText = pvTrimLineBreak(sText)" & vbCrLf
    sText = sText & "        pvReadFileLine = True" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Function" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Function pvTrimLineBreak(sText As String) As String" & vbCrLf
    sText = sText & "    pvTrimLineBreak = sText" & vbCrLf
    sText = sText & "    If Right$(pvTrimLineBreak, 1) = vbLf Then" & vbCrLf
    sText = sText & "        pvTrimLineBreak = Left$(pvTrimLineBreak, Len(pvTrimLineBreak) - 1)" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    If Right$(pvTrimLineBreak, 1) = vbCr Then" & vbCrLf
    sText = sText & "        pvTrimLineBreak = Left$(pvTrimLineBreak, Len(pvTrimLineBreak) - 1)" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Function" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Sub pvWriteText(ByVal lStdHandle As Long, sText As String)" & vbCrLf
    sText = sText & "    Dim hOutput         As LongPtr" & vbCrLf
    sText = sText & "    Dim lMode           As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    If LenB(sText) = 0 Then" & vbCrLf
    sText = sText & "        Exit Sub" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    hOutput = GetStdHandle(lStdHandle)" & vbCrLf
    sText = sText & "    If GetConsoleMode(hOutput, lMode) <> 0 Then" & vbCrLf
    sText = sText & "        pvWriteConsole hOutput, sText" & vbCrLf
    sText = sText & "    Else" & vbCrLf
    sText = sText & "        pvWriteFile hOutput, sText" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Sub pvWriteConsole(ByVal hOutput As LongPtr, sText As String)" & vbCrLf
    sText = sText & "    Dim lPos            As Long" & vbCrLf
    sText = sText & "    Dim lSize           As Long" & vbCrLf
    sText = sText & "    Dim lWritten        As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    Do While lPos < Len(sText)" & vbCrLf
    sText = sText & "        lSize = Len(sText) - lPos" & vbCrLf
    sText = sText & "        If lSize > LNG_CONSOLE_CHUNK Then" & vbCrLf
    sText = sText & "            lSize = LNG_CONSOLE_CHUNK" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        If WriteConsole(hOutput, StrPtr(sText) + lPos * 2, lSize, lWritten, 0) = 0 Then" & vbCrLf
    sText = sText & "            Exit Do" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        lPos = lPos + lWritten" & vbCrLf
    sText = sText & "    Loop" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "Private Sub pvWriteFile(ByVal hOutput As LongPtr, sText As String)" & vbCrLf
    sText = sText & "    Dim lCodePage       As Long" & vbCrLf
    sText = sText & "    Dim lSize           As Long" & vbCrLf
    sText = sText & "    Dim baBuffer()      As Byte" & vbCrLf
    sText = sText & "    Dim lPos            As Long" & vbCrLf
    sText = sText & "    Dim lWritten        As Long" & vbCrLf
    sText = sText & vbCrLf
    sText = sText & "    lCodePage = GetConsoleOutputCP()" & vbCrLf
    sText = sText & "    If lCodePage = 0 Then" & vbCrLf
    sText = sText & "        lCodePage = CP_UTF8" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    lSize = WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), 0, 0, 0, 0)" & vbCrLf
    sText = sText & "    If lSize = 0 Then" & vbCrLf
    sText = sText & "        Exit Sub" & vbCrLf
    sText = sText & "    End If" & vbCrLf
    sText = sText & "    ReDim baBuffer(0 To lSize - 1) As Byte" & vbCrLf
    sText = sText & "    Call WideCharToMultiByte(lCodePage, 0, StrPtr(sText), Len(sText), VarPtr(baBuffer(0)), lSize, 0, 0)" & vbCrLf
    sText = sText & "    Do While lPos < lSize" & vbCrLf
    sText = sText & "        If WriteFile(hOutput, VarPtr(baBuffer(lPos)), lSize - lPos, lWritten, 0) = 0 Then" & vbCrLf
    sText = sText & "            Exit Do" & vbCrLf
    sText = sText & "        End If" & vbCrLf
    sText = sText & "        lPos = lPos + lWritten" & vbCrLf
End Sub

Private Sub pvAddConsole3(sText As String)
    sText = sText & "    Loop" & vbCrLf
    sText = sText & "End Sub" & vbCrLf
End Sub
