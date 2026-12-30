Attribute VB_Name = "mdOwnSystem"
'=========================================================================
'
' VeryBasic
'
' Files, settings, messages and objects of the runtime that does not need
' msvbvm60.dll. A function like OwnShell is called for Shell
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- file attributes
Private Const FILE_ATTRIBUTE_READONLY       As Long = 1
Private Const FILE_ATTRIBUTE_HIDDEN         As Long = 2
Private Const FILE_ATTRIBUTE_SYSTEM         As Long = 4
Private Const FILE_ATTRIBUTE_DIRECTORY      As Long = &H10
Private Const FILE_ATTRIBUTE_ARCHIVE        As Long = &H20
Private Const FILE_ATTRIBUTE_NORMAL         As Long = &H80
'--- errors of Windows
Private Const ERROR_FILE_NOT_FOUND          As Long = 2
Private Const ERROR_PATH_NOT_FOUND          As Long = 3
Private Const ERROR_INVALID_DRIVE           As Long = 15
Private Const ERROR_NOT_READY               As Long = 21
Private Const ERROR_SHARING_VIOLATION       As Long = 32
Private Const ERROR_DISK_FULL               As Long = 112
Private Const ERROR_INVALID_NAME            As Long = 123
Private Const ERROR_DIRECTORY               As Long = 267
'--- registry
Private Const HKEY_CURRENT_USER             As Long = &H80000001
Private Const KEY_ALL_ACCESS                As Long = &HF003F
Private Const KEY_READ                      As Long = &H20019
Private Const REG_SZ                        As Long = 1
'--- windows and messages
Private Const BS_DEFPUSHBUTTON              As Long = 1
Private Const DS_SETFONT                    As Long = &H40
Private Const DS_MODALFRAME                 As Long = &H80
Private Const EM_SETSEL                     As Long = &HB1
Private Const ES_AUTOHSCROLL                As Long = &H80
Private Const IDOK                          As Long = 1
Private Const IDCANCEL                      As Long = 2
Private Const MB_RETRYCANCEL                As Long = 5
Private Const MB_TYPEMASK                   As Long = &HF
Private Const MB_TASKMODAL                  As Long = &H2000
Private Const PM_REMOVE                     As Long = 1
Private Const SPI_GETWORKAREA               As Long = 48
Private Const SW_RESTORE                    As Long = 9
Private Const SWP_NOSIZE                    As Long = 1
Private Const SWP_NOZORDER                  As Long = 4
Private Const WM_QUIT                       As Long = &H12
Private Const WM_INITDIALOG                 As Long = &H110
Private Const WM_COMMAND                    As Long = &H111
Private Const SS_NOPREFIX                   As Long = &H80
Private Const WS_BORDER                     As Long = &H800000
Private Const WS_CAPTION                    As Long = &HC00000
Private Const WS_CHILD                      As Long = &H40000000
Private Const WS_GROUP                      As Long = &H20000
Private Const WS_POPUP                      As Long = &H80000000
Private Const WS_SYSMENU                    As Long = &H80000
Private Const WS_TABSTOP                    As Long = &H10000
Private Const WS_VISIBLE                    As Long = &H10000000
'--- keys
Private Const VK_RETURN                     As Long = 13
Private Const VK_SHIFT                      As Long = 16
Private Const VK_CONTROL                    As Long = 17
Private Const VK_MENU                       As Long = 18
Private Const VK_PRIOR                      As Long = 33
Private Const VK_DOWN                       As Long = 40
Private Const VK_INSERT                     As Long = 45
Private Const VK_DELETE                     As Long = 46
Private Const VK_F1                         As Long = 112
'--- processes and what keybd_event does
Private Const KEYEVENTF_EXTENDEDKEY         As Long = 1
Private Const KEYEVENTF_KEYUP               As Long = 2
Private Const NORMAL_PRIORITY_CLASS         As Long = &H20
Private Const STARTF_USESHOWWINDOW          As Long = 1
'--- COM
Private Const CLSCTX_LOCAL                  As Long = &H15
Private Const CLSCTX_REMOTE_SERVER          As Long = &H10
Private Const VT_ERROR                      As Long = 10
'--- for GetSystemMetrics
Private Const SM_CXICON                     As Long = 11
Private Const SM_CXSMICON                   As Long = 49

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal lpDestination As LongPtr, ByVal lpSource As LongPtr, ByVal cbLength As LongPtr)
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
Private Declare Function CLSIDFromProgID Lib "ole32" (ByVal lpszProgID As LongPtr, lpclsid As UUID) As Long
Private Declare Function CoCreateInstance Lib "ole32" (rclsid As UUID, ByVal pUnkOuter As LongPtr, ByVal dwClsContext As Long, riid As UUID, lplpv As Object) As Long
Private Declare Function CoCreateInstanceEx Lib "ole32" (rclsid As UUID, ByVal pUnkOuter As LongPtr, ByVal dwClsCtx As Long, pServerInfo As COSERVERINFO, ByVal dwCount As Long, pResults As MULTI_QI) As Long
Private Declare Function CoGetObject Lib "ole32" (ByVal pszName As LongPtr, ByVal pBindOptions As LongPtr, riid As UUID, lplpv As Object) As Long
Private Declare Function CopyFile Lib "kernel32" Alias "CopyFileW" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal bFailIfExists As Long) As Long
Private Declare Function CreateDirectory Lib "kernel32" Alias "CreateDirectoryW" (ByVal lpPathName As LongPtr, ByVal lpSecurityAttributes As LongPtr) As Long
Private Declare Function CreateProcess Lib "kernel32" Alias "CreateProcessW" (ByVal lpApplicationName As LongPtr, ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, ByVal lpCurrentDirectory As LongPtr, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileW" (ByVal lpFileName As LongPtr) As Long
Private Declare Function DialogBoxIndirectParam Lib "user32" Alias "DialogBoxIndirectParamW" (ByVal hInstance As LongPtr, ByVal lpTemplate As LongPtr, ByVal hWndParent As LongPtr, ByVal lpDialogFunc As LongPtr, ByVal dwInitParam As LongPtr) As LongPtr
Private Declare Function DispatchMessage Lib "user32" Alias "DispatchMessageW" (lpMsg As MSG) As LongPtr
Private Declare Function EndDialog Lib "user32" (ByVal hDlg As LongPtr, ByVal nResult As LongPtr) As Long
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare Function FileTimeToLocalFileTime Lib "kernel32" (lpFileTime As FILETIME, lpLocalFileTime As FILETIME) As Long
Private Declare Function FileTimeToSystemTime Lib "kernel32" (lpFileTime As FILETIME, lpSystemTime As Any) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As LongPtr) As Long
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileW" (ByVal lpFileName As LongPtr, lpFindFileData As WIN32_FIND_DATA) As LongPtr
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileW" (ByVal hFindFile As LongPtr, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FreeEnvironmentStrings Lib "kernel32" Alias "FreeEnvironmentStringsW" (ByVal lpszEnvironmentBlock As LongPtr) As Long
Private Declare Function GetActiveObject Lib "oleaut32" (rclsid As UUID, ByVal pvReserved As LongPtr, ppunk As Object) As Long
Private Declare Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare Function GetCurrentDirectory Lib "kernel32" Alias "GetCurrentDirectoryW" (ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr) As Long
Private Declare Function GetDlgItem Lib "user32" (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long) As LongPtr
Private Declare Function GetEnvironmentStrings Lib "kernel32" Alias "GetEnvironmentStringsW" () As LongPtr
Private Declare Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesW" (ByVal lpFileName As LongPtr) As Long
Private Declare Function GetFullPathName Lib "kernel32" Alias "GetFullPathNameW" (ByVal lpFileName As LongPtr, ByVal nBufferLength As Long, ByVal lpBuffer As LongPtr, ByVal lpFilePart As LongPtr) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, lpRect As RECT) As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal cch As Long) As Long
Private Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthW" (ByVal hWnd As LongPtr) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, lpdwProcessId As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Sub KeyboardEvent Lib "user32" Alias "keybd_event" (ByVal bVk As Byte, ByVal bScan As Byte, ByVal dwFlags As Long, ByVal dwExtraInfo As LongPtr)
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenW" (ByVal lpString As LongPtr) As Long
Private Declare Function MapVirtualKey Lib "user32" Alias "MapVirtualKeyW" (ByVal uCode As Long, ByVal uMapType As Long) As Long
Private Declare Function MessageBeep Lib "user32" (ByVal uType As Long) As Long
Private Declare Function MessageBox Lib "user32" Alias "MessageBoxW" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (lpPictDesc As PICTDESC, riid As UUID, ByVal fOwn As Long, lplpvObj As Object) As Long
#If Win64 Then
Private Declare Function OleLoadPictureFileEx Lib "oleaut32" (varFileName As Variant, ByVal xSizeDesired As Long, ByVal ySizeDesired As Long, ByVal dwFlags As Long, lplpdispPicture As Object) As Long
#Else
Private Declare Function OleLoadPictureFileEx Lib "oleaut32" (ByVal lKind As Long, ByVal lUnused As Long, ByVal lpFileName As LongPtr, ByVal lUnused2 As Long, ByVal xSizeDesired As Long, ByVal ySizeDesired As Long, ByVal dwFlags As Long, lplpdispPicture As Object) As Long
#End If
Private Declare Function OleSavePictureFile Lib "oleaut32" (ByVal lpdispPicture As LongPtr, ByVal bstrFileName As LongPtr) As Long
Private Declare Function PeekMessage Lib "user32" Alias "PeekMessageW" (lpMsg As MSG, ByVal hWnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Sub PostQuitMessage Lib "user32" (ByVal nExitCode As Long)
Private Declare Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long
Private Declare Function RegCreateKeyEx Lib "advapi32" Alias "RegCreateKeyExW" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal Reserved As Long, ByVal lpClass As LongPtr, ByVal dwOptions As Long, ByVal samDesired As Long, ByVal lpSecurityAttributes As LongPtr, phkResult As LongPtr, ByVal lpdwDisposition As LongPtr) As Long
Private Declare Function RegDeleteKey Lib "advapi32" Alias "RegDeleteKeyW" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr) As Long
Private Declare Function RegDeleteValue Lib "advapi32" Alias "RegDeleteValueW" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr) As Long
Private Declare Function RegEnumKey Lib "advapi32" Alias "RegEnumKeyW" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, ByVal cchName As Long) As Long
Private Declare Function RegOpenKeyEx Lib "advapi32" Alias "RegOpenKeyExW" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, phkResult As LongPtr) As Long
Private Declare Function RegQueryValueEx Lib "advapi32" Alias "RegQueryValueExW" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, lpType As Long, ByVal lpData As LongPtr, lpcbData As Long) As Long
Private Declare Function RegSetValueEx Lib "advapi32" Alias "RegSetValueExW" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal Reserved As Long, ByVal dwType As Long, ByVal lpData As LongPtr, ByVal cbData As Long) As Long
Private Declare Function RemoveDirectory Lib "kernel32" Alias "RemoveDirectoryW" (ByVal lpPathName As LongPtr) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare Function SetCurrentDirectory Lib "kernel32" Alias "SetCurrentDirectoryW" (ByVal lpPathName As LongPtr) As Long
Private Declare Function SetFileAttributes Lib "kernel32" Alias "SetFileAttributesW" (ByVal lpFileName As LongPtr, ByVal dwFileAttributes As Long) As Long
Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare Function SetWindowText Lib "user32" Alias "SetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoW" (ByVal uiAction As Long, ByVal uiParam As Long, pvParam As Any, ByVal fWinIni As Long) As Long
Private Declare Function SystemTimeToVariantTime Lib "oleaut32" (lpSystemTime As Any, pvtime As Date) As Long
Private Declare Function TranslateMessage Lib "user32" (lpMsg As MSG) As Long
Private Declare Function VkKeyScan Lib "user32" Alias "VkKeyScanW" (ByVal ch As Integer) As Integer
#If OWN Then
Private Declare Sub CopyErrorText Lib "own" Alias "vb_copy_error" (ByVal lpVariable As LongPtr)
Private Declare Function GetErrorNumber Lib "own" Alias "vb_error_number" () As Long
#If DIRECT Then
Private Declare Function GetVariantClass Lib "own" Alias "vb_variant_class" (ByVal lpVariant As LongPtr, ByVal lpVariable As LongPtr) As Long
#End If
Private Declare Function IsCollection Lib "own" Alias "own_acts_as_collection" (ByVal lpObject As LongPtr) As Long
#End If

Private Type FILETIME
    Low                 As Long
    High                As Long
End Type

Private Type WIN32_FIND_DATA
    Attributes          As Long
    CreationTime        As FILETIME
    LastAccessTime      As FILETIME
    LastWriteTime       As FILETIME
    SizeHigh            As Long
    SizeLow             As Long
    Reserved(0 To 1)    As Long
    FileName(0 To 259)  As Integer
    ShortName(0 To 13)  As Integer
End Type

Private Type STARTUPINFO
    cb                  As Long
    Reserved            As LongPtr
    Desktop             As LongPtr
    Title               As LongPtr
    Place(0 To 6)       As Long
    Flags               As Long
    ShowWindow          As Integer
    ReservedSize        As Integer
    Handles(0 To 3)     As LongPtr
End Type

Private Type PROCESS_INFORMATION
    hProcess            As LongPtr
    hThread             As LongPtr
    ProcessId           As Long
    ThreadId            As Long
End Type

Private Type MSG
    hWnd                As LongPtr
    Message             As Long
    wParam              As LongPtr
    lParam              As LongPtr
    Time                As Long
    X                   As Long
    Y                   As Long
End Type

Private Type RECT
    Left                As Long
    Top                 As Long
    Right               As Long
    Bottom              As Long
End Type

Private Type UUID
    Data1               As Long
    Data2               As Long
    Data3               As Long
    Data4               As Long
End Type

Private Type COSERVERINFO
    Reserved1           As Long
    Name                As LongPtr
    AuthInfo            As LongPtr
    Reserved2           As Long
End Type

Private Type MULTI_QI
    Iid                 As LongPtr
    Itf                 As Object
    hResult             As Long
End Type

Private Type PICTDESC
    Size                As Long
    PicType             As Long
    Handle              As LongPtr
    Palette             As LongPtr
End Type

'=========================================================================
' Constants and member variables
'=========================================================================

'--- files and settings
Private Const LNG_MAX_PATH              As Long = 260
Private Const INVALID_HANDLE            As Long = -1
Private Const STR_SETTINGS              As String = "Software\VB and VBA Program Settings\"
'--- input box
Private Const LNG_EDIT_ID               As Long = 4900
Private Const LNG_PROMPT_ID             As Long = 4901
Private Const LNG_BUTTON_CLASS          As Long = &H80
Private Const LNG_EDIT_CLASS            As Long = &H81
Private Const LNG_STATIC_CLASS          As Long = &H82
Private Const LNG_TWIPS_PER_PIXEL       As Long = 15
'--- file attributes
Private Const LNG_SET_ATTRIBUTES        As Long = FILE_ATTRIBUTE_READONLY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM Or FILE_ATTRIBUTE_ARCHIVE
Private Const LNG_ALL_ATTRIBUTES        As Long = LNG_SET_ATTRIBUTES Or FILE_ATTRIBUTE_DIRECTORY

'--- Dir
Private m_hFind                     As LongPtr
Private m_uFind                     As WIN32_FIND_DATA
Private m_lAttributes               As Long
'--- AppActivate
Private m_sTitle                    As String
Private m_lProcess                  As Long
Private m_hFound                    As LongPtr
Private m_bExact                    As Boolean
'--- InputBox
Private m_sPrompt                   As String
Private m_sInput                    As String
Private m_bInputDone                As Boolean

Private Enum UcsShiftEnum
    ucsShtShift = 1
    ucsShtCtrl = 2
    ucsShtAlt = 4
End Enum

'=========================================================================
' Functions
'=========================================================================

Private Sub pvRaise(ByVal lNumber As Long)
    On Error GoTo 0
    Err.Raise lNumber
End Sub

Private Sub pvCheckArgument(ByVal bValid As Boolean)
    If Not bValid Then
        pvRaise ucsErrInvalidCall
    End If
End Sub

'--- what VB6 reports after a function of Windows
Private Sub pvCheckFile(ByVal lResult As Long)
    If lResult = 0 Then
        pvRaise pvGetFileError()
    End If
End Sub

Private Function pvGetFileError() As Long
    Select Case Err.LastDllError
    Case ERROR_FILE_NOT_FOUND
        pvGetFileError = ucsErrFileNotFound
    Case ERROR_PATH_NOT_FOUND, ERROR_INVALID_NAME, ERROR_DIRECTORY
        pvGetFileError = ucsErrPathNotFound
    Case ERROR_INVALID_DRIVE
        pvGetFileError = ucsErrNoDevice
    Case ERROR_NOT_READY
        pvGetFileError = ucsErrDiskNotReady
    Case ERROR_SHARING_VIOLATION
        pvGetFileError = ucsErrPermissionDenied
    Case ERROR_DISK_FULL
        pvGetFileError = ucsErrDiskFull
    Case Else
        pvGetFileError = ucsErrPathAccess
    End Select
End Function

'--- a folder that is not found is a path
Private Sub pvCheckFolder(ByVal lResult As Long)
    If lResult = 0 Then
        Select Case Err.LastDllError
        Case ERROR_FILE_NOT_FOUND
            pvRaise ucsErrPathNotFound
        Case ERROR_SHARING_VIOLATION
            pvRaise ucsErrPathAccess
        Case Else
            pvCheckFile 0
        End Select
    End If
End Sub
'--- without the characters after the first 0
Private Function pvCutText(sText As String) As String
    pvCutText = Left$(sText, lstrlen(StrPtr(sText)))
End Function

'--- folders

Public Sub OwnChDir(sPath As String)
    pvCheckFolder SetCurrentDirectory(StrPtr(sPath))
End Sub

Public Sub OwnChDrive(sDrive As String)
    Dim sFolder         As String

    If Len(sDrive) = 0 Then
        Exit Sub
    End If
    sFolder = pvGetDriveFolder(sDrive)
    If SetCurrentDirectory(StrPtr(sFolder)) = 0 Then
        pvRaise ucsErrNoDevice
    End If
End Sub

'--- the folder that is current on the drive
Private Function pvGetDriveFolder(sDrive As String) As String
    Dim sName           As String

    sName = UCase$(Left$(sDrive, 1))
    pvCheckArgument sName Like "[A-Z]"
    sName = sName & ":"
    pvGetDriveFolder = String$(LNG_MAX_PATH, 0)
    pvGetDriveFolder = Left$(pvGetDriveFolder, GetFullPathName(StrPtr(sName), LNG_MAX_PATH, StrPtr(pvGetDriveFolder), 0))
End Function

Public Function OwnCurDir(sDrive As String) As String
    If Len(sDrive) = 0 Then
        OwnCurDir = String$(LNG_MAX_PATH, 0)
        OwnCurDir = Left$(OwnCurDir, GetCurrentDirectory(LNG_MAX_PATH, StrPtr(OwnCurDir)))
    Else
        OwnCurDir = pvGetDriveFolder(sDrive)
        If GetFileAttributes(StrPtr(OwnCurDir)) = -1 Then
            pvRaise ucsErrNoDevice
        End If
    End If
End Function

Public Sub OwnMkDir(sPath As String)
    pvCheckFolder CreateDirectory(StrPtr(sPath), 0)
End Sub

Public Sub OwnRmDir(sPath As String)
    pvCheckFolder RemoveDirectory(StrPtr(sPath))
End Sub

'--- files

Public Sub OwnFileCopy(sFrom As String, sTo As String)
    If LenB(sFrom) = 0 Then
        pvRaise ucsErrPathAccess
    End If
    pvCheckName sFrom
    pvCheckFile CopyFile(StrPtr(sFrom), StrPtr(sTo), 0)
End Sub

Public Function OwnFileDateTime(sFile As String) As Date
    Dim uData           As WIN32_FIND_DATA
    Dim uLocal          As FILETIME
    Dim aTime(0 To 7)   As Integer

    pvFindFile sFile, uData
    Call FileTimeToLocalFileTime(uData.LastWriteTime, uLocal)
    Call FileTimeToSystemTime(uLocal, aTime(0))
    Call SystemTimeToVariantTime(aTime(0), OwnFileDateTime)
End Function

Public Function OwnFileLen(sFile As String) As Long
    Dim uData           As WIN32_FIND_DATA

    pvFindFile sFile, uData
    OwnFileLen = uData.SizeLow
End Function

Private Sub pvFindFile(sFile As String, uData As WIN32_FIND_DATA)
    Dim hFind           As LongPtr

    pvCheckName sFile
    hFind = FindFirstFile(StrPtr(sFile), uData)
    If hFind = INVALID_HANDLE Then
        pvCheckFile 0
    End If
    Call FindClose(hFind)
End Sub

'--- only the name of one file
Private Sub pvCheckName(sFile As String)
    If InStr(sFile, "*") <> 0 Or InStr(sFile, "?") <> 0 Then
        pvRaise ucsErrBadFile
    ElseIf LenB(sFile) = 0 Then
        pvRaise ucsErrFileNotFound
    End If
End Sub

Public Function OwnGetAttr(sFile As String) As Long
    pvCheckName sFile
    OwnGetAttr = GetFileAttributes(StrPtr(sFile))
    pvCheckFile OwnGetAttr <> -1
    '--- only the ones that VB6 knows
    OwnGetAttr = OwnGetAttr And LNG_ALL_ATTRIBUTES
End Function

Public Sub OwnSetAttr(sFile As String, ByVal lAttributes As Long)
    If (lAttributes And Not LNG_SET_ATTRIBUTES) <> 0 Then
        pvRaise ucsErrInvalidCall
    End If
    pvCheckFile SetFileAttributes(StrPtr(sFile), IIf(lAttributes = 0, FILE_ATTRIBUTE_NORMAL, lAttributes))
End Sub

Public Sub OwnKill(sFile As String)
    Dim uData           As WIN32_FIND_DATA
    Dim hFind           As LongPtr
    Dim sFolder         As String
    Dim sName           As String
    Dim bFound          As Boolean
    Dim lResult         As Long

#If DIRECT Then
    If IsFileOpen(sFile) Then
        CheckError ucsErrFileOpen
    End If
#End If
    sFolder = Left$(sFile, InStrRev(Replace(sFile, "/", "\"), "\"))
    hFind = FindFirstFile(StrPtr(sFile), uData)
    If hFind = INVALID_HANDLE Then
        pvRaise ucsErrFileNotFound
    End If
    Do
        If (uData.Attributes And (FILE_ATTRIBUTE_DIRECTORY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)) = 0 Then
            bFound = True
            sName = sFolder & pvGetName(uData)
            lResult = DeleteFile(StrPtr(sName))
            If lResult = 0 Then
                Exit Do
            End If
        End If
    Loop While FindNextFile(hFind, uData) <> 0
    If bFound Then
        pvCheckFile lResult
    End If
    Call FindClose(hFind)
    If Not bFound Then
        pvRaise ucsErrFileNotFound
    End If
End Sub

Private Function pvGetName(uData As WIN32_FIND_DATA) As String
    pvGetName = String$(lstrlen(VarPtr(uData.FileName(0))), 0)
    Call CopyMemory(StrPtr(pvGetName), VarPtr(uData.FileName(0)), LenB(pvGetName))
End Function

'--- the next file when there is no pattern
Public Function OwnDir(vPattern As Variant, ByVal lAttributes As Long) As String
    Dim sPattern        As String

    If IsMissing(vPattern) Then
        pvCheckArgument m_hFind <> 0
        If FindNextFile(m_hFind, m_uFind) = 0 Then
            pvEndSearch
            Exit Function
        End If
    Else
        pvEndSearch
        sPattern = vPattern
        If (lAttributes And vbVolume) <> 0 Then
            Exit Function
        End If
        If Len(sPattern) = 0 Or Right$(sPattern, 1) = "\" Or Right$(sPattern, 1) = "/" Or Right$(sPattern, 1) = ":" Then
            sPattern = sPattern & "*.*"
        End If
        m_lAttributes = lAttributes And (FILE_ATTRIBUTE_DIRECTORY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM)
        m_hFind = FindFirstFile(StrPtr(sPattern), m_uFind)
        If m_hFind = INVALID_HANDLE Then
            m_hFind = 0
            pvCheckPattern Err.LastDllError
            Exit Function
        End If
    End If
    Do While (m_uFind.Attributes And (FILE_ATTRIBUTE_DIRECTORY Or FILE_ATTRIBUTE_HIDDEN Or FILE_ATTRIBUTE_SYSTEM) And Not m_lAttributes) <> 0
        If FindNextFile(m_hFind, m_uFind) = 0 Then
            pvEndSearch
            Exit Function
        End If
    Loop
    OwnDir = pvGetName(m_uFind)
End Function

Private Sub pvEndSearch()
    If m_hFind <> 0 Then
        Call FindClose(m_hFind)
        m_hFind = 0
    End If
End Sub

'--- a name that cannot be one is an error, a folder that does not exist is not
Private Sub pvCheckPattern(ByVal lError As Long)
    If lError = ERROR_INVALID_NAME Then
        pvRaise ucsErrBadFile
    ElseIf lError = ERROR_NOT_READY Then
        pvRaise ucsErrDiskNotReady
    End If
End Sub

'--- settings

Private Function pvGetSettingsKey(sApp As String, sSection As String) As String
    pvGetSettingsKey = STR_SETTINGS & sApp
    If LenB(sSection) <> 0 Then
        pvGetSettingsKey = pvGetSettingsKey & "\" & sSection
    End If
End Function

Public Function OwnGetSetting(sApp As String, sSection As String, sKey As String, sDefault As String) As String
    Dim hKey            As LongPtr
    Dim lType           As Long
    Dim lSize           As Long

    pvCheckArgument LenB(sApp) <> 0 And LenB(sSection) <> 0 And LenB(sKey) <> 0
    OwnGetSetting = sDefault
    If RegOpenKeyEx(HKEY_CURRENT_USER, StrPtr(pvGetSettingsKey(sApp, sSection)), 0, KEY_READ, hKey) <> 0 Then
        Exit Function
    End If
    If RegQueryValueEx(hKey, StrPtr(sKey), 0, lType, 0, lSize) = 0 And lType = REG_SZ Then
        OwnGetSetting = String$(lSize \ 2 + 1, 0)
        Call RegQueryValueEx(hKey, StrPtr(sKey), 0, lType, StrPtr(OwnGetSetting), lSize)
        OwnGetSetting = pvCutText(OwnGetSetting)
    End If
    Call RegCloseKey(hKey)
End Function

Public Sub OwnSaveSetting(sApp As String, sSection As String, sKey As String, sValue As String)
    Dim hKey            As LongPtr
    Dim lResult         As Long

    pvCheckArgument LenB(sApp) <> 0 And LenB(sSection) <> 0 And LenB(sKey) <> 0
    lResult = RegCreateKeyEx(HKEY_CURRENT_USER, StrPtr(pvGetSettingsKey(sApp, sSection)), 0, 0, 0, KEY_ALL_ACCESS, 0, hKey, 0)
    If lResult = 0 Then
        lResult = RegSetValueEx(hKey, StrPtr(sKey), 0, REG_SZ, StrPtr(sValue & vbNullChar), LenB(sValue) + 2)
        Call RegCloseKey(hKey)
    End If
    pvCheckArgument lResult = 0
End Sub

'--- the whole section without a key, all sections without a section. A section inside of a section stays
Public Sub OwnDeleteSetting(sApp As String, sSection As String, sKey As String)
    Dim hKey            As LongPtr
    Dim lResult         As Long

    pvCheckArgument LenB(sApp) <> 0
    If LenB(sKey) = 0 Then
        pvCheckArgument pvDeleteKey(pvGetSettingsKey(sApp, sSection), LenB(sSection) = 0)
        Exit Sub
    End If
    lResult = RegOpenKeyEx(HKEY_CURRENT_USER, StrPtr(pvGetSettingsKey(sApp, sSection)), 0, KEY_ALL_ACCESS, hKey)
    If lResult = 0 Then
        lResult = RegDeleteValue(hKey, StrPtr(sKey))
        Call RegCloseKey(hKey)
    End If
    pvCheckArgument lResult = 0
End Sub

Private Function pvDeleteKey(sPath As String, ByVal bSections As Boolean) As Boolean
    Dim hKey            As LongPtr
    Dim sName           As String

    If RegOpenKeyEx(HKEY_CURRENT_USER, StrPtr(sPath), 0, KEY_ALL_ACCESS, hKey) <> 0 Then
        Exit Function
    End If
    pvDeleteKey = True
    Do While pvDeleteKey And bSections
        sName = String$(LNG_MAX_PATH, 0)
        If RegEnumKey(hKey, 0, StrPtr(sName), LNG_MAX_PATH) <> 0 Then
            Exit Do
        End If
        pvDeleteKey = pvDeleteKey(sPath & "\" & pvCutText(sName), False)
    Loop
    Call RegCloseKey(hKey)
    If pvDeleteKey Then
        pvDeleteKey = (RegDeleteKey(HKEY_CURRENT_USER, StrPtr(sPath)) = 0)
    End If
End Function

'--- the system

'--- the value of a variable by its name, or the whole variable by its number
Public Function OwnEnviron(vName As Variant) As String
    Dim lpStart         As LongPtr
    Dim lpText          As LongPtr
    Dim lIdx            As Long
    Dim lSize           As Long

    If VarType(vName) = vbString Then
        pvCheckArgument LenB(CStr(vName)) <> 0
        lSize = GetEnvironmentVariable(StrPtr(CStr(vName)), 0, 0)
        If lSize > 0 Then
            OwnEnviron = String$(lSize - 1, 0)
            Call GetEnvironmentVariable(StrPtr(CStr(vName)), StrPtr(OwnEnviron), lSize)
        End If
        Exit Function
    End If
    pvCheckArgument CLng(vName) > 0 And CLng(vName) < 256
    lpStart = GetEnvironmentStrings()
    lpText = lpStart
    '--- the current folders of the drives start with =
    Do While lstrlen(lpText) <> 0
        If Not pvStartsWith(lpText, "=") Then
            lIdx = lIdx + 1
            If lIdx = CLng(vName) Then
                Exit Do
            End If
        End If
        lpText = lpText + 2 * lstrlen(lpText) + 2
    Loop
    OwnEnviron = String$(lstrlen(lpText), 0)
    Call CopyMemory(StrPtr(OwnEnviron), lpText, LenB(OwnEnviron))
    Call FreeEnvironmentStrings(lpStart)
End Function

Private Function pvStartsWith(ByVal lpText As LongPtr, sChar As String) As Boolean
    Dim nChar           As Integer

    Call CopyMemory(VarPtr(nChar), lpText, 2)
    pvStartsWith = (nChar = AscW(sChar))
End Function

Public Sub OwnBeep()
    Call MessageBeep(0)
End Sub

Public Function OwnDoEvents() As Integer
    Dim uMsg            As MSG

    Do While PeekMessage(uMsg, 0, 0, 0, PM_REMOVE) <> 0
        If uMsg.Message = WM_QUIT Then
            Call PostQuitMessage(CLng(uMsg.wParam))
            Exit Do
        End If
        Call TranslateMessage(uMsg)
        Call DispatchMessage(uMsg)
    Loop
    Call Sleep(0)
End Function

Public Function OwnShell(sCommand As String, ByVal lWindow As Long) As Double
    Dim uStart          As STARTUPINFO
    Dim uProcess        As PROCESS_INFORMATION
    Dim sCopy           As String

    pvCheckArgument lWindow >= 0 And lWindow <= SW_RESTORE And LenB(sCommand) <> 0
    uStart.cb = LenB(uStart)
    uStart.Flags = STARTF_USESHOWWINDOW
    uStart.ShowWindow = lWindow
    '--- Windows can write in the command
    sCopy = sCommand & vbNullChar
    If CreateProcess(0, StrPtr(sCopy), 0, 0, 0, NORMAL_PRIORITY_CLASS, 0, 0, uStart, uProcess) = 0 Then
        Select Case Err.LastDllError
        Case ERROR_FILE_NOT_FOUND
            pvRaise ucsErrFileNotFound
        Case ERROR_PATH_NOT_FOUND
            pvRaise ucsErrPathNotFound
        Case Else
            pvRaise ucsErrInvalidCall
        End Select
    End If
    Call CloseHandle(uProcess.hThread)
    Call CloseHandle(uProcess.hProcess)
    OwnShell = uProcess.ProcessId
    If OwnShell < 0 Then
        OwnShell = OwnShell + 4294967296#
    End If
End Function

'--- a title, the start of one or the number of a process
Public Sub OwnAppActivate(sTitle As String, ByVal bWait As Boolean)
    m_sTitle = UCase$(sTitle)
    m_hFound = 0
    m_lProcess = 0
    If IsNumeric(sTitle) Then
        If CDbl(sTitle) > 0 And CDbl(sTitle) < 2147483648# Then
            m_lProcess = CDbl(sTitle)
        End If
    End If
    m_bExact = True
    Call EnumWindows(AddressOf pvCheckWindow, 0)
    If m_hFound = 0 Then
        m_bExact = False
        Call EnumWindows(AddressOf pvCheckWindow, 0)
    End If
    pvCheckArgument m_hFound <> 0
    Call SetForegroundWindow(m_hFound)
End Sub

Private Function pvCheckWindow(ByVal hWnd As LongPtr, ByVal lParam As LongPtr) As Long
    Dim lProcess        As Long
    Dim sTitle          As String

    pvCheckWindow = 1
    If IsWindowVisible(hWnd) = 0 Then
        Exit Function
    End If
    If m_lProcess <> 0 Then
        Call GetWindowThreadProcessId(hWnd, lProcess)
        If lProcess = m_lProcess Then
            m_hFound = hWnd
        End If
    Else
        sTitle = UCase$(pvGetWindowText(hWnd))
        If m_bExact And sTitle = m_sTitle Or Not m_bExact And Left$(sTitle, Len(m_sTitle)) = m_sTitle And LenB(m_sTitle) <> 0 Then
            m_hFound = hWnd
        End If
    End If
    If m_hFound <> 0 Then
        pvCheckWindow = 0
    End If
End Function

Private Function pvGetWindowText(ByVal hWnd As LongPtr) As String
    pvGetWindowText = String$(GetWindowTextLength(hWnd) + 1, 0)
    pvGetWindowText = Left$(pvGetWindowText, GetWindowText(hWnd, StrPtr(pvGetWindowText), Len(pvGetWindowText)))
End Function

'--- keys

Public Sub OwnSendKeys(sKeys As String, ByVal bWait As Boolean)
    Dim lPos            As Long

    lPos = 1
    Do While lPos <= Len(sKeys)
        pvSendKey sKeys, lPos, 0
    Loop
    If bWait Then
        OwnDoEvents
    End If
End Sub

'--- one key or a group in brackets. lShift has values of UcsShiftEnum
Private Sub pvSendKey(sKeys As String, lPos As Long, ByVal lShift As Long)
    Dim sChar           As String
    Dim lEnd            As Long
    Dim aParts()        As String
    Dim lCount          As Long
    Dim lKey            As Long
    Dim lIdx            As Long

    sChar = Mid$(sKeys, lPos, 1)
    lPos = lPos + 1
    Select Case sChar
    Case "+"
        pvSendKey sKeys, lPos, lShift Or ucsShtShift
    Case "^"
        pvSendKey sKeys, lPos, lShift Or ucsShtCtrl
    Case "%"
        pvSendKey sKeys, lPos, lShift Or ucsShtAlt
    Case "~"
        pvPressKey VK_RETURN, lShift
    Case "("
        Do While lPos <= Len(sKeys) And Mid$(sKeys, lPos, 1) <> ")"
            pvSendKey sKeys, lPos, lShift
        Loop
        pvCheckArgument lPos <= Len(sKeys)
        lPos = lPos + 1
    Case "{"
        lEnd = InStr(lPos + 1, sKeys, "}")
        pvCheckArgument lEnd <> 0
        aParts = Split(Mid$(sKeys, lPos, lEnd - lPos), " ")
        lPos = lEnd + 1
        lCount = 1
        If UBound(aParts) = 1 Then
            lCount = Val(aParts(1))
        End If
        lKey = pvFindKey(UCase$(aParts(0)))
        If lKey = 0 Then
            pvCheckArgument Len(aParts(0)) = 1
            lKey = VkKeyScan(AscW(aParts(0)))
        End If
        For lIdx = 1 To lCount
            pvPressKey lKey, lShift
        Next
    Case ""
        pvCheckArgument False
    Case Else
        pvPressKey VkKeyScan(AscW(sChar)), lShift
    End Select
End Sub

Private Function pvFindKey(sName As String) As Long
    Const STR_KEYS      As String = " BACKSPACE:8 BS:8 BKSP:8 BREAK:3 CAPSLOCK:20 DELETE:46 DEL:46 DOWN:40 END:35 ENTER:13 ESC:27 ESCAPE:27 HELP:47 HOME:36 INSERT:45 INS:45 LEFT:37 NUMLOCK:144 PGDN:34 PGUP:33 PRTSC:44 RIGHT:39 SCROLLLOCK:145 TAB:9 UP:38 "
    Dim lPos            As Long

    lPos = InStr(STR_KEYS, " " & sName & ":")
    If lPos > 0 Then
        pvFindKey = Val(Mid$(STR_KEYS, lPos + Len(sName) + 2, 3))
    ElseIf sName Like "F#" Or sName Like "F1#" Then
        pvFindKey = VK_F1 - 1 + Val(Mid$(sName, 2))
    End If
End Function

'--- the high byte of the key has what must be held for this character
Private Sub pvPressKey(ByVal lKey As Long, ByVal lShift As Long)
    Dim lFlags          As Long

    pvCheckArgument lKey <> -1
    lShift = lShift Or lKey \ &H100
    lKey = lKey And &HFF
    pvHoldKeys lShift, 0
    Select Case lKey
    Case VK_PRIOR To VK_DOWN, VK_INSERT, VK_DELETE
        lFlags = KEYEVENTF_EXTENDEDKEY
    End Select
    Call KeyboardEvent(lKey, MapVirtualKey(lKey, 0) And &HFF, lFlags, 0)
    Call KeyboardEvent(lKey, MapVirtualKey(lKey, 0) And &HFF, lFlags Or KEYEVENTF_KEYUP, 0)
    pvHoldKeys lShift, KEYEVENTF_KEYUP
End Sub

Private Sub pvHoldKeys(ByVal lShift As Long, ByVal lFlags As Long)
    If (lShift And ucsShtShift) <> 0 Then
        Call KeyboardEvent(VK_SHIFT, 0, lFlags, 0)
    End If
    If (lShift And ucsShtCtrl) <> 0 Then
        Call KeyboardEvent(VK_CONTROL, 0, lFlags, 0)
    End If
    If (lShift And ucsShtAlt) <> 0 Then
        Call KeyboardEvent(VK_MENU, 0, lFlags, 0)
    End If
End Sub

'--- messages

Public Function OwnMsgBox(sPrompt As String, ByVal lButtons As Long, vTitle As Variant, vHelpFile As Variant, vContext As Variant) As Long
    Dim sTitle          As String

#If DIRECT Then
    sTitle = "@Title@"
    If LenB(sTitle) = 0 Then
        sTitle = OwnGetProgramFile()
        sTitle = Mid$(sTitle, InStrRev(sTitle, "\") + 1)
        sTitle = Left$(sTitle, InStrRev(sTitle, ".") - 1)
    End If
#Else
    sTitle = App.Title
#End If
    If Not IsMissing(vTitle) Then
        sTitle = vTitle
    End If
    If (lButtons And MB_TYPEMASK) > MB_RETRYCANCEL Then
        lButtons = lButtons And Not MB_TYPEMASK
    End If
    OwnMsgBox = MessageBox(GetActiveWindow(), StrPtr(sPrompt), StrPtr(sTitle), lButtons Or MB_TASKMODAL)
    pvCheckArgument OwnMsgBox <> 0
End Function

'--- X and Y are in twips
Public Function OwnInputBox(sPrompt As String, sTitle As String, sDefault As String, vX As Variant, vY As Variant) As String
    Dim aTemplate(0 To 1023) As Integer
    Dim lSize           As Long
    Dim aPlace(0 To 1)  As Long

    aPlace(0) = -1
    If Not IsMissing(vX) And Not IsMissing(vY) Then
        aPlace(0) = CLng(vX)
        aPlace(1) = CLng(vY)
    End If
    pvAddLong aTemplate, lSize, WS_POPUP Or WS_CAPTION Or WS_SYSMENU Or DS_MODALFRAME Or DS_SETFONT
    pvAddLong aTemplate, lSize, 0
    pvAddNumbers aTemplate, lSize, Array(4, 0, 0, 238, 74, 0, 0)
    pvAddText aTemplate, lSize, sTitle
    pvAddNumbers aTemplate, lSize, Array(8)
    pvAddText aTemplate, lSize, "MS Shell Dlg"
    pvAddItem aTemplate, lSize, WS_VISIBLE Or SS_NOPREFIX, Array(6, 6, 178, 45, LNG_PROMPT_ID), LNG_STATIC_CLASS, vbNullString
    pvAddItem aTemplate, lSize, WS_VISIBLE Or WS_TABSTOP Or WS_BORDER Or ES_AUTOHSCROLL, Array(6, 56, 226, 12, LNG_EDIT_ID), LNG_EDIT_CLASS, vbNullString
    pvAddItem aTemplate, lSize, WS_VISIBLE Or WS_TABSTOP Or WS_GROUP Or BS_DEFPUSHBUTTON, Array(192, 6, 40, 14, IDOK), LNG_BUTTON_CLASS, "OK"
    pvAddItem aTemplate, lSize, WS_VISIBLE Or WS_TABSTOP Or WS_GROUP, Array(192, 23, 40, 14, IDCANCEL), LNG_BUTTON_CLASS, "Cancel"
    m_sPrompt = sPrompt
    m_sInput = sDefault
    m_bInputDone = False
    Call DialogBoxIndirectParam(0, VarPtr(aTemplate(0)), GetActiveWindow(), AddressOf pvHandleInputBox, VarPtr(aPlace(0)))
    If m_bInputDone Then
        OwnInputBox = m_sInput
    End If
End Function

Private Sub pvAddLong(aTemplate() As Integer, lSize As Long, ByVal lValue As Long)
    Call CopyMemory(VarPtr(aTemplate(lSize)), VarPtr(lValue), 4)
    lSize = lSize + 2
End Sub

Private Sub pvAddNumbers(aTemplate() As Integer, lSize As Long, vNumbers As Variant)
    Dim lIdx            As Long

    For lIdx = 0 To UBound(vNumbers)
        aTemplate(lSize) = vNumbers(lIdx)
        lSize = lSize + 1
    Next
End Sub

Private Sub pvAddText(aTemplate() As Integer, lSize As Long, sText As String)
    Call CopyMemory(VarPtr(aTemplate(lSize)), StrPtr(sText), LenB(sText))
    lSize = lSize + Len(sText) + 1
End Sub

Private Sub pvAddItem(aTemplate() As Integer, lSize As Long, ByVal lStyle As Long, vPlace As Variant, ByVal lClass As Long, sText As String)
    lSize = lSize + (lSize And 1)
    pvAddLong aTemplate, lSize, lStyle Or WS_CHILD
    pvAddLong aTemplate, lSize, 0
    pvAddNumbers aTemplate, lSize, vPlace
    pvAddNumbers aTemplate, lSize, Array(-1, lClass)
    pvAddText aTemplate, lSize, sText
    lSize = lSize + 1
End Sub

Private Function pvHandleInputBox(ByVal hDlg As LongPtr, ByVal lMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim aPlace(0 To 1)  As Long
    Dim uPlace          As RECT
    Dim uSize           As RECT

    Select Case lMsg
    Case WM_INITDIALOG
        Call CopyMemory(VarPtr(aPlace(0)), lParam, 8)
        If aPlace(0) >= 0 Then
            uPlace.Left = aPlace(0) \ LNG_TWIPS_PER_PIXEL
            uPlace.Top = aPlace(1) \ LNG_TWIPS_PER_PIXEL
        Else
            '--- in the middle, at a third of the height
            Call SystemParametersInfo(SPI_GETWORKAREA, 0, uPlace, 0)
            Call GetWindowRect(hDlg, uSize)
            uPlace.Left = (uPlace.Left + uPlace.Right - uSize.Right + uSize.Left) \ 2
            uPlace.Top = uPlace.Top + (uPlace.Bottom - uPlace.Top - uSize.Bottom + uSize.Top) \ 3
        End If
        Call SetWindowPos(hDlg, 0, uPlace.Left, uPlace.Top, 0, 0, SWP_NOSIZE Or SWP_NOZORDER)
        Call SetWindowText(GetDlgItem(hDlg, LNG_PROMPT_ID), StrPtr(m_sPrompt))
        Call SetWindowText(GetDlgItem(hDlg, LNG_EDIT_ID), StrPtr(m_sInput))
        Call SendMessage(GetDlgItem(hDlg, LNG_EDIT_ID), EM_SETSEL, 0, -1)
        pvHandleInputBox = 1
    Case WM_COMMAND
        Select Case wParam And &HFFFF&
        Case IDOK
            m_sInput = pvGetWindowText(GetDlgItem(hDlg, LNG_EDIT_ID))
            m_bInputDone = True
            Call EndDialog(hDlg, 1)
        Case IDCANCEL
            Call EndDialog(hDlg, 1)
        End Select
        pvHandleInputBox = 1
    End Select
End Function

'--- objects

Private Sub pvSetId(uId As UUID, ByVal lData1 As Long, ByVal lData2 As Long, ByVal lData3 As Long, ByVal lData4 As Long)
    uId.Data1 = lData1
    uId.Data2 = lData2
    uId.Data3 = lData3
    uId.Data4 = lData4
End Sub

Private Sub pvFindClass(sClass As String, uClass As UUID)
    If CLSIDFromProgID(StrPtr(sClass), uClass) < 0 Then
        pvRaise ucsErrCannotCreate
    End If
End Sub

Public Function OwnCreateObject(sClass As String, sServer As String) As Object
    Dim uClass          As UUID
    Dim uObject         As UUID
    Dim uServer         As COSERVERINFO
    Dim uResult         As MULTI_QI

    pvFindClass sClass, uClass
    '--- IDispatch
    pvSetId uObject, &H20400, 0, &HC0, &H46000000
    If LenB(sServer) = 0 Then
        If CoCreateInstance(uClass, 0, CLSCTX_LOCAL, uObject, OwnCreateObject) < 0 Then
            pvRaise ucsErrCannotCreate
        End If
    Else
        uServer.Name = StrPtr(sServer)
        uResult.Iid = VarPtr(uObject)
        If CoCreateInstanceEx(uClass, 0, CLSCTX_REMOTE_SERVER, uServer, 1, uResult) < 0 Then
            pvRaise ucsErrCannotCreate
        End If
        Set OwnCreateObject = uResult.Itf
    End If
End Function

Public Function OwnGetObject(vPath As Variant, vClass As Variant) As Object
    Dim uClass          As UUID
    Dim uObject         As UUID

    pvSetId uObject, &H20400, 0, &HC0, &H46000000
    If IsMissing(vPath) Then
        If IsMissing(vClass) Then
            pvRaise ucsErrTypeMismatch
        End If
        pvFindClass CStr(vClass), uClass
        If GetActiveObject(uClass, 0, OwnGetObject) < 0 Then
            pvRaise ucsErrCannotCreate
        End If
    ElseIf LenB(CStr(vPath)) = 0 And Not IsMissing(vClass) Then
        Set OwnGetObject = OwnCreateObject(CStr(vClass), vbNullString)
    ElseIf CoGetObject(StrPtr(CStr(vPath)), 0, uObject, OwnGetObject) < 0 Then
        pvRaise ucsErrNoClassFile
    End If
End Function

'--- pictures

'--- an empty picture without a file
Public Function OwnLoadPicture(vFile As Variant, vSize As Variant, vColors As Variant, vX As Variant, vY As Variant) As Object
    Dim uPicture        As PICTDESC
    Dim uObject         As UUID
    Dim sFile           As String
    Dim lError          As Long

    If Not IsMissing(vFile) Then
        If VarType(vFile) = vbObject Then
            '--- what LoadResPicture and Clipboard.GetData return
            Set OwnLoadPicture = vFile
            Exit Function
        End If
        sFile = vFile
    End If
    If LenB(sFile) = 0 Then
        uPicture.Size = LenB(uPicture)
        '--- IPictureDisp
        pvSetId uObject, &H7BF80981, &H101ABF32, &HAA00BB8B, &HAB0C3000
        Call OleCreatePictureIndirect(uPicture, uObject, 1, OwnLoadPicture)
        Exit Function
    End If
    If GetFileAttributes(StrPtr(sFile)) = -1 Then
        lError = pvGetFileError()
        On Error GoTo 0
        Err.Raise lError, , GetErrorText(lError) & ": '" & sFile & "'"
    End If
    pvCheckArgument pvGetNumber(vColors) >= vbLPDefault And pvGetNumber(vColors) <= vbLPColor
    pvLoadFile sFile, pvGetPictureSize(vSize, vX), pvGetPictureSize(vSize, vY), pvGetNumber(vColors), OwnLoadPicture
End Function

'--- the name of the file is a Variant by value, which takes four places. For x64 it is the address of a Variant
Private Sub pvLoadFile(sFile As String, ByVal lWidth As Long, ByVal lHeight As Long, ByVal lColors As Long, oPicture As Object)
    Dim hResult         As Long
#If Win64 Then
    Dim vFile           As Variant

    vFile = sFile
    hResult = OleLoadPictureFileEx(vFile, lWidth, lHeight, lColors, oPicture)
#Else

    hResult = OleLoadPictureFileEx(vbString, 0, StrPtr(sFile), 0, lWidth, lHeight, lColors, oPicture)
#End If
    If hResult < 0 Then
        pvRaise ucsErrInvalidPicture
    End If
End Sub

Private Function pvGetNumber(vValue As Variant) As Long
    If Not IsMissing(vValue) Then
        pvGetNumber = vValue
    End If
End Function

'--- vbLPSmall and so on, the exact size is only for vbLPCustom
Private Function pvGetPictureSize(vSize As Variant, vExact As Variant) As Long
    Select Case pvGetNumber(vSize)
    Case vbLPSmall
        If Not IsMissing(vSize) Then
            pvGetPictureSize = GetSystemMetrics(SM_CXSMICON)
        End If
    Case vbLPSmallShell
        pvGetPictureSize = GetSystemMetrics(SM_CXSMICON)
    Case vbLPLarge, vbLPLargeShell
        pvGetPictureSize = GetSystemMetrics(SM_CXICON)
    Case vbLPCustom
        pvGetPictureSize = pvGetNumber(vExact)
    Case Else
        pvRaise ucsErrInvalidCall
    End Select
End Function

Public Sub OwnSavePicture(oPicture As Object, sFile As String)
    Dim hResult         As Long

    If oPicture Is Nothing Then
        pvRaise ucsErrInvalidValue
    End If
    hResult = OleSavePictureFile(ObjPtr(oPicture), StrPtr(sFile))
    If hResult < 0 Then
        '--- CTL_E_xxx has the number of the error in its low half
        pvRaise IIf((hResult And LNG_FACILITY_MASK) = LNG_FACILITY_VB, hResult And &HFFFF&, ucsErrPathAccess)
    End If
End Sub

'--- values

Public Function OwnError(vNumber As Variant) As String
    Dim lNumber         As Long

    If IsMissing(vNumber) Then
        OwnError = Err.Description
        Exit Function
    End If
    lNumber = vNumber
    If (lNumber And LNG_FACILITY_MASK) = LNG_FACILITY_VB Then
        lNumber = lNumber And &HFFFF&
    ElseIf lNumber > LNG_MAX_ERROR Then
        pvRaise ucsErrOverflow
    End If
    '--- the numbers from 1000 up are errors of the compiler
    If lNumber < 0 Or lNumber >= ucsErrAssertion Then
        lNumber = ucsErrAssertion - 1
    End If
    If lNumber <> 0 Then
        OwnError = GetErrorText(lNumber)
    End If
End Function

#If OWN Then
'--- Err is part of own.h, which has no texts
Public Function OwnErrDescription() As String
    Call CopyErrorText(VarPtr(OwnErrDescription))
    If LenB(OwnErrDescription) = 0 And GetErrorNumber() <> 0 Then
        OwnErrDescription = OwnError(GetErrorNumber())
    End If
End Function
#End If

Public Function OwnCVErr(ByVal lNumber As Long) As Variant
    Dim aSlot(0 To 5)   As Long

    pvCheckArgument lNumber >= 0 And lNumber <= LNG_MAX_ERROR
    aSlot(0) = VT_ERROR
    If lNumber <> 0 Then
        aSlot(LNG_VARIANT_DATA) = LNG_FACILITY_VB Or lNumber
    End If
    Call CopyMemory(VarPtr(OwnCVErr), VarPtr(aSlot(0)), LNG_VARIANT_SIZE)
End Function

Public Function OwnTypeName(vValue As Variant) As String
    Dim lKind           As Long

#If DIRECT Then
    If GetVariantClass(VarPtr(vValue), VarPtr(OwnTypeName)) <> 0 Then
        Exit Function
    End If
#End If
    lKind = VarType(vValue)
    If IsObject(vValue) Then
        OwnTypeName = pvGetClassName(vValue)
    ElseIf (lKind And vbArray) <> 0 Then
        OwnTypeName = pvGetKindName(lKind And Not vbArray) & "()"
    Else
        OwnTypeName = pvGetKindName(lKind)
    End If
End Function

Private Function pvGetKindName(ByVal lKind As Long) As String
    Const STR_NAMES     As String = "Empty Null Integer Long Single Double Currency Date String Object Error Boolean Variant Unknown Decimal"

    If lKind = vbByte Then
        pvGetKindName = "Byte"
    ElseIf lKind <= vbDecimal Then
        pvGetKindName = Split(STR_NAMES)(lKind)
    Else
        pvRaise ucsErrInvalidVariable
    End If
End Function

'--- the class that the object names, or else its default interface without an underscore
Private Function pvGetClassName(vValue As Variant) As String
    Const IDX_GET_CLASS_INFO As Long = 3
    Const IDX_GET_TYPE_INFO As Long = 4
    Const IDX_GET_DOCUMENTATION As Long = 12
    Dim oObject         As Object
    Dim lpObject        As LongPtr
    Dim lpProvide       As LongPtr
    Dim lpInfo          As LongPtr
    Dim uObject         As UUID
    Dim sName           As String

    Set oObject = vValue
    If oObject Is Nothing Then
        pvGetClassName = "Nothing"
        Exit Function
    End If
#If OWN Then
    If IsCollection(ObjPtr(oObject)) <> 0 Then
        pvGetClassName = "Collection"
        Exit Function
    End If
#End If
#If DIRECT = 0 Then
    lpObject = ObjPtr(oObject)
    '--- a Variant can have an object without IDispatch
    pvSetId uObject, &H20400, 0, &HC0, &H46000000
    If CallInterface(lpObject, IDX_QUERY_INTERFACE, VarPtr(uObject), VarPtr(lpProvide)) < 0 Or lpProvide = 0 Then
        pvGetClassName = "Unknown"
        Exit Function
    End If
    CallInterface lpProvide, IDX_RELEASE
    lpProvide = 0
    pvGetClassName = "Object"
    '--- IProvideClassInfo
    pvSetId uObject, &HB196B283, &H101ABAB4, &HAA009CB6, &H71D3400
    If CallInterface(lpObject, IDX_QUERY_INTERFACE, VarPtr(uObject), VarPtr(lpProvide)) >= 0 And lpProvide <> 0 Then
        CallInterface lpProvide, IDX_GET_CLASS_INFO, VarPtr(lpInfo)
        CallInterface lpProvide, IDX_RELEASE
    End If
    If lpInfo = 0 Then
        CallInterface lpObject, IDX_GET_TYPE_INFO, 0, GetUserDefaultLCID(), VarPtr(lpInfo)
    End If
    If lpInfo <> 0 Then
        CallInterface lpInfo, IDX_GET_DOCUMENTATION, -1, VarPtr(sName), 0, 0, 0
        CallInterface lpInfo, IDX_RELEASE
        If Left$(sName, 1) = "_" Then
            sName = Mid$(sName, 2)
        End If
        If LenB(sName) <> 0 Then
            pvGetClassName = sName
        End If
    End If
#End If
End Function
