Attribute VB_Name = "mdBreaks"
'=========================================================================
'
' VeryBasic
'
' Reasons to stop a program that is being debugged: rules of breakpoints,
' data breakpoints and the errors that stop it
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

'--- code that the debugger has compiled. A slot is -1 for a variable that is not used
Public Type UcsEvaluatorType
    Procedure           As Long
    Slots()             As Long
End Type

'--- a change of a watched variable, or its end. Position is in the code of the statement that did it
Public Type UcsChangeType
    Id                  As Long
    IsGone              As Boolean
    OldText             As String
    NewText             As String
    Procedure           As Long
    Position            As Long
End Type

'=========================================================================
' API
'=========================================================================

Private Declare Function ReadProcessMemory Lib "kernel32" (ByVal hProcess As LongPtr, ByVal lpBaseAddress As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As LongPtr, lpNumberOfBytesRead As LongPtr) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_THIS_PROCESS          As Long = -1
Private Const LNG_MAX_KEY               As Long = 65536

'--- breakpoints
Private m_aRules()                  As UcsRuleType
Private m_lRules                    As Long
Private m_aCounts()                 As Long
'--- watches
Private m_aWatches()                As UcsWatchType
Private m_lWatches                  As Long
Private m_aChanges()                As UcsChangeType
Private m_lChanges                  As Long
Private m_bHasNews                  As Boolean
'--- ignored errors
Private m_bIgnoreAll                As Boolean
Private m_aIgnored()                As Long
Private m_lIgnored                  As Long

'--- Hits is the number of the first hit that stops
Private Type UcsRuleType
    Position            As Long
    Id                  As Long
    Hits                As Long
    Condition           As UcsEvaluatorType
    Log                 As UcsEvaluatorType
End Type

'--- Frame is the call whose variables are used, 0 for none. Address finds the variable, without it the text of
'--- Value is compared. Key is the memory of the variable
Private Type UcsWatchType
    Id                  As Long
    Frame               As Long
    DataType            As UcsDataTypeEnum
    Address             As UcsEvaluatorType
    Value               As UcsEvaluatorType
    Location            As LongPtr
    Key                 As String
    Text                As String
    IsActive            As Boolean
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub InitBreaks()
    m_lRules = 0
    ReDim m_aCounts(0 To 0) As Long
    m_lWatches = 0
    ClearChanges
    m_bIgnoreAll = False
    m_lIgnored = 0
End Sub

'--- errors

'--- errors that the program handles do not stop it when they are ignored
Public Sub SetIgnoredErrors(ByVal bAll As Boolean, aNumbers() As Long, ByVal lCount As Long)
    m_bIgnoreAll = bAll
    m_aIgnored = aNumbers
    m_lIgnored = lCount
End Sub

Public Function IsErrorIgnored(ByVal lNumber As Long) As Boolean
    Dim lIdx            As Long

    IsErrorIgnored = m_bIgnoreAll
    For lIdx = 0 To m_lIgnored - 1
        If m_aIgnored(lIdx) = lNumber Then
            IsErrorIgnored = True
        End If
    Next
End Function

'--- breakpoints

Public Sub ClearRules()
    m_lRules = 0
End Sub

'--- the number of hits is kept when the same breakpoint comes again after an edit
Public Sub AddRule(ByVal lPos As Long, ByVal lId As Long, ByVal lHits As Long, uCondition As UcsEvaluatorType, uLog As UcsEvaluatorType)
    m_lRules = m_lRules + 1
    ReDim Preserve m_aRules(1 To m_lRules) As UcsRuleType
    m_aRules(m_lRules).Position = lPos
    m_aRules(m_lRules).Id = lId
    m_aRules(m_lRules).Hits = lHits
    m_aRules(m_lRules).Condition = uCondition
    m_aRules(m_lRules).Log = uLog
    If lId > UBound(m_aCounts) Then
        ReDim Preserve m_aCounts(0 To lId) As Long
    End If
End Sub

'--- False if the program goes on. A condition that fails stops it
Public Function CheckRule(ByVal lPos As Long) As Boolean
    Dim lIdx            As Long
    Dim sText           As String

    CheckRule = True
    For lIdx = 1 To m_lRules
        If m_aRules(lIdx).Position = lPos Then
            Exit For
        End If
    Next
    If lIdx > m_lRules Then
        Exit Function
    End If
    With m_aRules(lIdx)
        If .Condition.Procedure <> 0 Then
            If EvaluateNow(0, .Condition, sText) Then
                If sText = CStr(False) Or sText = "0" Then
                    CheckRule = False
                    Exit Function
                End If
            End If
        End If
        m_aCounts(.Id) = m_aCounts(.Id) + 1
        If m_aCounts(.Id) < .Hits Then
            CheckRule = False
        ElseIf .Log.Procedure <> 0 Then
            If Not EvaluateNow(0, .Log, sText) Then
                sText = "Error: " & sText
            End If
            SendPrintedText sText & vbCrLf
            CheckRule = False
        End If
    End With
End Function

'--- data breakpoints

Public Sub ClearWatches()
    m_lWatches = 0
End Sub

Public Function HasWatches() As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To m_lWatches
        If m_aWatches(lIdx).IsActive Then
            HasWatches = True
        End If
    Next
End Function

'--- the text is the value or the error
Public Function AddWatch(ByVal lId As Long, ByVal lFrame As Long, ByVal eType As UcsDataTypeEnum, uAddress As UcsEvaluatorType, uValue As UcsEvaluatorType, sText As String) As Boolean
    m_lWatches = m_lWatches + 1
    ReDim Preserve m_aWatches(1 To m_lWatches) As UcsWatchType
    With m_aWatches(m_lWatches)
        .Id = lId
        .Frame = lFrame
        .DataType = eType
        .Address = uAddress
        .Value = uValue
    End With
    AddWatch = pvReadWatch(m_lWatches, sText)
    m_aWatches(m_lWatches).IsActive = AddWatch
    m_aWatches(m_lWatches).Text = sText
End Function

'--- after the debugger has changed something while the program was stopped
Public Sub RefreshWatches()
    Dim lIdx            As Long
    Dim sText           As String

    For lIdx = 1 To m_lWatches
        If m_aWatches(lIdx).IsActive Then
            If pvReadWatch(lIdx, sText) Then
                m_aWatches(lIdx).Text = sText
            End If
        End If
    Next
End Sub

'--- notes what the statement at this place has changed. HasNews is True if the program has to stop for it
Public Sub CheckWatches(ByVal lProcedure As Long, ByVal lPosition As Long)
    Dim lIdx            As Long
    Dim lpOld           As LongPtr
    Dim sText           As String

    For lIdx = 1 To m_lWatches
        If m_aWatches(lIdx).IsActive Then
            If pvIsTouched(lIdx) Then
                lpOld = m_aWatches(lIdx).Location
                If Not pvReadWatch(lIdx, sText) Then
                    pvAddChange lIdx, True, vbNullString, lProcedure, lPosition
                ElseIf sText <> m_aWatches(lIdx).Text Or (lpOld <> 0 And lpOld = m_aWatches(lIdx).Location) Then
                    '--- the text of an object or a long one can be the same after a change
                    pvAddChange lIdx, False, sText, lProcedure, lPosition
                    m_bHasNews = True
                End If
            End If
        End If
    Next
End Sub

Public Function HasNews() As Boolean
    HasNews = m_bHasNews
End Function

'--- the variables of a call end with it
Public Sub EndWatches(ByVal lFrame As Long)
    Dim lIdx            As Long

    For lIdx = 1 To m_lWatches
        If m_aWatches(lIdx).IsActive And m_aWatches(lIdx).Frame >= lFrame Then
            pvAddChange lIdx, True, vbNullString, 0, 0
        End If
    Next
End Sub

'--- a running call has moved to new code. The map has the old slot for every new one
Public Sub MoveWatches(ByVal lFrame As Long, aSlotMap() As Long)
    Dim lIdx            As Long
    Dim sText           As String

    For lIdx = 1 To m_lWatches
        With m_aWatches(lIdx)
            If .IsActive And .Frame = lFrame Then
                pvMoveSlots .Address, aSlotMap
                pvMoveSlots .Value, aSlotMap
                If pvReadWatch(lIdx, sText) Then
                    .Text = sText
                Else
                    pvAddChange lIdx, True, vbNullString, 0, 0
                End If
            End If
        End With
    Next
End Sub

Private Sub pvMoveSlots(uEvaluator As UcsEvaluatorType, aSlotMap() As Long)
    Dim lIdx            As Long
    Dim lSlot           As Long
    Dim lFound          As Long

    If uEvaluator.Procedure = 0 Then
        Exit Sub
    End If
    For lIdx = 0 To UBound(uEvaluator.Slots)
        lFound = -1
        For lSlot = 0 To UBound(aSlotMap) - 1
            If aSlotMap(lSlot) = uEvaluator.Slots(lIdx) And aSlotMap(lSlot) >= 0 Then
                lFound = lSlot
            End If
        Next
        uEvaluator.Slots(lIdx) = lFound
    Next
End Sub

Public Function GetChangeCount() As Long
    GetChangeCount = m_lChanges
End Function

Public Sub GetChange(ByVal lIndex As Long, uChange As UcsChangeType)
    uChange = m_aChanges(lIndex)
End Sub

Public Sub ClearChanges()
    m_lChanges = 0
    m_bHasNews = False
End Sub

Private Sub pvAddChange(ByVal lWatch As Long, ByVal bGone As Boolean, sText As String, ByVal lProcedure As Long, ByVal lPosition As Long)
    m_lChanges = m_lChanges + 1
    ReDim Preserve m_aChanges(1 To m_lChanges) As UcsChangeType
    With m_aChanges(m_lChanges)
        .Id = m_aWatches(lWatch).Id
        .IsGone = bGone
        .OldText = m_aWatches(lWatch).Text
        .NewText = sText
        .Procedure = lProcedure
        .Position = lPosition
    End With
    m_aWatches(lWatch).Text = sText
    m_aWatches(lWatch).IsActive = Not bGone
End Sub

'--- a quick look at the memory. False when it is the same as before
Private Function pvIsTouched(ByVal lWatch As Long) As Boolean
    pvIsTouched = True
    If m_aWatches(lWatch).Location <> 0 Then
        pvIsTouched = (pvReadKey(m_aWatches(lWatch).DataType, m_aWatches(lWatch).Location) <> m_aWatches(lWatch).Key)
    End If
End Function

'--- finds the variable again, because it can be in another place now
Private Function pvReadWatch(ByVal lWatch As Long, sText As String) As Boolean
    Dim uEvaluator      As UcsEvaluatorType

    sText = vbNullString
    If m_aWatches(lWatch).Address.Procedure = 0 Then
        uEvaluator = m_aWatches(lWatch).Value
        pvReadWatch = EvaluateNow(m_aWatches(lWatch).Frame, uEvaluator, sText)
        Exit Function
    End If
    uEvaluator = m_aWatches(lWatch).Address
    If EvaluateNow(m_aWatches(lWatch).Frame, uEvaluator, sText) Then
        With m_aWatches(lWatch)
            .Location = sText
            If .Location <> 0 Then
                .Key = pvReadKey(.DataType, .Location)
                sText = FormatMemory(.DataType, .Location)
                pvReadWatch = True
            End If
        End With
    End If
End Function

'--- the bytes of a value, with those of its text. Memory that is not there any more gives an empty key
Private Function pvReadKey(ByVal eType As UcsDataTypeEnum, ByVal lpAddress As LongPtr) As String
    Dim lpText          As LongPtr
    Dim lSize           As Long

    If eType = ucsTypStr Then
        If ReadBytes(lpAddress, VarPtr(lpText), LenB(lpText)) Then
            pvReadKey = "=" & pvReadText(lpText)
        End If
        Exit Function
    End If
    lSize = GetTypeSize(g_aTypes, eType)
    pvReadKey = String$((lSize + 1) \ 2, 0)
    If Not ReadBytes(lpAddress, StrPtr(pvReadKey), lSize) Then
        pvReadKey = vbNullString
    ElseIf eType = ucsTypVar Then
        If AscW(pvReadKey) = vbString Then
            If ReadBytes(lpAddress + 8, VarPtr(lpText), LenB(lpText)) Then
                pvReadKey = "=" & pvReadText(lpText)
            End If
        End If
    End If
End Function

Private Function pvReadText(ByVal lpText As LongPtr) As String
    Dim lSize           As Long

    If lpText <> 0 Then
        If ReadBytes(lpText - 4, VarPtr(lSize), 4) Then
            If lSize > LNG_MAX_KEY Or lSize < 0 Then
                lSize = LNG_MAX_KEY
            End If
            pvReadText = String$((lSize + 1) \ 2, 0)
            If Not ReadBytes(lpText, StrPtr(pvReadText), lSize) Then
                pvReadText = vbNullString
            End If
        End If
    End If
End Function

'--- False when there is no memory at this address
Public Function ReadBytes(ByVal lpAddress As LongPtr, ByVal lpBuffer As LongPtr, ByVal lSize As Long) As Boolean
    Dim lRead           As LongPtr

    If lSize = 0 Then
        ReadBytes = True
    Else
        ReadBytes = (ReadProcessMemory(LNG_THIS_PROCESS, lpAddress, lpBuffer, lSize, lRead) <> 0)
    End If
End Function
