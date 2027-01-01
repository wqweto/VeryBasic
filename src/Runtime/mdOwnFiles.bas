Attribute VB_Name = "mdOwnFiles"
'=========================================================================
'
' VeryBasic
'
' Statements and functions for files with a number and for resources, with
' mdFileNumbers and mdResourceFile of the compiler. Only programs without a
' VM have this file
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Constants and member variables
'=========================================================================


'=========================================================================
' Functions
'=========================================================================

Public Sub OwnFileOpen(sFile As String, ByVal lMode As Long, ByVal lAccess As Long, ByVal lLock As Long, ByVal lNumber As Long, ByVal lLength As Long)
    CheckError OpenFile(sFile, lMode, lAccess, lLock, lNumber, lLength)
End Sub

'--- the numbers, all files if there are none
Public Sub OwnFileClose(aNumbers() As Variant)
    CheckError CloseFiles(pvGetArray(aNumbers))
End Sub

Public Sub OwnReset()
    CloseAllFiles
End Sub

Public Function OwnEOF(ByVal lNumber As Long) As Boolean
    OwnEOF = pvGetState(ucsBltEOF, lNumber, 1)
End Function

Public Function OwnLoc(ByVal lNumber As Long) As Long
    OwnLoc = pvGetState(ucsBltLoc, lNumber, 1)
End Function

Public Function OwnLOF(ByVal lNumber As Long) As Long
    OwnLOF = pvGetState(ucsBltLOF, lNumber, 1)
End Function

Public Function OwnSeek(ByVal lNumber As Long) As Long
    OwnSeek = pvGetState(ucsBltSeek, lNumber, 1)
End Function

Public Function OwnFileAttr(ByVal lNumber As Long, ByVal lAttribute As Long) As Long
    OwnFileAttr = pvGetState(ucsBltFileAttr, lNumber, lAttribute)
End Function

Private Function pvGetState(ByVal eBuiltin As Long, ByVal lNumber As Long, ByVal lAttribute As Long) As Long
    CheckError GetFileState(eBuiltin, lNumber, lAttribute, pvGetState)
End Function

Public Function OwnFreeFile(ByVal lRange As Long) As Integer
    Dim lResult         As Long

    CheckError GetFreeFile(lRange, lResult)
    OwnFreeFile = lResult
End Function

Public Function OwnInput(ByVal lCount As Long, ByVal lNumber As Long) As String
    CheckError ReadCharacters(lNumber, lCount, False, OwnInput)
End Function

Public Function OwnInputB(ByVal lCount As Long, ByVal lNumber As Long) As String
    CheckError ReadCharacters(lNumber, lCount, True, OwnInputB)
End Function

Public Function OwnFileInput(ByVal lNumber As Long, ByVal lKind As Long) As Variant
    CheckError ReadItem(lNumber, lKind, OwnFileInput)
End Function

Public Function OwnFileLineInput(ByVal lNumber As Long) As String
    CheckError ReadTextLine(lNumber, OwnFileLineInput)
End Function

Public Sub OwnFileLock(ByVal lNumber As Long, ByVal bLock As Boolean, ByVal lFirst As Long, ByVal lLast As Long)
    CheckError LockRange(lNumber, bLock, lFirst, lLast)
End Sub

Public Sub OwnFileRename(sFrom As String, sTo As String)
    CheckError RenameFile(sFrom, sTo)
End Sub

Public Sub OwnFileSeek(ByVal lNumber As Long, ByVal lPosition As Long)
    CheckError SeekFile(lNumber, lPosition)
End Sub

Public Sub OwnFilePrint(ByVal lNumber As Long, ByVal bNewLine As Boolean, aItems() As Variant)
    CheckError PrintText(lNumber, pvFormatPrint(aItems, bNewLine, GetPrintColumn(lNumber), GetPrintWidth(lNumber)))
End Sub

Public Sub OwnFileWidth(ByVal lNumber As Long, ByVal lWidth As Long)
    CheckError SetPrintWidth(lNumber, lWidth)
End Sub

Public Function OwnSpc(ByVal lCount As Long) As Variant
    OwnSpc = MakePrintSpaces(lCount)
End Function

Public Function OwnTab(ByVal lColumn As Long) As Variant
    OwnTab = MakePrintColumn(lColumn)
End Function

Public Sub OwnFileWrite(ByVal lNumber As Long, ByVal bNewLine As Boolean, aItems() As Variant)
    CheckError PrintText(lNumber, FormatWrite(pvGetArray(aItems), bNewLine))
End Sub

'--- Get and Put. The type is a number of the program
Public Sub OwnGetValue(ByVal lNumber As Long, ByVal lRecord As Long, ByVal eType As Long, ByVal lpValue As LongPtr)
    PrepareTypes
    CheckError GetValue(lNumber, lRecord, eType, lpValue)
End Sub

Public Sub OwnPutValue(ByVal lNumber As Long, ByVal lRecord As Long, ByVal eType As Long, ByVal lpValue As LongPtr)
    PrepareTypes
    CheckError PutValue(lNumber, lRecord, eType, lpValue)
End Sub

Private Function pvGetArray(aItems() As Variant) As LongPtr
    pvGetArray = Not Not aItems
End Function

'--- as Debug.Print of VB6: numbers with a space on both sides, a comma goes to the next zone
Private Function pvFormatPrint(aItems() As Variant, ByVal bNewLine As Boolean, ByVal lColumn As Long, ByVal lWidth As Long) As String
    Dim lIdx            As Long
    Dim lError          As Long

    For lIdx = 0 To CountArrayElements(pvGetArray(aItems)) - 1
        lError = 0
        If IsMissing(aItems(lIdx)) Then
            AddPrintMove pvFormatPrint, 0, lColumn, lWidth
        Else
            If VarType(aItems(lIdx)) = vbError Then
                lError = CLng(aItems(lIdx)) And &HFFFF&
            End If
            If IsPrintMove(lError) Then
                AddPrintMove pvFormatPrint, lError, lColumn, lWidth
            Else
                AddPrintItem pvFormatPrint, pvFormatItem(aItems(lIdx)), lColumn, lWidth
            End If
        End If
    Next
    If bNewLine Then
        pvFormatPrint = pvFormatPrint & vbCrLf
    End If
End Function

Private Function pvFormatItem(vItem As Variant) As String
    Select Case VarType(vItem)
    Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
        pvFormatItem = vItem & " "
        If Left$(pvFormatItem, 1) <> "-" Then
            pvFormatItem = " " & pvFormatItem
        End If
    Case vbDate
        pvFormatItem = vItem & " "
    Case vbNull
        pvFormatItem = "Null"
    Case vbError
        pvFormatItem = CStr(vItem)
    Case Else
        pvFormatItem = vItem
    End Select
End Function

'--- resources

Public Function OwnLoadResString(ByVal lId As Long) As String
    CheckError GetResourceString(lId, OwnLoadResString)
End Function

Public Function OwnLoadResData(vId As Variant, vKind As Variant) As Variant
    CheckError GetResourceData(vId, vKind, OwnLoadResData)
End Function

Public Function OwnLoadResPicture(vId As Variant, ByVal nFormat As Integer) As Object
    Dim lpPicture       As LongPtr

    CheckError GetResourcePicture(vId, nFormat, lpPicture)
    g_uMem.Pointers(VarPtr(OwnLoadResPicture) \ 4) = lpPicture
End Function
