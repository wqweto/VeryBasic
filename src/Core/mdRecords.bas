Attribute VB_Name = "mdRecords"
'=========================================================================
'
' VeryBasic
'
' UDTs of the program in a Variant. Windows copies and releases them with
' the methods of IRecordInfo, which every such Variant has beside the
' address of its UDT
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' API
'=========================================================================

'--- results of methods
Private Const S_OK                          As Long = 0
Private Const E_NOTIMPL                     As Long = &H80004001

Private Declare Sub FillMemory Lib "kernel32" Alias "RtlFillMemory" (ByVal lpDestination As LongPtr, ByVal cbLength As LongPtr, ByVal bytFill As Byte)
Private Declare Function SysAllocString Lib "oleaut32" (ByVal psz As LongPtr) As LongPtr

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const VT_RECORD             As Long = 36

'--- an object has the address of the table, the number of its references and the type
Private Const LNG_METHODS           As Long = 19
Private Const LNG_OBJECT_SIZE       As Long = 16
Private Const LNG_REFERENCES        As Long = 2
Private Const LNG_TYPE              As Long = 3

Private m_aMethods(0 To LNG_METHODS - 1) As LongPtr

'=========================================================================
' Functions
'=========================================================================

'--- the address of a UDT at the top of the stack becomes a Variant with a copy of it
Public Function MakeRecordVariant(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim lpRecord        As LongPtr
    Dim lpInfo          As LongPtr

    pvInitMethods
    lpRecord = AllocMemory(g_aTypes(eType).Size)
    CopyElements eType, g_uMem.Pointers(lTop), lpRecord, 1
    lpInfo = AllocMemory(LNG_OBJECT_SIZE)
    g_uMem.Pointers(lpInfo \ 4) = VarPtr(m_aMethods(0))
    g_uMem.Longs(lpInfo \ 4 + LNG_REFERENCES) = 1
    g_uMem.Longs(lpInfo \ 4 + LNG_TYPE) = eType
    g_uMem.Longs(lTop) = VT_RECORD
    g_uMem.Longs(lTop + 1) = 0
    g_uMem.Pointers(lTop + LNG_VARIANT_DATA) = lpRecord
    g_uMem.Pointers(lTop + LNG_VARIANT_HIGH) = lpInfo
End Function

'--- the type and the address of a UDT of the program in a Variant
Public Function GetRecord(ByVal lPlace As LongPtr, eType As UcsDataTypeEnum, lpRecord As LongPtr) As Boolean
    Dim lpInfo          As LongPtr

    If g_uMem.Ints(lPlace * 2) = VT_RECORD Then
        lpInfo = g_uMem.Pointers(lPlace + LNG_VARIANT_HIGH)
        If g_uMem.Pointers(lpInfo \ 4) = VarPtr(m_aMethods(0)) Then
            eType = g_uMem.Longs(lpInfo \ 4 + LNG_TYPE)
            lpRecord = g_uMem.Pointers(lPlace + LNG_VARIANT_DATA)
            GetRecord = True
        End If
    End If
End Function

'--- the address of a Variant at the top of the stack becomes that of the UDT in it, error 13 without one of this type
Public Function FindRecord(ByVal eType As UcsDataTypeEnum, ByVal lTop As LongPtr) As UcsErrorEnum
    Dim eFound          As UcsDataTypeEnum
    Dim lpRecord        As LongPtr

    FindRecord = ucsErrTypeMismatch
    If GetRecord(GetVariantTarget(g_uMem.Pointers(lTop)) \ 4, eFound, lpRecord) Then
        If eFound = eType Then
            g_uMem.Pointers(lTop) = lpRecord
            FindRecord = ucsErrNone
        End If
    End If
End Function

'--- the name of the type, empty for other values and for a UDT of another library
Public Function GetRecordTypeName(ByVal lPlace As LongPtr) As String
    Dim eType           As UcsDataTypeEnum
    Dim lpRecord        As LongPtr

    If GetRecord(lPlace, eType, lpRecord) Then
        GetRecordTypeName = g_aTypes(eType).Name
    End If
End Function

Private Sub pvInitMethods()
    If m_aMethods(0) = 0 Then
        m_aMethods(0) = pvGetAddress(AddressOf pvQueryInterface)
        m_aMethods(1) = pvGetAddress(AddressOf pvAddRef)
        m_aMethods(2) = pvGetAddress(AddressOf pvRelease)
        m_aMethods(3) = pvGetAddress(AddressOf pvRecordInit)
        m_aMethods(4) = pvGetAddress(AddressOf pvRecordClear)
        m_aMethods(5) = pvGetAddress(AddressOf pvRecordCopy)
        m_aMethods(6) = pvGetAddress(AddressOf pvGetGuid)
        m_aMethods(7) = pvGetAddress(AddressOf pvGetName)
        m_aMethods(8) = pvGetAddress(AddressOf pvGetSize)
        m_aMethods(9) = pvGetAddress(AddressOf pvGetTypeInfo)
        m_aMethods(10) = pvGetAddress(AddressOf pvGetField)
        m_aMethods(11) = pvGetAddress(AddressOf pvGetFieldNoCopy)
        m_aMethods(12) = pvGetAddress(AddressOf pvPutField)
        m_aMethods(13) = pvGetAddress(AddressOf pvPutField)
        m_aMethods(14) = pvGetAddress(AddressOf pvGetFieldNames)
        m_aMethods(15) = pvGetAddress(AddressOf pvIsMatchingType)
        m_aMethods(16) = pvGetAddress(AddressOf pvRecordCreate)
        m_aMethods(17) = pvGetAddress(AddressOf pvRecordCreateCopy)
        m_aMethods(18) = pvGetAddress(AddressOf pvRecordDestroy)
    End If
End Sub

Private Function pvGetAddress(ByVal lpAddress As LongPtr) As LongPtr
    pvGetAddress = lpAddress
End Function

Private Function pvGetType(ByVal lpThis As LongPtr) As UcsDataTypeEnum
    pvGetType = g_uMem.Longs(lpThis \ 4 + LNG_TYPE)
End Function

'--- methods of IRecordInfo, in the order of its table

Private Function pvQueryInterface(ByVal lpThis As LongPtr, ByVal lpId As LongPtr, ByVal lppObject As LongPtr) As Long
    g_uMem.Pointers(lppObject \ 4) = lpThis
    pvAddRef lpThis
End Function

Private Function pvAddRef(ByVal lpThis As LongPtr) As Long
    pvAddRef = g_uMem.Longs(lpThis \ 4 + LNG_REFERENCES) + 1
    g_uMem.Longs(lpThis \ 4 + LNG_REFERENCES) = pvAddRef
End Function

Private Function pvRelease(ByVal lpThis As LongPtr) As Long
    pvRelease = g_uMem.Longs(lpThis \ 4 + LNG_REFERENCES) - 1
    g_uMem.Longs(lpThis \ 4 + LNG_REFERENCES) = pvRelease
    If pvRelease = 0 Then
        FreeMemory lpThis
    End If
End Function

Private Function pvRecordInit(ByVal lpThis As LongPtr, ByVal lpNew As LongPtr) As Long
    Call FillMemory(lpNew, g_aTypes(pvGetType(lpThis)).Size, 0)
End Function

Private Function pvRecordClear(ByVal lpThis As LongPtr, ByVal lpRecord As LongPtr) As Long
    ReleaseMemory pvGetType(lpThis), lpRecord
End Function

'--- to memory that can have a value already
Private Function pvRecordCopy(ByVal lpThis As LongPtr, ByVal lpFrom As LongPtr, ByVal lpTo As LongPtr) As Long
    CopyItem pvGetType(lpThis), lpFrom, lpTo
End Function

Private Function pvGetGuid(ByVal lpThis As LongPtr, ByVal lpGuid As LongPtr) As Long
    Call FillMemory(lpGuid, LNG_OBJECT_SIZE, 0)
End Function

Private Function pvGetName(ByVal lpThis As LongPtr, ByVal lpName As LongPtr) As Long
    g_uMem.Pointers(lpName \ 4) = SysAllocString(StrPtr(g_aTypes(pvGetType(lpThis)).Name))
End Function

Private Function pvGetSize(ByVal lpThis As LongPtr, ByVal lpSize As LongPtr) As Long
    g_uMem.Longs(lpSize \ 4) = g_aTypes(pvGetType(lpThis)).Size
End Function

Private Function pvGetTypeInfo(ByVal lpThis As LongPtr, ByVal lppInfo As LongPtr) As Long
    g_uMem.Pointers(lppInfo \ 4) = 0
    pvGetTypeInfo = E_NOTIMPL
End Function

Private Function pvGetField(ByVal lpThis As LongPtr, ByVal lpRecord As LongPtr, ByVal lpName As LongPtr, ByVal lpVariant As LongPtr) As Long
    pvGetField = E_NOTIMPL
End Function

Private Function pvGetFieldNoCopy(ByVal lpThis As LongPtr, ByVal lpRecord As LongPtr, ByVal lpName As LongPtr, ByVal lpVariant As LongPtr, ByVal lppArray As LongPtr) As Long
    pvGetFieldNoCopy = E_NOTIMPL
End Function

Private Function pvPutField(ByVal lpThis As LongPtr, ByVal lFlags As Long, ByVal lpRecord As LongPtr, ByVal lpName As LongPtr, ByVal lpVariant As LongPtr) As Long
    pvPutField = E_NOTIMPL
End Function

Private Function pvGetFieldNames(ByVal lpThis As LongPtr, ByVal lpCount As LongPtr, ByVal lpNames As LongPtr) As Long
    g_uMem.Longs(lpCount \ 4) = 0
End Function

Private Function pvIsMatchingType(ByVal lpThis As LongPtr, ByVal lpOther As LongPtr) As Long
    If g_uMem.Pointers(lpOther \ 4) = VarPtr(m_aMethods(0)) Then
        pvIsMatchingType = Abs(pvGetType(lpThis) = pvGetType(lpOther))
    End If
End Function

Private Function pvRecordCreate(ByVal lpThis As LongPtr) As LongPtr
    pvRecordCreate = AllocMemory(g_aTypes(pvGetType(lpThis)).Size)
End Function

Private Function pvRecordCreateCopy(ByVal lpThis As LongPtr, ByVal lpFrom As LongPtr, ByVal lppTo As LongPtr) As Long
    Dim lpRecord        As LongPtr

    lpRecord = pvRecordCreate(lpThis)
    CopyElements pvGetType(lpThis), lpFrom, lpRecord, 1
    g_uMem.Pointers(lppTo \ 4) = lpRecord
    pvRecordCreateCopy = S_OK
End Function

Private Function pvRecordDestroy(ByVal lpThis As LongPtr, ByVal lpRecord As LongPtr) As Long
    If lpRecord <> 0 Then
        ReleaseMemory pvGetType(lpThis), lpRecord
        FreeMemory lpRecord
    End If
End Function
