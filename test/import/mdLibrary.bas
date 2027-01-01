Attribute VB_Name = "mdLibrary"
'--- a type library that only the project knows, code for VBA 7 and an enum that stands for LongPtr
Option Explicit

#Const HasLongLong = (VBA7 <> 0)

Private Enum LongPtr
    vbNullPtr
End Enum

Private Function GetSize() As Long
#If HasLongLong Then
    Dim lSize           As LongLong
#Else
    Dim lSize           As Currency
#End If

    GetSize = LenB(lSize)
End Function

Sub Main()
    Dim lpValue         As LongPtr
    Dim lValue          As Long

    lpValue = vbNullPtr
    Log "pointer " & lpValue & ", size " & GetSize
    MemLong(VarPtr(lValue)) = PaintPart.shpName
    Log "value " & lValue
End Sub
