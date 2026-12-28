Attribute VB_Name = "mdDisasm"
'=========================================================================
'
' VeryBasic
'
' Readable form of the bytecode
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Functions
'=========================================================================

'--- without the standard library
Public Function FormatProgram(uProgram As UcsProgram) As String
    Dim cLines          As Collection
    Dim lIdx            As Long

    Set cLines = New Collection
    For lIdx = 0 To uProgram.GlobalCount - 1
        If Not IsLibraryFile(uProgram.Files(uProgram.Globals(lIdx).File)) Then
            cLines.Add "Variable " & uProgram.Globals(lIdx).Name & " As " & FormatTypeName(uProgram.Types, uProgram.Globals(lIdx).DataType)
        End If
    Next
    For lIdx = 1 To uProgram.ProcedureCount
        If Not uProgram.Procedures(lIdx).IsLibrary Then
            If cLines.Count > 0 Then
                cLines.Add vbNullString
            End If
            pvFormatProcedure uProgram, uProgram.Procedures(lIdx), cLines
        End If
    Next
    FormatProgram = pvJoinLines(cLines)
End Function

Private Sub pvFormatProcedure(uProgram As UcsProgram, uProcedure As UcsProcedure, cLines As Collection)
    Dim lIdx            As Long
    Dim sText           As String
    Dim lStatement      As Long
    Dim lPos            As Long

    cLines.Add "Procedure " & uProcedure.Name
    For lIdx = 0 To uProcedure.LocalCount - 1
        sText = "Local "
        If lIdx < uProcedure.ParamCount Then
            sText = "Param "
        ElseIf lIdx = uProcedure.ResultSlot Then
            sText = "Result "
        End If
        sText = "  " & sText & pvGetSlotName(uProcedure, lIdx) & " As " & FormatTypeName(uProgram.Types, uProcedure.Locals(lIdx).DataType)
        If uProcedure.Locals(lIdx).IsByRef Then
            sText = sText & " ByRef"
        End If
        cLines.Add sText
    Next
    lStatement = 1
    Do While lPos < uProcedure.CodeSize
        If lStatement <= uProcedure.StatementCount Then
            If uProcedure.Statements(lStatement).Position = lPos Then
                cLines.Add "  line " & uProcedure.Statements(lStatement).Line
                lStatement = lStatement + 1
            End If
        End If
        sText = "    " & Right$("000" & lPos, 4) & "  " & GetOpcodeName(uProcedure.Code(lPos))
        If GetOpcodeOperand(uProcedure.Code(lPos)) <> ucsOpdNone Then
            sText = sText & " " & pvFormatOperand(uProgram, uProcedure, GetOpcodeOperand(uProcedure.Code(lPos)), uProcedure.Code(lPos + 1))
            lPos = lPos + 1
        End If
        cLines.Add sText
        lPos = lPos + 1
    Loop
End Sub

Private Function pvFormatOperand(uProgram As UcsProgram, uProcedure As UcsProcedure, ByVal eOperand As UcsOperandEnum, ByVal lValue As Long) As String
    Select Case eOperand
    Case ucsOpdConst
        If IsArray(uProcedure.Constants(lValue)) Then
            pvFormatOperand = Replace(TypeName(uProcedure.Constants(lValue)), "()", "(" & LBound(uProcedure.Constants(lValue)) & " To " & UBound(uProcedure.Constants(lValue)) & ")")
        ElseIf VarType(uProcedure.Constants(lValue)) = vbString Then
            pvFormatOperand = """" & Replace(Replace(Replace(uProcedure.Constants(lValue), """", """"""), vbCr, "\r"), vbLf, "\n") & """"
        ElseIf IsNull(uProcedure.Constants(lValue)) Then
            pvFormatOperand = "vbNullString"
        Else
            pvFormatOperand = CStr(uProcedure.Constants(lValue))
        End If
    Case ucsOpdSlot
        pvFormatOperand = pvGetSlotName(uProcedure, lValue)
    Case ucsOpdGlobal
        pvFormatOperand = uProgram.Globals(lValue).Name
    Case ucsOpdTarget
        pvFormatOperand = Right$("000" & lValue, 4)
    Case ucsOpdProc
        pvFormatOperand = uProgram.Procedures(lValue).Name
    Case ucsOpdBuiltin
        pvFormatOperand = GetBuiltinName(lValue)
    Case ucsOpdType
        pvFormatOperand = FormatTypeName(uProgram.Types, lValue)
    Case Else
        pvFormatOperand = CStr(lValue)
    End Select
End Function

Private Function pvGetSlotName(uProcedure As UcsProcedure, ByVal lSlot As Long) As String
    pvGetSlotName = uProcedure.Locals(lSlot).Name
    If LenB(pvGetSlotName) = 0 Then
        pvGetSlotName = "#" & lSlot
    End If
End Function

Private Function pvJoinLines(cLines As Collection) As String
    Dim aLines()        As String
    Dim lIdx            As Long
    Dim vElem           As Variant

    ReDim aLines(0 To cLines.Count) As String
    For Each vElem In cLines
        aLines(lIdx) = vElem
        lIdx = lIdx + 1
    Next
    pvJoinLines = Join(aLines, vbCrLf)
End Function
