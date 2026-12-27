Attribute VB_Name = "mdOpcodes"
'=========================================================================
'
' VeryBasic
'
' Bytecode instructions. Generated from build/opcodes.txt, do not edit
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsDataTypeEnum
    ucsTypNone = -1
    ucsTypBool = 0
    ucsTypByte = 1
    ucsTypInt = 2
    ucsTypLong = 3
    ucsTypPtr = 4
    ucsTypSng = 5
    ucsTypDbl = 6
    ucsTypCur = 7
    ucsTypDate = 8
    ucsTypStr = 9
    ucsTypObj = 10
    ucsTypVar = 11
End Enum

Public Enum UcsOperandEnum
    ucsOpdNone = 0
    ucsOpdValue = 1
    ucsOpdConst = 2
    ucsOpdSlot = 3
    ucsOpdGlobal = 4
    ucsOpdTarget = 5
    ucsOpdProc = 6
    ucsOpdBuiltin = 7
    ucsOpdType = 8
End Enum

Public Enum UcsOpcodeEnum
    '--- flow
    ucsOpcNop = &H0
    ucsOpcStmt = &H1
    ucsOpcJump = &H2
    ucsOpcJumpIf = &H3
    ucsOpcJumpIfNot = &H4
    ucsOpcCall = &H5
    ucsOpcCallBuiltin = &H6
    ucsOpcRet = &H7
    ucsOpcEnd = &HC
    '--- addresses
    ucsOpcPushLocalRef = &H8
    ucsOpcPushGlobalRef = &H9
    ucsOpcPushParamRef = &HA
    '--- constants and stack
    ucsOpcPushBool = &H10
    ucsOpcPushByte = &H11
    ucsOpcPushInt = &H12
    ucsOpcPushLong = &H13
    ucsOpcPushSng = &H15
    ucsOpcPushDbl = &H16
    ucsOpcPushCur = &H17
    ucsOpcPushDate = &H18
    ucsOpcPushStr = &H19
    ucsOpcPopBool = &H20
    ucsOpcPopByte = &H21
    ucsOpcPopInt = &H22
    ucsOpcPopLong = &H23
    ucsOpcPopSng = &H25
    ucsOpcPopDbl = &H26
    ucsOpcPopCur = &H27
    ucsOpcPopDate = &H28
    ucsOpcPopStr = &H29
    '--- variables
    ucsOpcLoadLocalBool = &H30
    ucsOpcLoadLocalByte = &H31
    ucsOpcLoadLocalInt = &H32
    ucsOpcLoadLocalLong = &H33
    ucsOpcLoadLocalSng = &H35
    ucsOpcLoadLocalDbl = &H36
    ucsOpcLoadLocalCur = &H37
    ucsOpcLoadLocalDate = &H38
    ucsOpcLoadLocalStr = &H39
    ucsOpcStoreLocalBool = &H40
    ucsOpcStoreLocalByte = &H41
    ucsOpcStoreLocalInt = &H42
    ucsOpcStoreLocalLong = &H43
    ucsOpcStoreLocalSng = &H45
    ucsOpcStoreLocalDbl = &H46
    ucsOpcStoreLocalCur = &H47
    ucsOpcStoreLocalDate = &H48
    ucsOpcStoreLocalStr = &H49
    ucsOpcLoadGlobalBool = &H50
    ucsOpcLoadGlobalByte = &H51
    ucsOpcLoadGlobalInt = &H52
    ucsOpcLoadGlobalLong = &H53
    ucsOpcLoadGlobalSng = &H55
    ucsOpcLoadGlobalDbl = &H56
    ucsOpcLoadGlobalCur = &H57
    ucsOpcLoadGlobalDate = &H58
    ucsOpcLoadGlobalStr = &H59
    ucsOpcStoreGlobalBool = &H60
    ucsOpcStoreGlobalByte = &H61
    ucsOpcStoreGlobalInt = &H62
    ucsOpcStoreGlobalLong = &H63
    ucsOpcStoreGlobalSng = &H65
    ucsOpcStoreGlobalDbl = &H66
    ucsOpcStoreGlobalCur = &H67
    ucsOpcStoreGlobalDate = &H68
    ucsOpcStoreGlobalStr = &H69
    ucsOpcLoadRefBool = &H70
    ucsOpcLoadRefByte = &H71
    ucsOpcLoadRefInt = &H72
    ucsOpcLoadRefLong = &H73
    ucsOpcLoadRefSng = &H75
    ucsOpcLoadRefDbl = &H76
    ucsOpcLoadRefCur = &H77
    ucsOpcLoadRefDate = &H78
    ucsOpcLoadRefStr = &H79
    ucsOpcStoreRefBool = &H80
    ucsOpcStoreRefByte = &H81
    ucsOpcStoreRefInt = &H82
    ucsOpcStoreRefLong = &H83
    ucsOpcStoreRefSng = &H85
    ucsOpcStoreRefDbl = &H86
    ucsOpcStoreRefCur = &H87
    ucsOpcStoreRefDate = &H88
    ucsOpcStoreRefStr = &H89
    '--- arithmetic
    ucsOpcAddByte = &H91
    ucsOpcAddInt = &H92
    ucsOpcAddLong = &H93
    ucsOpcAddSng = &H95
    ucsOpcAddDbl = &H96
    ucsOpcAddCur = &H97
    ucsOpcSubByte = &HA1
    ucsOpcSubInt = &HA2
    ucsOpcSubLong = &HA3
    ucsOpcSubSng = &HA5
    ucsOpcSubDbl = &HA6
    ucsOpcSubCur = &HA7
    ucsOpcMulByte = &HB1
    ucsOpcMulInt = &HB2
    ucsOpcMulLong = &HB3
    ucsOpcMulSng = &HB5
    ucsOpcMulDbl = &HB6
    ucsOpcMulCur = &HB7
    ucsOpcDivSng = &HC5
    ucsOpcDivDbl = &HC6
    ucsOpcIDivByte = &HD1
    ucsOpcIDivInt = &HD2
    ucsOpcIDivLong = &HD3
    ucsOpcModByte = &HE1
    ucsOpcModInt = &HE2
    ucsOpcModLong = &HE3
    ucsOpcPowSng = &HF5
    ucsOpcPowDbl = &HF6
    ucsOpcNegInt = &H102
    ucsOpcNegLong = &H103
    ucsOpcNegSng = &H105
    ucsOpcNegDbl = &H106
    ucsOpcNegCur = &H107
    '--- logic
    ucsOpcNotBool = &H110
    ucsOpcNotByte = &H111
    ucsOpcNotInt = &H112
    ucsOpcNotLong = &H113
    ucsOpcAndBool = &H120
    ucsOpcAndByte = &H121
    ucsOpcAndInt = &H122
    ucsOpcAndLong = &H123
    ucsOpcOrBool = &H130
    ucsOpcOrByte = &H131
    ucsOpcOrInt = &H132
    ucsOpcOrLong = &H133
    ucsOpcXorBool = &H140
    ucsOpcXorByte = &H141
    ucsOpcXorInt = &H142
    ucsOpcXorLong = &H143
    ucsOpcEqvBool = &H150
    ucsOpcEqvByte = &H151
    ucsOpcEqvInt = &H152
    ucsOpcEqvLong = &H153
    ucsOpcImpBool = &H160
    ucsOpcImpByte = &H161
    ucsOpcImpInt = &H162
    ucsOpcImpLong = &H163
    '--- comparison
    ucsOpcEqBool = &H170
    ucsOpcEqByte = &H171
    ucsOpcEqInt = &H172
    ucsOpcEqLong = &H173
    ucsOpcEqSng = &H175
    ucsOpcEqDbl = &H176
    ucsOpcEqCur = &H177
    ucsOpcEqDate = &H178
    ucsOpcEqStr = &H179
    ucsOpcNeBool = &H180
    ucsOpcNeByte = &H181
    ucsOpcNeInt = &H182
    ucsOpcNeLong = &H183
    ucsOpcNeSng = &H185
    ucsOpcNeDbl = &H186
    ucsOpcNeCur = &H187
    ucsOpcNeDate = &H188
    ucsOpcNeStr = &H189
    ucsOpcLtBool = &H190
    ucsOpcLtByte = &H191
    ucsOpcLtInt = &H192
    ucsOpcLtLong = &H193
    ucsOpcLtSng = &H195
    ucsOpcLtDbl = &H196
    ucsOpcLtCur = &H197
    ucsOpcLtDate = &H198
    ucsOpcLtStr = &H199
    ucsOpcLeBool = &H1A0
    ucsOpcLeByte = &H1A1
    ucsOpcLeInt = &H1A2
    ucsOpcLeLong = &H1A3
    ucsOpcLeSng = &H1A5
    ucsOpcLeDbl = &H1A6
    ucsOpcLeCur = &H1A7
    ucsOpcLeDate = &H1A8
    ucsOpcLeStr = &H1A9
    ucsOpcGtBool = &H1B0
    ucsOpcGtByte = &H1B1
    ucsOpcGtInt = &H1B2
    ucsOpcGtLong = &H1B3
    ucsOpcGtSng = &H1B5
    ucsOpcGtDbl = &H1B6
    ucsOpcGtCur = &H1B7
    ucsOpcGtDate = &H1B8
    ucsOpcGtStr = &H1B9
    ucsOpcGeBool = &H1C0
    ucsOpcGeByte = &H1C1
    ucsOpcGeInt = &H1C2
    ucsOpcGeLong = &H1C3
    ucsOpcGeSng = &H1C5
    ucsOpcGeDbl = &H1C6
    ucsOpcGeCur = &H1C7
    ucsOpcGeDate = &H1C8
    ucsOpcGeStr = &H1C9
    '--- strings and conversion
    ucsOpcConcat = &HB
    ucsOpcConvBool = &H1D0
    ucsOpcConvByte = &H1D1
    ucsOpcConvInt = &H1D2
    ucsOpcConvLong = &H1D3
    ucsOpcConvSng = &H1D5
    ucsOpcConvDbl = &H1D6
    ucsOpcConvCur = &H1D7
    ucsOpcConvDate = &H1D8
    ucsOpcConvStr = &H1D9
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_BYTECODE_FORMAT        As Long = 1

'=========================================================================
' Functions
'=========================================================================

Public Function GetOpcodeName(ByVal eOpcode As UcsOpcodeEnum) As String
    Select Case eOpcode
    Case ucsOpcNop
        GetOpcodeName = "Nop"
    Case ucsOpcStmt
        GetOpcodeName = "Stmt"
    Case ucsOpcJump
        GetOpcodeName = "Jump"
    Case ucsOpcJumpIf
        GetOpcodeName = "JumpIf"
    Case ucsOpcJumpIfNot
        GetOpcodeName = "JumpIfNot"
    Case ucsOpcCall
        GetOpcodeName = "Call"
    Case ucsOpcCallBuiltin
        GetOpcodeName = "CallBuiltin"
    Case ucsOpcRet
        GetOpcodeName = "Ret"
    Case ucsOpcPushLocalRef
        GetOpcodeName = "PushLocalRef"
    Case ucsOpcPushGlobalRef
        GetOpcodeName = "PushGlobalRef"
    Case ucsOpcPushParamRef
        GetOpcodeName = "PushParamRef"
    Case ucsOpcConcat
        GetOpcodeName = "Concat"
    Case ucsOpcEnd
        GetOpcodeName = "End"
    Case ucsOpcPushBool
        GetOpcodeName = "PushBool"
    Case ucsOpcPushByte
        GetOpcodeName = "PushByte"
    Case ucsOpcPushInt
        GetOpcodeName = "PushInt"
    Case ucsOpcPushLong
        GetOpcodeName = "PushLong"
    Case ucsOpcPushSng
        GetOpcodeName = "PushSng"
    Case ucsOpcPushDbl
        GetOpcodeName = "PushDbl"
    Case ucsOpcPushCur
        GetOpcodeName = "PushCur"
    Case ucsOpcPushDate
        GetOpcodeName = "PushDate"
    Case ucsOpcPushStr
        GetOpcodeName = "PushStr"
    Case ucsOpcPopBool
        GetOpcodeName = "PopBool"
    Case ucsOpcPopByte
        GetOpcodeName = "PopByte"
    Case ucsOpcPopInt
        GetOpcodeName = "PopInt"
    Case ucsOpcPopLong
        GetOpcodeName = "PopLong"
    Case ucsOpcPopSng
        GetOpcodeName = "PopSng"
    Case ucsOpcPopDbl
        GetOpcodeName = "PopDbl"
    Case ucsOpcPopCur
        GetOpcodeName = "PopCur"
    Case ucsOpcPopDate
        GetOpcodeName = "PopDate"
    Case ucsOpcPopStr
        GetOpcodeName = "PopStr"
    Case ucsOpcLoadLocalBool
        GetOpcodeName = "LoadLocalBool"
    Case ucsOpcLoadLocalByte
        GetOpcodeName = "LoadLocalByte"
    Case ucsOpcLoadLocalInt
        GetOpcodeName = "LoadLocalInt"
    Case ucsOpcLoadLocalLong
        GetOpcodeName = "LoadLocalLong"
    Case ucsOpcLoadLocalSng
        GetOpcodeName = "LoadLocalSng"
    Case ucsOpcLoadLocalDbl
        GetOpcodeName = "LoadLocalDbl"
    Case ucsOpcLoadLocalCur
        GetOpcodeName = "LoadLocalCur"
    Case ucsOpcLoadLocalDate
        GetOpcodeName = "LoadLocalDate"
    Case ucsOpcLoadLocalStr
        GetOpcodeName = "LoadLocalStr"
    Case ucsOpcStoreLocalBool
        GetOpcodeName = "StoreLocalBool"
    Case ucsOpcStoreLocalByte
        GetOpcodeName = "StoreLocalByte"
    Case ucsOpcStoreLocalInt
        GetOpcodeName = "StoreLocalInt"
    Case ucsOpcStoreLocalLong
        GetOpcodeName = "StoreLocalLong"
    Case ucsOpcStoreLocalSng
        GetOpcodeName = "StoreLocalSng"
    Case ucsOpcStoreLocalDbl
        GetOpcodeName = "StoreLocalDbl"
    Case ucsOpcStoreLocalCur
        GetOpcodeName = "StoreLocalCur"
    Case ucsOpcStoreLocalDate
        GetOpcodeName = "StoreLocalDate"
    Case ucsOpcStoreLocalStr
        GetOpcodeName = "StoreLocalStr"
    Case ucsOpcLoadGlobalBool
        GetOpcodeName = "LoadGlobalBool"
    Case ucsOpcLoadGlobalByte
        GetOpcodeName = "LoadGlobalByte"
    Case ucsOpcLoadGlobalInt
        GetOpcodeName = "LoadGlobalInt"
    Case ucsOpcLoadGlobalLong
        GetOpcodeName = "LoadGlobalLong"
    Case ucsOpcLoadGlobalSng
        GetOpcodeName = "LoadGlobalSng"
    Case ucsOpcLoadGlobalDbl
        GetOpcodeName = "LoadGlobalDbl"
    Case ucsOpcLoadGlobalCur
        GetOpcodeName = "LoadGlobalCur"
    Case ucsOpcLoadGlobalDate
        GetOpcodeName = "LoadGlobalDate"
    Case ucsOpcLoadGlobalStr
        GetOpcodeName = "LoadGlobalStr"
    Case ucsOpcStoreGlobalBool
        GetOpcodeName = "StoreGlobalBool"
    Case ucsOpcStoreGlobalByte
        GetOpcodeName = "StoreGlobalByte"
    Case ucsOpcStoreGlobalInt
        GetOpcodeName = "StoreGlobalInt"
    Case ucsOpcStoreGlobalLong
        GetOpcodeName = "StoreGlobalLong"
    Case ucsOpcStoreGlobalSng
        GetOpcodeName = "StoreGlobalSng"
    Case ucsOpcStoreGlobalDbl
        GetOpcodeName = "StoreGlobalDbl"
    Case ucsOpcStoreGlobalCur
        GetOpcodeName = "StoreGlobalCur"
    Case ucsOpcStoreGlobalDate
        GetOpcodeName = "StoreGlobalDate"
    Case ucsOpcStoreGlobalStr
        GetOpcodeName = "StoreGlobalStr"
    Case ucsOpcLoadRefBool
        GetOpcodeName = "LoadRefBool"
    Case ucsOpcLoadRefByte
        GetOpcodeName = "LoadRefByte"
    Case ucsOpcLoadRefInt
        GetOpcodeName = "LoadRefInt"
    Case ucsOpcLoadRefLong
        GetOpcodeName = "LoadRefLong"
    Case ucsOpcLoadRefSng
        GetOpcodeName = "LoadRefSng"
    Case ucsOpcLoadRefDbl
        GetOpcodeName = "LoadRefDbl"
    Case ucsOpcLoadRefCur
        GetOpcodeName = "LoadRefCur"
    Case ucsOpcLoadRefDate
        GetOpcodeName = "LoadRefDate"
    Case ucsOpcLoadRefStr
        GetOpcodeName = "LoadRefStr"
    Case ucsOpcStoreRefBool
        GetOpcodeName = "StoreRefBool"
    Case ucsOpcStoreRefByte
        GetOpcodeName = "StoreRefByte"
    Case ucsOpcStoreRefInt
        GetOpcodeName = "StoreRefInt"
    Case ucsOpcStoreRefLong
        GetOpcodeName = "StoreRefLong"
    Case ucsOpcStoreRefSng
        GetOpcodeName = "StoreRefSng"
    Case ucsOpcStoreRefDbl
        GetOpcodeName = "StoreRefDbl"
    Case ucsOpcStoreRefCur
        GetOpcodeName = "StoreRefCur"
    Case ucsOpcStoreRefDate
        GetOpcodeName = "StoreRefDate"
    Case ucsOpcStoreRefStr
        GetOpcodeName = "StoreRefStr"
    Case ucsOpcAddByte
        GetOpcodeName = "AddByte"
    Case ucsOpcAddInt
        GetOpcodeName = "AddInt"
    Case ucsOpcAddLong
        GetOpcodeName = "AddLong"
    Case ucsOpcAddSng
        GetOpcodeName = "AddSng"
    Case ucsOpcAddDbl
        GetOpcodeName = "AddDbl"
    Case ucsOpcAddCur
        GetOpcodeName = "AddCur"
    Case ucsOpcSubByte
        GetOpcodeName = "SubByte"
    Case ucsOpcSubInt
        GetOpcodeName = "SubInt"
    Case ucsOpcSubLong
        GetOpcodeName = "SubLong"
    Case ucsOpcSubSng
        GetOpcodeName = "SubSng"
    Case ucsOpcSubDbl
        GetOpcodeName = "SubDbl"
    Case ucsOpcSubCur
        GetOpcodeName = "SubCur"
    Case ucsOpcMulByte
        GetOpcodeName = "MulByte"
    Case ucsOpcMulInt
        GetOpcodeName = "MulInt"
    Case ucsOpcMulLong
        GetOpcodeName = "MulLong"
    Case ucsOpcMulSng
        GetOpcodeName = "MulSng"
    Case ucsOpcMulDbl
        GetOpcodeName = "MulDbl"
    Case ucsOpcMulCur
        GetOpcodeName = "MulCur"
    Case ucsOpcDivSng
        GetOpcodeName = "DivSng"
    Case ucsOpcDivDbl
        GetOpcodeName = "DivDbl"
    Case ucsOpcIDivByte
        GetOpcodeName = "IDivByte"
    Case ucsOpcIDivInt
        GetOpcodeName = "IDivInt"
    Case ucsOpcIDivLong
        GetOpcodeName = "IDivLong"
    Case ucsOpcModByte
        GetOpcodeName = "ModByte"
    Case ucsOpcModInt
        GetOpcodeName = "ModInt"
    Case ucsOpcModLong
        GetOpcodeName = "ModLong"
    Case ucsOpcPowSng
        GetOpcodeName = "PowSng"
    Case ucsOpcPowDbl
        GetOpcodeName = "PowDbl"
    Case ucsOpcNegInt
        GetOpcodeName = "NegInt"
    Case ucsOpcNegLong
        GetOpcodeName = "NegLong"
    Case ucsOpcNegSng
        GetOpcodeName = "NegSng"
    Case ucsOpcNegDbl
        GetOpcodeName = "NegDbl"
    Case ucsOpcNegCur
        GetOpcodeName = "NegCur"
    Case ucsOpcNotBool
        GetOpcodeName = "NotBool"
    Case ucsOpcNotByte
        GetOpcodeName = "NotByte"
    Case ucsOpcNotInt
        GetOpcodeName = "NotInt"
    Case ucsOpcNotLong
        GetOpcodeName = "NotLong"
    Case ucsOpcAndBool
        GetOpcodeName = "AndBool"
    Case ucsOpcAndByte
        GetOpcodeName = "AndByte"
    Case ucsOpcAndInt
        GetOpcodeName = "AndInt"
    Case ucsOpcAndLong
        GetOpcodeName = "AndLong"
    Case ucsOpcOrBool
        GetOpcodeName = "OrBool"
    Case ucsOpcOrByte
        GetOpcodeName = "OrByte"
    Case ucsOpcOrInt
        GetOpcodeName = "OrInt"
    Case ucsOpcOrLong
        GetOpcodeName = "OrLong"
    Case ucsOpcXorBool
        GetOpcodeName = "XorBool"
    Case ucsOpcXorByte
        GetOpcodeName = "XorByte"
    Case ucsOpcXorInt
        GetOpcodeName = "XorInt"
    Case ucsOpcXorLong
        GetOpcodeName = "XorLong"
    Case ucsOpcEqvBool
        GetOpcodeName = "EqvBool"
    Case ucsOpcEqvByte
        GetOpcodeName = "EqvByte"
    Case ucsOpcEqvInt
        GetOpcodeName = "EqvInt"
    Case ucsOpcEqvLong
        GetOpcodeName = "EqvLong"
    Case ucsOpcImpBool
        GetOpcodeName = "ImpBool"
    Case ucsOpcImpByte
        GetOpcodeName = "ImpByte"
    Case ucsOpcImpInt
        GetOpcodeName = "ImpInt"
    Case ucsOpcImpLong
        GetOpcodeName = "ImpLong"
    Case ucsOpcEqBool
        GetOpcodeName = "EqBool"
    Case ucsOpcEqByte
        GetOpcodeName = "EqByte"
    Case ucsOpcEqInt
        GetOpcodeName = "EqInt"
    Case ucsOpcEqLong
        GetOpcodeName = "EqLong"
    Case ucsOpcEqSng
        GetOpcodeName = "EqSng"
    Case ucsOpcEqDbl
        GetOpcodeName = "EqDbl"
    Case ucsOpcEqCur
        GetOpcodeName = "EqCur"
    Case ucsOpcEqDate
        GetOpcodeName = "EqDate"
    Case ucsOpcEqStr
        GetOpcodeName = "EqStr"
    Case ucsOpcNeBool
        GetOpcodeName = "NeBool"
    Case ucsOpcNeByte
        GetOpcodeName = "NeByte"
    Case ucsOpcNeInt
        GetOpcodeName = "NeInt"
    Case ucsOpcNeLong
        GetOpcodeName = "NeLong"
    Case ucsOpcNeSng
        GetOpcodeName = "NeSng"
    Case ucsOpcNeDbl
        GetOpcodeName = "NeDbl"
    Case ucsOpcNeCur
        GetOpcodeName = "NeCur"
    Case ucsOpcNeDate
        GetOpcodeName = "NeDate"
    Case ucsOpcNeStr
        GetOpcodeName = "NeStr"
    Case ucsOpcLtBool
        GetOpcodeName = "LtBool"
    Case ucsOpcLtByte
        GetOpcodeName = "LtByte"
    Case ucsOpcLtInt
        GetOpcodeName = "LtInt"
    Case ucsOpcLtLong
        GetOpcodeName = "LtLong"
    Case ucsOpcLtSng
        GetOpcodeName = "LtSng"
    Case ucsOpcLtDbl
        GetOpcodeName = "LtDbl"
    Case ucsOpcLtCur
        GetOpcodeName = "LtCur"
    Case ucsOpcLtDate
        GetOpcodeName = "LtDate"
    Case ucsOpcLtStr
        GetOpcodeName = "LtStr"
    Case ucsOpcLeBool
        GetOpcodeName = "LeBool"
    Case ucsOpcLeByte
        GetOpcodeName = "LeByte"
    Case ucsOpcLeInt
        GetOpcodeName = "LeInt"
    Case ucsOpcLeLong
        GetOpcodeName = "LeLong"
    Case ucsOpcLeSng
        GetOpcodeName = "LeSng"
    Case ucsOpcLeDbl
        GetOpcodeName = "LeDbl"
    Case ucsOpcLeCur
        GetOpcodeName = "LeCur"
    Case ucsOpcLeDate
        GetOpcodeName = "LeDate"
    Case ucsOpcLeStr
        GetOpcodeName = "LeStr"
    Case ucsOpcGtBool
        GetOpcodeName = "GtBool"
    Case ucsOpcGtByte
        GetOpcodeName = "GtByte"
    Case ucsOpcGtInt
        GetOpcodeName = "GtInt"
    Case ucsOpcGtLong
        GetOpcodeName = "GtLong"
    Case ucsOpcGtSng
        GetOpcodeName = "GtSng"
    Case ucsOpcGtDbl
        GetOpcodeName = "GtDbl"
    Case ucsOpcGtCur
        GetOpcodeName = "GtCur"
    Case ucsOpcGtDate
        GetOpcodeName = "GtDate"
    Case ucsOpcGtStr
        GetOpcodeName = "GtStr"
    Case ucsOpcGeBool
        GetOpcodeName = "GeBool"
    Case ucsOpcGeByte
        GetOpcodeName = "GeByte"
    Case ucsOpcGeInt
        GetOpcodeName = "GeInt"
    Case ucsOpcGeLong
        GetOpcodeName = "GeLong"
    Case ucsOpcGeSng
        GetOpcodeName = "GeSng"
    Case ucsOpcGeDbl
        GetOpcodeName = "GeDbl"
    Case ucsOpcGeCur
        GetOpcodeName = "GeCur"
    Case ucsOpcGeDate
        GetOpcodeName = "GeDate"
    Case ucsOpcGeStr
        GetOpcodeName = "GeStr"
    Case ucsOpcConvBool
        GetOpcodeName = "ConvBool"
    Case ucsOpcConvByte
        GetOpcodeName = "ConvByte"
    Case ucsOpcConvInt
        GetOpcodeName = "ConvInt"
    Case ucsOpcConvLong
        GetOpcodeName = "ConvLong"
    Case ucsOpcConvSng
        GetOpcodeName = "ConvSng"
    Case ucsOpcConvDbl
        GetOpcodeName = "ConvDbl"
    Case ucsOpcConvCur
        GetOpcodeName = "ConvCur"
    Case ucsOpcConvDate
        GetOpcodeName = "ConvDate"
    Case ucsOpcConvStr
        GetOpcodeName = "ConvStr"
    End Select
End Function

Public Function GetOpcodeOperand(ByVal eOpcode As UcsOpcodeEnum) As UcsOperandEnum
    Select Case eOpcode
    Case ucsOpcPushBool, ucsOpcPushByte, ucsOpcPushInt, ucsOpcPushLong
        GetOpcodeOperand = ucsOpdValue
    Case ucsOpcPushSng, ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate
        GetOpcodeOperand = ucsOpdConst
    Case ucsOpcPushStr
        GetOpcodeOperand = ucsOpdConst
    Case ucsOpcPushLocalRef, ucsOpcPushParamRef, ucsOpcLoadLocalBool, ucsOpcLoadLocalByte
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadLocalInt, ucsOpcLoadLocalLong, ucsOpcLoadLocalSng, ucsOpcLoadLocalDbl
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadLocalCur, ucsOpcLoadLocalDate, ucsOpcLoadLocalStr, ucsOpcStoreLocalBool
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalByte, ucsOpcStoreLocalInt, ucsOpcStoreLocalLong, ucsOpcStoreLocalSng
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalDbl, ucsOpcStoreLocalCur, ucsOpcStoreLocalDate, ucsOpcStoreLocalStr
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefBool, ucsOpcLoadRefByte, ucsOpcLoadRefInt, ucsOpcLoadRefLong
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefSng, ucsOpcLoadRefDbl, ucsOpcLoadRefCur, ucsOpcLoadRefDate
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefStr, ucsOpcStoreRefBool, ucsOpcStoreRefByte, ucsOpcStoreRefInt
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreRefLong, ucsOpcStoreRefSng, ucsOpcStoreRefDbl, ucsOpcStoreRefCur
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreRefDate, ucsOpcStoreRefStr
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcPushGlobalRef, ucsOpcLoadGlobalBool, ucsOpcLoadGlobalByte, ucsOpcLoadGlobalInt
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcLoadGlobalLong, ucsOpcLoadGlobalSng, ucsOpcLoadGlobalDbl, ucsOpcLoadGlobalCur
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcLoadGlobalDate, ucsOpcLoadGlobalStr, ucsOpcStoreGlobalBool, ucsOpcStoreGlobalByte
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcStoreGlobalInt, ucsOpcStoreGlobalLong, ucsOpcStoreGlobalSng, ucsOpcStoreGlobalDbl
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcStoreGlobalCur, ucsOpcStoreGlobalDate, ucsOpcStoreGlobalStr
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcJump, ucsOpcJumpIf, ucsOpcJumpIfNot
        GetOpcodeOperand = ucsOpdTarget
    Case ucsOpcCall
        GetOpcodeOperand = ucsOpdProc
    Case ucsOpcCallBuiltin
        GetOpcodeOperand = ucsOpdBuiltin
    Case ucsOpcConvBool, ucsOpcConvByte, ucsOpcConvInt, ucsOpcConvLong
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcConvSng, ucsOpcConvDbl, ucsOpcConvCur, ucsOpcConvDate
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcConvStr
        GetOpcodeOperand = ucsOpdType
    End Select
End Function
