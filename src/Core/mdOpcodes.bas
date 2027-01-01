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
    ucsTypRec = 12
    ucsTypArr = 13
    ucsTypRef = 15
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
    ucsOpdField = 9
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
    ucsOpcBreak = &HD
    ucsOpcBroken = &HE
    ucsOpcLoopStart = &HF
    ucsOpcLoopCheck = &H1E0
    ucsOpcLoopCheckVar = &H1E1
    ucsOpcStop = &H1E2
    ucsOpcOnError = &H1E3
    ucsOpcOnErrorOff = &H1E4
    ucsOpcOnErrorNext = &H1E5
    ucsOpcResume = &H1E6
    ucsOpcResumeNext = &H1E7
    ucsOpcResumeAt = &H1E8
    ucsOpcSetLine = &H1E9
    ucsOpcTestVar = &H1EA
    ucsOpcFail = &H1EB
    '--- addresses
    ucsOpcPushLocalRef = &H8
    ucsOpcPushGlobalRef = &H9
    ucsOpcPushParamRef = &HA
    ucsOpcFieldRef = &H210
    ucsOpcMeFieldRef = &H211
    ucsOpcObjectFieldRef = &H212
    ucsOpcElementRef = &H213
    ucsOpcFixedRef = &H214
    ucsOpcCheckRef = &H215
    ucsOpcMeNewFieldRef = &H21B
    ucsOpcObjectNewFieldRef = &H21C
    '--- constants and stack
    ucsOpcPushBool = &H10
    ucsOpcPushByte = &H11
    ucsOpcPushInt = &H12
    ucsOpcPushLong = &H13
    ucsOpcPushPtr = &H14
    ucsOpcPushSng = &H15
    ucsOpcPushDbl = &H16
    ucsOpcPushCur = &H17
    ucsOpcPushDate = &H18
    ucsOpcPushStr = &H19
    ucsOpcPopBool = &H20
    ucsOpcPopByte = &H21
    ucsOpcPopInt = &H22
    ucsOpcPopLong = &H23
    ucsOpcPopPtr = &H24
    ucsOpcPopSng = &H25
    ucsOpcPopDbl = &H26
    ucsOpcPopCur = &H27
    ucsOpcPopDate = &H28
    ucsOpcPopStr = &H29
    ucsOpcPopObj = &H2A
    ucsOpcPopVar = &H2B
    ucsOpcPopArr = &H2D
    ucsOpcPushConstRef = &H24C
    ucsOpcPushWide = &H254
    '--- variables
    ucsOpcLoadLocalBool = &H30
    ucsOpcLoadLocalByte = &H31
    ucsOpcLoadLocalInt = &H32
    ucsOpcLoadLocalLong = &H33
    ucsOpcLoadLocalPtr = &H34
    ucsOpcLoadLocalSng = &H35
    ucsOpcLoadLocalDbl = &H36
    ucsOpcLoadLocalCur = &H37
    ucsOpcLoadLocalDate = &H38
    ucsOpcLoadLocalStr = &H39
    ucsOpcLoadLocalObj = &H3A
    ucsOpcLoadLocalVar = &H3B
    ucsOpcLoadLocalArr = &H3D
    ucsOpcStoreLocalBool = &H40
    ucsOpcStoreLocalByte = &H41
    ucsOpcStoreLocalInt = &H42
    ucsOpcStoreLocalLong = &H43
    ucsOpcStoreLocalPtr = &H44
    ucsOpcStoreLocalSng = &H45
    ucsOpcStoreLocalDbl = &H46
    ucsOpcStoreLocalCur = &H47
    ucsOpcStoreLocalDate = &H48
    ucsOpcStoreLocalStr = &H49
    ucsOpcStoreLocalObj = &H4A
    ucsOpcStoreLocalVar = &H4B
    ucsOpcStoreLocalArr = &H4D
    ucsOpcLoadGlobalBool = &H50
    ucsOpcLoadGlobalByte = &H51
    ucsOpcLoadGlobalInt = &H52
    ucsOpcLoadGlobalLong = &H53
    ucsOpcLoadGlobalPtr = &H54
    ucsOpcLoadGlobalSng = &H55
    ucsOpcLoadGlobalDbl = &H56
    ucsOpcLoadGlobalCur = &H57
    ucsOpcLoadGlobalDate = &H58
    ucsOpcLoadGlobalStr = &H59
    ucsOpcLoadGlobalObj = &H5A
    ucsOpcLoadGlobalVar = &H5B
    ucsOpcLoadGlobalArr = &H5D
    ucsOpcStoreGlobalBool = &H60
    ucsOpcStoreGlobalByte = &H61
    ucsOpcStoreGlobalInt = &H62
    ucsOpcStoreGlobalLong = &H63
    ucsOpcStoreGlobalPtr = &H64
    ucsOpcStoreGlobalSng = &H65
    ucsOpcStoreGlobalDbl = &H66
    ucsOpcStoreGlobalCur = &H67
    ucsOpcStoreGlobalDate = &H68
    ucsOpcStoreGlobalStr = &H69
    ucsOpcStoreGlobalObj = &H6A
    ucsOpcStoreGlobalVar = &H6B
    ucsOpcStoreGlobalArr = &H6D
    ucsOpcLoadRefBool = &H70
    ucsOpcLoadRefByte = &H71
    ucsOpcLoadRefInt = &H72
    ucsOpcLoadRefLong = &H73
    ucsOpcLoadRefPtr = &H74
    ucsOpcLoadRefSng = &H75
    ucsOpcLoadRefDbl = &H76
    ucsOpcLoadRefCur = &H77
    ucsOpcLoadRefDate = &H78
    ucsOpcLoadRefStr = &H79
    ucsOpcLoadRefObj = &H7A
    ucsOpcLoadRefVar = &H7B
    ucsOpcLoadRefArr = &H7D
    ucsOpcStoreRefBool = &H80
    ucsOpcStoreRefByte = &H81
    ucsOpcStoreRefInt = &H82
    ucsOpcStoreRefLong = &H83
    ucsOpcStoreRefPtr = &H84
    ucsOpcStoreRefSng = &H85
    ucsOpcStoreRefDbl = &H86
    ucsOpcStoreRefCur = &H87
    ucsOpcStoreRefDate = &H88
    ucsOpcStoreRefStr = &H89
    ucsOpcStoreRefObj = &H8A
    ucsOpcStoreRefVar = &H8B
    ucsOpcStoreRefArr = &H8D
    ucsOpcLoadIndBool = &H1F0
    ucsOpcLoadIndByte = &H1F1
    ucsOpcLoadIndInt = &H1F2
    ucsOpcLoadIndLong = &H1F3
    ucsOpcLoadIndPtr = &H1F4
    ucsOpcLoadIndSng = &H1F5
    ucsOpcLoadIndDbl = &H1F6
    ucsOpcLoadIndCur = &H1F7
    ucsOpcLoadIndDate = &H1F8
    ucsOpcLoadIndStr = &H1F9
    ucsOpcLoadIndObj = &H1FA
    ucsOpcLoadIndVar = &H1FB
    ucsOpcLoadIndArr = &H1FD
    ucsOpcStoreIndBool = &H200
    ucsOpcStoreIndByte = &H201
    ucsOpcStoreIndInt = &H202
    ucsOpcStoreIndLong = &H203
    ucsOpcStoreIndPtr = &H204
    ucsOpcStoreIndSng = &H205
    ucsOpcStoreIndDbl = &H206
    ucsOpcStoreIndCur = &H207
    ucsOpcStoreIndDate = &H208
    ucsOpcStoreIndStr = &H209
    ucsOpcStoreIndObj = &H20A
    ucsOpcStoreIndVar = &H20B
    ucsOpcStoreIndArr = &H20D
    ucsOpcCopyRecord = &H216
    ucsOpcLoadFixed = &H217
    ucsOpcStoreFixed = &H218
    ucsOpcClearLocal = &H219
    ucsOpcStoreRecord = &H21A
    ucsOpcRecordToAnsi = &H24E
    ucsOpcAnsiToRecord = &H24F
    ucsOpcRecordToVar = &H252
    ucsOpcVarRecord = &H253
    '--- arrays
    ucsOpcReDim = &H220
    ucsOpcReDimPreserve = &H221
    ucsOpcErase = &H222
    ucsOpcMakeArray = &H223
    ucsOpcArrayView = &H224
    ucsOpcEachStart = &H225
    ucsOpcEachNext = &H226
    ucsOpcFileGet = &H227
    ucsOpcFilePut = &H228
    ucsOpcArrayLock = &H229
    '--- objects
    ucsOpcPushNothing = &H230
    ucsOpcPushSpecial = &H231
    ucsOpcNewObject = &H232
    ucsOpcEnsureObject = &H233
    ucsOpcCastObject = &H234
    ucsOpcIsSame = &H235
    ucsOpcTypeOf = &H236
    ucsOpcCallMethod = &H237
    ucsOpcCallLate = &H238
    ucsOpcLateIndex = &H239
    ucsOpcLateStore = &H23A
    ucsOpcRefToVar = &H23B
    ucsOpcCastArray = &H23C
    ucsOpcValueVar = &H23D
    ucsOpcCallNative = &H23E
    ucsOpcProcAddress = &H23F
    ucsOpcMethodAddress = &H241
    ucsOpcMoveDown = &H247
    ucsOpcStoreSink = &H248
    ucsOpcNextEvent = &H249
    ucsOpcCallVirtual = &H24A
    ucsOpcStoreSinkElement = &H24B
    ucsOpcErrorValue = &H24D
    ucsOpcTypeOfVar = &H251
    '--- arithmetic
    ucsOpcAddByte = &H91
    ucsOpcAddInt = &H92
    ucsOpcAddLong = &H93
    ucsOpcAddPtr = &H94
    ucsOpcAddSng = &H95
    ucsOpcAddDbl = &H96
    ucsOpcAddCur = &H97
    ucsOpcAddVar = &H9B
    ucsOpcSubByte = &HA1
    ucsOpcSubInt = &HA2
    ucsOpcSubLong = &HA3
    ucsOpcSubPtr = &HA4
    ucsOpcSubSng = &HA5
    ucsOpcSubDbl = &HA6
    ucsOpcSubCur = &HA7
    ucsOpcSubVar = &HAB
    ucsOpcMulByte = &HB1
    ucsOpcMulInt = &HB2
    ucsOpcMulLong = &HB3
    ucsOpcMulPtr = &HB4
    ucsOpcMulSng = &HB5
    ucsOpcMulDbl = &HB6
    ucsOpcMulCur = &HB7
    ucsOpcMulVar = &HBB
    ucsOpcDivSng = &HC5
    ucsOpcDivDbl = &HC6
    ucsOpcDivVar = &HCB
    ucsOpcIDivByte = &HD1
    ucsOpcIDivInt = &HD2
    ucsOpcIDivLong = &HD3
    ucsOpcIDivPtr = &HD4
    ucsOpcIDivVar = &HDB
    ucsOpcModByte = &HE1
    ucsOpcModInt = &HE2
    ucsOpcModLong = &HE3
    ucsOpcModPtr = &HE4
    ucsOpcModVar = &HEB
    ucsOpcPowSng = &HF5
    ucsOpcPowDbl = &HF6
    ucsOpcPowVar = &HFB
    ucsOpcNegInt = &H102
    ucsOpcNegLong = &H103
    ucsOpcNegPtr = &H104
    ucsOpcNegSng = &H105
    ucsOpcNegDbl = &H106
    ucsOpcNegCur = &H107
    ucsOpcNegVar = &H10B
    '--- logic
    ucsOpcNotBool = &H110
    ucsOpcNotByte = &H111
    ucsOpcNotInt = &H112
    ucsOpcNotLong = &H113
    ucsOpcNotPtr = &H114
    ucsOpcNotVar = &H11B
    ucsOpcAndBool = &H120
    ucsOpcAndByte = &H121
    ucsOpcAndInt = &H122
    ucsOpcAndLong = &H123
    ucsOpcAndPtr = &H124
    ucsOpcAndVar = &H12B
    ucsOpcOrBool = &H130
    ucsOpcOrByte = &H131
    ucsOpcOrInt = &H132
    ucsOpcOrLong = &H133
    ucsOpcOrPtr = &H134
    ucsOpcOrVar = &H13B
    ucsOpcXorBool = &H140
    ucsOpcXorByte = &H141
    ucsOpcXorInt = &H142
    ucsOpcXorLong = &H143
    ucsOpcXorPtr = &H144
    ucsOpcXorVar = &H14B
    ucsOpcEqvBool = &H150
    ucsOpcEqvByte = &H151
    ucsOpcEqvInt = &H152
    ucsOpcEqvLong = &H153
    ucsOpcEqvPtr = &H154
    ucsOpcEqvVar = &H15B
    ucsOpcImpBool = &H160
    ucsOpcImpByte = &H161
    ucsOpcImpInt = &H162
    ucsOpcImpLong = &H163
    ucsOpcImpPtr = &H164
    ucsOpcImpVar = &H16B
    '--- comparison
    ucsOpcEqBool = &H170
    ucsOpcEqByte = &H171
    ucsOpcEqInt = &H172
    ucsOpcEqLong = &H173
    ucsOpcEqPtr = &H174
    ucsOpcEqSng = &H175
    ucsOpcEqDbl = &H176
    ucsOpcEqCur = &H177
    ucsOpcEqDate = &H178
    ucsOpcEqStr = &H179
    ucsOpcEqVar = &H17B
    ucsOpcNeBool = &H180
    ucsOpcNeByte = &H181
    ucsOpcNeInt = &H182
    ucsOpcNeLong = &H183
    ucsOpcNePtr = &H184
    ucsOpcNeSng = &H185
    ucsOpcNeDbl = &H186
    ucsOpcNeCur = &H187
    ucsOpcNeDate = &H188
    ucsOpcNeStr = &H189
    ucsOpcNeVar = &H18B
    ucsOpcLtBool = &H190
    ucsOpcLtByte = &H191
    ucsOpcLtInt = &H192
    ucsOpcLtLong = &H193
    ucsOpcLtPtr = &H194
    ucsOpcLtSng = &H195
    ucsOpcLtDbl = &H196
    ucsOpcLtCur = &H197
    ucsOpcLtDate = &H198
    ucsOpcLtStr = &H199
    ucsOpcLtVar = &H19B
    ucsOpcLeBool = &H1A0
    ucsOpcLeByte = &H1A1
    ucsOpcLeInt = &H1A2
    ucsOpcLeLong = &H1A3
    ucsOpcLePtr = &H1A4
    ucsOpcLeSng = &H1A5
    ucsOpcLeDbl = &H1A6
    ucsOpcLeCur = &H1A7
    ucsOpcLeDate = &H1A8
    ucsOpcLeStr = &H1A9
    ucsOpcLeVar = &H1AB
    ucsOpcGtBool = &H1B0
    ucsOpcGtByte = &H1B1
    ucsOpcGtInt = &H1B2
    ucsOpcGtLong = &H1B3
    ucsOpcGtPtr = &H1B4
    ucsOpcGtSng = &H1B5
    ucsOpcGtDbl = &H1B6
    ucsOpcGtCur = &H1B7
    ucsOpcGtDate = &H1B8
    ucsOpcGtStr = &H1B9
    ucsOpcGtVar = &H1BB
    ucsOpcGeBool = &H1C0
    ucsOpcGeByte = &H1C1
    ucsOpcGeInt = &H1C2
    ucsOpcGeLong = &H1C3
    ucsOpcGePtr = &H1C4
    ucsOpcGeSng = &H1C5
    ucsOpcGeDbl = &H1C6
    ucsOpcGeCur = &H1C7
    ucsOpcGeDate = &H1C8
    ucsOpcGeStr = &H1C9
    ucsOpcGeVar = &H1CB
    '--- strings and conversion
    ucsOpcConcat = &HB
    ucsOpcConvBool = &H1D0
    ucsOpcConvByte = &H1D1
    ucsOpcConvInt = &H1D2
    ucsOpcConvLong = &H1D3
    ucsOpcConvPtr = &H1D4
    ucsOpcConvSng = &H1D5
    ucsOpcConvDbl = &H1D6
    ucsOpcConvCur = &H1D7
    ucsOpcConvDate = &H1D8
    ucsOpcConvStr = &H1D9
    ucsOpcConvObj = &H1DA
    ucsOpcConvVar = &H1DB
    ucsOpcConvArr = &H1DD
    ucsOpcAppend = &H1EC
    ucsOpcConcatVar = &H240
    ucsOpcLike = &H242
    ucsOpcLikeText = &H243
    ucsOpcCompareText = &H244
    ucsOpcLateRef = &H245
    ucsOpcVarAddress = &H246
    ucsOpcCompareTyped = &H250
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const LNG_BYTECODE_FORMAT        As Long = 5
Public Const LNG_OPCODE_FAMILY          As Long = &HFF0
Public Const LNG_OPCODE_TYPE            As Long = &HF
Public Const LNG_OPCODE_TYPES           As Long = 16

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
    Case ucsOpcBreak
        GetOpcodeName = "Break"
    Case ucsOpcBroken
        GetOpcodeName = "Broken"
    Case ucsOpcLoopStart
        GetOpcodeName = "LoopStart"
    Case ucsOpcPushBool
        GetOpcodeName = "PushBool"
    Case ucsOpcPushByte
        GetOpcodeName = "PushByte"
    Case ucsOpcPushInt
        GetOpcodeName = "PushInt"
    Case ucsOpcPushLong
        GetOpcodeName = "PushLong"
    Case ucsOpcPushPtr
        GetOpcodeName = "PushPtr"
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
    Case ucsOpcPopPtr
        GetOpcodeName = "PopPtr"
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
    Case ucsOpcPopObj
        GetOpcodeName = "PopObj"
    Case ucsOpcPopVar
        GetOpcodeName = "PopVar"
    Case ucsOpcPopArr
        GetOpcodeName = "PopArr"
    Case ucsOpcLoadLocalBool
        GetOpcodeName = "LoadLocalBool"
    Case ucsOpcLoadLocalByte
        GetOpcodeName = "LoadLocalByte"
    Case ucsOpcLoadLocalInt
        GetOpcodeName = "LoadLocalInt"
    Case ucsOpcLoadLocalLong
        GetOpcodeName = "LoadLocalLong"
    Case ucsOpcLoadLocalPtr
        GetOpcodeName = "LoadLocalPtr"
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
    Case ucsOpcLoadLocalObj
        GetOpcodeName = "LoadLocalObj"
    Case ucsOpcLoadLocalVar
        GetOpcodeName = "LoadLocalVar"
    Case ucsOpcLoadLocalArr
        GetOpcodeName = "LoadLocalArr"
    Case ucsOpcStoreLocalBool
        GetOpcodeName = "StoreLocalBool"
    Case ucsOpcStoreLocalByte
        GetOpcodeName = "StoreLocalByte"
    Case ucsOpcStoreLocalInt
        GetOpcodeName = "StoreLocalInt"
    Case ucsOpcStoreLocalLong
        GetOpcodeName = "StoreLocalLong"
    Case ucsOpcStoreLocalPtr
        GetOpcodeName = "StoreLocalPtr"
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
    Case ucsOpcStoreLocalObj
        GetOpcodeName = "StoreLocalObj"
    Case ucsOpcStoreLocalVar
        GetOpcodeName = "StoreLocalVar"
    Case ucsOpcStoreLocalArr
        GetOpcodeName = "StoreLocalArr"
    Case ucsOpcLoadGlobalBool
        GetOpcodeName = "LoadGlobalBool"
    Case ucsOpcLoadGlobalByte
        GetOpcodeName = "LoadGlobalByte"
    Case ucsOpcLoadGlobalInt
        GetOpcodeName = "LoadGlobalInt"
    Case ucsOpcLoadGlobalLong
        GetOpcodeName = "LoadGlobalLong"
    Case ucsOpcLoadGlobalPtr
        GetOpcodeName = "LoadGlobalPtr"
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
    Case ucsOpcLoadGlobalObj
        GetOpcodeName = "LoadGlobalObj"
    Case ucsOpcLoadGlobalVar
        GetOpcodeName = "LoadGlobalVar"
    Case ucsOpcLoadGlobalArr
        GetOpcodeName = "LoadGlobalArr"
    Case ucsOpcStoreGlobalBool
        GetOpcodeName = "StoreGlobalBool"
    Case ucsOpcStoreGlobalByte
        GetOpcodeName = "StoreGlobalByte"
    Case ucsOpcStoreGlobalInt
        GetOpcodeName = "StoreGlobalInt"
    Case ucsOpcStoreGlobalLong
        GetOpcodeName = "StoreGlobalLong"
    Case ucsOpcStoreGlobalPtr
        GetOpcodeName = "StoreGlobalPtr"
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
    Case ucsOpcStoreGlobalObj
        GetOpcodeName = "StoreGlobalObj"
    Case ucsOpcStoreGlobalVar
        GetOpcodeName = "StoreGlobalVar"
    Case ucsOpcStoreGlobalArr
        GetOpcodeName = "StoreGlobalArr"
    Case ucsOpcLoadRefBool
        GetOpcodeName = "LoadRefBool"
    Case ucsOpcLoadRefByte
        GetOpcodeName = "LoadRefByte"
    Case ucsOpcLoadRefInt
        GetOpcodeName = "LoadRefInt"
    Case ucsOpcLoadRefLong
        GetOpcodeName = "LoadRefLong"
    Case ucsOpcLoadRefPtr
        GetOpcodeName = "LoadRefPtr"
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
    Case ucsOpcLoadRefObj
        GetOpcodeName = "LoadRefObj"
    Case ucsOpcLoadRefVar
        GetOpcodeName = "LoadRefVar"
    Case ucsOpcLoadRefArr
        GetOpcodeName = "LoadRefArr"
    Case ucsOpcStoreRefBool
        GetOpcodeName = "StoreRefBool"
    Case ucsOpcStoreRefByte
        GetOpcodeName = "StoreRefByte"
    Case ucsOpcStoreRefInt
        GetOpcodeName = "StoreRefInt"
    Case ucsOpcStoreRefLong
        GetOpcodeName = "StoreRefLong"
    Case ucsOpcStoreRefPtr
        GetOpcodeName = "StoreRefPtr"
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
    Case ucsOpcStoreRefObj
        GetOpcodeName = "StoreRefObj"
    Case ucsOpcStoreRefVar
        GetOpcodeName = "StoreRefVar"
    Case ucsOpcStoreRefArr
        GetOpcodeName = "StoreRefArr"
    Case ucsOpcAddByte
        GetOpcodeName = "AddByte"
    Case ucsOpcAddInt
        GetOpcodeName = "AddInt"
    Case ucsOpcAddLong
        GetOpcodeName = "AddLong"
    Case ucsOpcAddPtr
        GetOpcodeName = "AddPtr"
    Case ucsOpcAddSng
        GetOpcodeName = "AddSng"
    Case ucsOpcAddDbl
        GetOpcodeName = "AddDbl"
    Case ucsOpcAddCur
        GetOpcodeName = "AddCur"
    Case ucsOpcAddVar
        GetOpcodeName = "AddVar"
    Case ucsOpcSubByte
        GetOpcodeName = "SubByte"
    Case ucsOpcSubInt
        GetOpcodeName = "SubInt"
    Case ucsOpcSubLong
        GetOpcodeName = "SubLong"
    Case ucsOpcSubPtr
        GetOpcodeName = "SubPtr"
    Case ucsOpcSubSng
        GetOpcodeName = "SubSng"
    Case ucsOpcSubDbl
        GetOpcodeName = "SubDbl"
    Case ucsOpcSubCur
        GetOpcodeName = "SubCur"
    Case ucsOpcSubVar
        GetOpcodeName = "SubVar"
    Case ucsOpcMulByte
        GetOpcodeName = "MulByte"
    Case ucsOpcMulInt
        GetOpcodeName = "MulInt"
    Case ucsOpcMulLong
        GetOpcodeName = "MulLong"
    Case ucsOpcMulPtr
        GetOpcodeName = "MulPtr"
    Case ucsOpcMulSng
        GetOpcodeName = "MulSng"
    Case ucsOpcMulDbl
        GetOpcodeName = "MulDbl"
    Case ucsOpcMulCur
        GetOpcodeName = "MulCur"
    Case ucsOpcMulVar
        GetOpcodeName = "MulVar"
    Case ucsOpcDivSng
        GetOpcodeName = "DivSng"
    Case ucsOpcDivDbl
        GetOpcodeName = "DivDbl"
    Case ucsOpcDivVar
        GetOpcodeName = "DivVar"
    Case ucsOpcIDivByte
        GetOpcodeName = "IDivByte"
    Case ucsOpcIDivInt
        GetOpcodeName = "IDivInt"
    Case ucsOpcIDivLong
        GetOpcodeName = "IDivLong"
    Case ucsOpcIDivPtr
        GetOpcodeName = "IDivPtr"
    Case ucsOpcIDivVar
        GetOpcodeName = "IDivVar"
    Case ucsOpcModByte
        GetOpcodeName = "ModByte"
    Case ucsOpcModInt
        GetOpcodeName = "ModInt"
    Case ucsOpcModLong
        GetOpcodeName = "ModLong"
    Case ucsOpcModPtr
        GetOpcodeName = "ModPtr"
    Case ucsOpcModVar
        GetOpcodeName = "ModVar"
    Case ucsOpcPowSng
        GetOpcodeName = "PowSng"
    Case ucsOpcPowDbl
        GetOpcodeName = "PowDbl"
    Case ucsOpcPowVar
        GetOpcodeName = "PowVar"
    Case ucsOpcNegInt
        GetOpcodeName = "NegInt"
    Case ucsOpcNegLong
        GetOpcodeName = "NegLong"
    Case ucsOpcNegPtr
        GetOpcodeName = "NegPtr"
    Case ucsOpcNegSng
        GetOpcodeName = "NegSng"
    Case ucsOpcNegDbl
        GetOpcodeName = "NegDbl"
    Case ucsOpcNegCur
        GetOpcodeName = "NegCur"
    Case ucsOpcNegVar
        GetOpcodeName = "NegVar"
    Case ucsOpcNotBool
        GetOpcodeName = "NotBool"
    Case ucsOpcNotByte
        GetOpcodeName = "NotByte"
    Case ucsOpcNotInt
        GetOpcodeName = "NotInt"
    Case ucsOpcNotLong
        GetOpcodeName = "NotLong"
    Case ucsOpcNotPtr
        GetOpcodeName = "NotPtr"
    Case ucsOpcNotVar
        GetOpcodeName = "NotVar"
    Case ucsOpcAndBool
        GetOpcodeName = "AndBool"
    Case ucsOpcAndByte
        GetOpcodeName = "AndByte"
    Case ucsOpcAndInt
        GetOpcodeName = "AndInt"
    Case ucsOpcAndLong
        GetOpcodeName = "AndLong"
    Case ucsOpcAndPtr
        GetOpcodeName = "AndPtr"
    Case ucsOpcAndVar
        GetOpcodeName = "AndVar"
    Case ucsOpcOrBool
        GetOpcodeName = "OrBool"
    Case ucsOpcOrByte
        GetOpcodeName = "OrByte"
    Case ucsOpcOrInt
        GetOpcodeName = "OrInt"
    Case ucsOpcOrLong
        GetOpcodeName = "OrLong"
    Case ucsOpcOrPtr
        GetOpcodeName = "OrPtr"
    Case ucsOpcOrVar
        GetOpcodeName = "OrVar"
    Case ucsOpcXorBool
        GetOpcodeName = "XorBool"
    Case ucsOpcXorByte
        GetOpcodeName = "XorByte"
    Case ucsOpcXorInt
        GetOpcodeName = "XorInt"
    Case ucsOpcXorLong
        GetOpcodeName = "XorLong"
    Case ucsOpcXorPtr
        GetOpcodeName = "XorPtr"
    Case ucsOpcXorVar
        GetOpcodeName = "XorVar"
    Case ucsOpcEqvBool
        GetOpcodeName = "EqvBool"
    Case ucsOpcEqvByte
        GetOpcodeName = "EqvByte"
    Case ucsOpcEqvInt
        GetOpcodeName = "EqvInt"
    Case ucsOpcEqvLong
        GetOpcodeName = "EqvLong"
    Case ucsOpcEqvPtr
        GetOpcodeName = "EqvPtr"
    Case ucsOpcEqvVar
        GetOpcodeName = "EqvVar"
    Case ucsOpcImpBool
        GetOpcodeName = "ImpBool"
    Case ucsOpcImpByte
        GetOpcodeName = "ImpByte"
    Case ucsOpcImpInt
        GetOpcodeName = "ImpInt"
    Case ucsOpcImpLong
        GetOpcodeName = "ImpLong"
    Case ucsOpcImpPtr
        GetOpcodeName = "ImpPtr"
    Case ucsOpcImpVar
        GetOpcodeName = "ImpVar"
    Case ucsOpcEqBool
        GetOpcodeName = "EqBool"
    Case ucsOpcEqByte
        GetOpcodeName = "EqByte"
    Case ucsOpcEqInt
        GetOpcodeName = "EqInt"
    Case ucsOpcEqLong
        GetOpcodeName = "EqLong"
    Case ucsOpcEqPtr
        GetOpcodeName = "EqPtr"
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
    Case ucsOpcEqVar
        GetOpcodeName = "EqVar"
    Case ucsOpcNeBool
        GetOpcodeName = "NeBool"
    Case ucsOpcNeByte
        GetOpcodeName = "NeByte"
    Case ucsOpcNeInt
        GetOpcodeName = "NeInt"
    Case ucsOpcNeLong
        GetOpcodeName = "NeLong"
    Case ucsOpcNePtr
        GetOpcodeName = "NePtr"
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
    Case ucsOpcNeVar
        GetOpcodeName = "NeVar"
    Case ucsOpcLtBool
        GetOpcodeName = "LtBool"
    Case ucsOpcLtByte
        GetOpcodeName = "LtByte"
    Case ucsOpcLtInt
        GetOpcodeName = "LtInt"
    Case ucsOpcLtLong
        GetOpcodeName = "LtLong"
    Case ucsOpcLtPtr
        GetOpcodeName = "LtPtr"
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
    Case ucsOpcLtVar
        GetOpcodeName = "LtVar"
    Case ucsOpcLeBool
        GetOpcodeName = "LeBool"
    Case ucsOpcLeByte
        GetOpcodeName = "LeByte"
    Case ucsOpcLeInt
        GetOpcodeName = "LeInt"
    Case ucsOpcLeLong
        GetOpcodeName = "LeLong"
    Case ucsOpcLePtr
        GetOpcodeName = "LePtr"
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
    Case ucsOpcLeVar
        GetOpcodeName = "LeVar"
    Case ucsOpcGtBool
        GetOpcodeName = "GtBool"
    Case ucsOpcGtByte
        GetOpcodeName = "GtByte"
    Case ucsOpcGtInt
        GetOpcodeName = "GtInt"
    Case ucsOpcGtLong
        GetOpcodeName = "GtLong"
    Case ucsOpcGtPtr
        GetOpcodeName = "GtPtr"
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
    Case ucsOpcGtVar
        GetOpcodeName = "GtVar"
    Case ucsOpcGeBool
        GetOpcodeName = "GeBool"
    Case ucsOpcGeByte
        GetOpcodeName = "GeByte"
    Case ucsOpcGeInt
        GetOpcodeName = "GeInt"
    Case ucsOpcGeLong
        GetOpcodeName = "GeLong"
    Case ucsOpcGePtr
        GetOpcodeName = "GePtr"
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
    Case ucsOpcGeVar
        GetOpcodeName = "GeVar"
    Case ucsOpcConvBool
        GetOpcodeName = "ConvBool"
    Case ucsOpcConvByte
        GetOpcodeName = "ConvByte"
    Case ucsOpcConvInt
        GetOpcodeName = "ConvInt"
    Case ucsOpcConvLong
        GetOpcodeName = "ConvLong"
    Case ucsOpcConvPtr
        GetOpcodeName = "ConvPtr"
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
    Case ucsOpcConvObj
        GetOpcodeName = "ConvObj"
    Case ucsOpcConvVar
        GetOpcodeName = "ConvVar"
    Case ucsOpcConvArr
        GetOpcodeName = "ConvArr"
    Case ucsOpcLoopCheck
        GetOpcodeName = "LoopCheck"
    Case ucsOpcLoopCheckVar
        GetOpcodeName = "LoopCheckVar"
    Case ucsOpcStop
        GetOpcodeName = "Stop"
    Case ucsOpcOnError
        GetOpcodeName = "OnError"
    Case ucsOpcOnErrorOff
        GetOpcodeName = "OnErrorOff"
    Case ucsOpcOnErrorNext
        GetOpcodeName = "OnErrorNext"
    Case ucsOpcResume
        GetOpcodeName = "Resume"
    Case ucsOpcResumeNext
        GetOpcodeName = "ResumeNext"
    Case ucsOpcResumeAt
        GetOpcodeName = "ResumeAt"
    Case ucsOpcSetLine
        GetOpcodeName = "SetLine"
    Case ucsOpcTestVar
        GetOpcodeName = "TestVar"
    Case ucsOpcFail
        GetOpcodeName = "Fail"
    Case ucsOpcAppend
        GetOpcodeName = "Append"
    Case ucsOpcLoadIndBool
        GetOpcodeName = "LoadIndBool"
    Case ucsOpcLoadIndByte
        GetOpcodeName = "LoadIndByte"
    Case ucsOpcLoadIndInt
        GetOpcodeName = "LoadIndInt"
    Case ucsOpcLoadIndLong
        GetOpcodeName = "LoadIndLong"
    Case ucsOpcLoadIndPtr
        GetOpcodeName = "LoadIndPtr"
    Case ucsOpcLoadIndSng
        GetOpcodeName = "LoadIndSng"
    Case ucsOpcLoadIndDbl
        GetOpcodeName = "LoadIndDbl"
    Case ucsOpcLoadIndCur
        GetOpcodeName = "LoadIndCur"
    Case ucsOpcLoadIndDate
        GetOpcodeName = "LoadIndDate"
    Case ucsOpcLoadIndStr
        GetOpcodeName = "LoadIndStr"
    Case ucsOpcLoadIndObj
        GetOpcodeName = "LoadIndObj"
    Case ucsOpcLoadIndVar
        GetOpcodeName = "LoadIndVar"
    Case ucsOpcLoadIndArr
        GetOpcodeName = "LoadIndArr"
    Case ucsOpcStoreIndBool
        GetOpcodeName = "StoreIndBool"
    Case ucsOpcStoreIndByte
        GetOpcodeName = "StoreIndByte"
    Case ucsOpcStoreIndInt
        GetOpcodeName = "StoreIndInt"
    Case ucsOpcStoreIndLong
        GetOpcodeName = "StoreIndLong"
    Case ucsOpcStoreIndPtr
        GetOpcodeName = "StoreIndPtr"
    Case ucsOpcStoreIndSng
        GetOpcodeName = "StoreIndSng"
    Case ucsOpcStoreIndDbl
        GetOpcodeName = "StoreIndDbl"
    Case ucsOpcStoreIndCur
        GetOpcodeName = "StoreIndCur"
    Case ucsOpcStoreIndDate
        GetOpcodeName = "StoreIndDate"
    Case ucsOpcStoreIndStr
        GetOpcodeName = "StoreIndStr"
    Case ucsOpcStoreIndObj
        GetOpcodeName = "StoreIndObj"
    Case ucsOpcStoreIndVar
        GetOpcodeName = "StoreIndVar"
    Case ucsOpcStoreIndArr
        GetOpcodeName = "StoreIndArr"
    Case ucsOpcFieldRef
        GetOpcodeName = "FieldRef"
    Case ucsOpcMeFieldRef
        GetOpcodeName = "MeFieldRef"
    Case ucsOpcObjectFieldRef
        GetOpcodeName = "ObjectFieldRef"
    Case ucsOpcElementRef
        GetOpcodeName = "ElementRef"
    Case ucsOpcFixedRef
        GetOpcodeName = "FixedRef"
    Case ucsOpcCheckRef
        GetOpcodeName = "CheckRef"
    Case ucsOpcCopyRecord
        GetOpcodeName = "CopyRecord"
    Case ucsOpcLoadFixed
        GetOpcodeName = "LoadFixed"
    Case ucsOpcStoreFixed
        GetOpcodeName = "StoreFixed"
    Case ucsOpcClearLocal
        GetOpcodeName = "ClearLocal"
    Case ucsOpcStoreRecord
        GetOpcodeName = "StoreRecord"
    Case ucsOpcMeNewFieldRef
        GetOpcodeName = "MeNewFieldRef"
    Case ucsOpcObjectNewFieldRef
        GetOpcodeName = "ObjectNewFieldRef"
    Case ucsOpcReDim
        GetOpcodeName = "ReDim"
    Case ucsOpcReDimPreserve
        GetOpcodeName = "ReDimPreserve"
    Case ucsOpcErase
        GetOpcodeName = "Erase"
    Case ucsOpcMakeArray
        GetOpcodeName = "MakeArray"
    Case ucsOpcArrayView
        GetOpcodeName = "ArrayView"
    Case ucsOpcEachStart
        GetOpcodeName = "EachStart"
    Case ucsOpcEachNext
        GetOpcodeName = "EachNext"
    Case ucsOpcFileGet
        GetOpcodeName = "FileGet"
    Case ucsOpcFilePut
        GetOpcodeName = "FilePut"
    Case ucsOpcArrayLock
        GetOpcodeName = "ArrayLock"
    Case ucsOpcPushNothing
        GetOpcodeName = "PushNothing"
    Case ucsOpcPushSpecial
        GetOpcodeName = "PushSpecial"
    Case ucsOpcNewObject
        GetOpcodeName = "NewObject"
    Case ucsOpcEnsureObject
        GetOpcodeName = "EnsureObject"
    Case ucsOpcCastObject
        GetOpcodeName = "CastObject"
    Case ucsOpcIsSame
        GetOpcodeName = "IsSame"
    Case ucsOpcTypeOf
        GetOpcodeName = "TypeOf"
    Case ucsOpcCallMethod
        GetOpcodeName = "CallMethod"
    Case ucsOpcCallLate
        GetOpcodeName = "CallLate"
    Case ucsOpcLateIndex
        GetOpcodeName = "LateIndex"
    Case ucsOpcLateStore
        GetOpcodeName = "LateStore"
    Case ucsOpcRefToVar
        GetOpcodeName = "RefToVar"
    Case ucsOpcCastArray
        GetOpcodeName = "CastArray"
    Case ucsOpcValueVar
        GetOpcodeName = "ValueVar"
    Case ucsOpcCallNative
        GetOpcodeName = "CallNative"
    Case ucsOpcProcAddress
        GetOpcodeName = "ProcAddress"
    Case ucsOpcConcatVar
        GetOpcodeName = "ConcatVar"
    Case ucsOpcMethodAddress
        GetOpcodeName = "MethodAddress"
    Case ucsOpcLike
        GetOpcodeName = "Like"
    Case ucsOpcLikeText
        GetOpcodeName = "LikeText"
    Case ucsOpcCompareText
        GetOpcodeName = "CompareText"
    Case ucsOpcLateRef
        GetOpcodeName = "LateRef"
    Case ucsOpcVarAddress
        GetOpcodeName = "VarAddress"
    Case ucsOpcMoveDown
        GetOpcodeName = "MoveDown"
    Case ucsOpcStoreSink
        GetOpcodeName = "StoreSink"
    Case ucsOpcNextEvent
        GetOpcodeName = "NextEvent"
    Case ucsOpcCallVirtual
        GetOpcodeName = "CallVirtual"
    Case ucsOpcStoreSinkElement
        GetOpcodeName = "StoreSinkElement"
    Case ucsOpcPushConstRef
        GetOpcodeName = "PushConstRef"
    Case ucsOpcErrorValue
        GetOpcodeName = "ErrorValue"
    Case ucsOpcRecordToAnsi
        GetOpcodeName = "RecordToAnsi"
    Case ucsOpcAnsiToRecord
        GetOpcodeName = "AnsiToRecord"
    Case ucsOpcCompareTyped
        GetOpcodeName = "CompareTyped"
    Case ucsOpcTypeOfVar
        GetOpcodeName = "TypeOfVar"
    Case ucsOpcRecordToVar
        GetOpcodeName = "RecordToVar"
    Case ucsOpcVarRecord
        GetOpcodeName = "VarRecord"
    Case ucsOpcPushWide
        GetOpcodeName = "PushWide"
    End Select
End Function

Public Function GetOpcodeOperand(ByVal eOpcode As UcsOpcodeEnum) As UcsOperandEnum
    Select Case eOpcode
    Case ucsOpcPushBool, ucsOpcPushByte, ucsOpcPushInt, ucsOpcPushLong
        GetOpcodeOperand = ucsOpdValue
    Case ucsOpcPushPtr, ucsOpcSetLine, ucsOpcElementRef, ucsOpcMakeArray
        GetOpcodeOperand = ucsOpdValue
    Case ucsOpcPushSpecial, ucsOpcMoveDown, ucsOpcErrorValue, ucsOpcCompareTyped
        GetOpcodeOperand = ucsOpdValue
    Case ucsOpcPushSng, ucsOpcPushDbl, ucsOpcPushCur, ucsOpcPushDate
        GetOpcodeOperand = ucsOpdConst
    Case ucsOpcPushStr, ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateStore
        GetOpcodeOperand = ucsOpdConst
    Case ucsOpcCallNative, ucsOpcLateRef, ucsOpcPushConstRef, ucsOpcPushWide
        GetOpcodeOperand = ucsOpdConst
    Case ucsOpcPushLocalRef, ucsOpcPushParamRef, ucsOpcLoopStart, ucsOpcLoadLocalBool
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadLocalByte, ucsOpcLoadLocalInt, ucsOpcLoadLocalLong, ucsOpcLoadLocalPtr
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadLocalSng, ucsOpcLoadLocalDbl, ucsOpcLoadLocalCur, ucsOpcLoadLocalDate
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadLocalStr, ucsOpcLoadLocalObj, ucsOpcLoadLocalVar, ucsOpcLoadLocalArr
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalBool, ucsOpcStoreLocalByte, ucsOpcStoreLocalInt, ucsOpcStoreLocalLong
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalPtr, ucsOpcStoreLocalSng, ucsOpcStoreLocalDbl, ucsOpcStoreLocalCur
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalDate, ucsOpcStoreLocalStr, ucsOpcStoreLocalObj, ucsOpcStoreLocalVar
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreLocalArr, ucsOpcLoadRefBool, ucsOpcLoadRefByte, ucsOpcLoadRefInt
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefLong, ucsOpcLoadRefPtr, ucsOpcLoadRefSng, ucsOpcLoadRefDbl
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefCur, ucsOpcLoadRefDate, ucsOpcLoadRefStr, ucsOpcLoadRefObj
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoadRefVar, ucsOpcLoadRefArr, ucsOpcStoreRefBool, ucsOpcStoreRefByte
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreRefInt, ucsOpcStoreRefLong, ucsOpcStoreRefPtr, ucsOpcStoreRefSng
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreRefDbl, ucsOpcStoreRefCur, ucsOpcStoreRefDate, ucsOpcStoreRefStr
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcStoreRefObj, ucsOpcStoreRefVar, ucsOpcStoreRefArr, ucsOpcLoopCheck
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcLoopCheckVar, ucsOpcClearLocal, ucsOpcStoreRecord, ucsOpcEachStart
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcEachNext, ucsOpcVarAddress
        GetOpcodeOperand = ucsOpdSlot
    Case ucsOpcPushGlobalRef, ucsOpcLoadGlobalBool, ucsOpcLoadGlobalByte, ucsOpcLoadGlobalInt
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcLoadGlobalLong, ucsOpcLoadGlobalPtr, ucsOpcLoadGlobalSng, ucsOpcLoadGlobalDbl
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcLoadGlobalCur, ucsOpcLoadGlobalDate, ucsOpcLoadGlobalStr, ucsOpcLoadGlobalObj
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcLoadGlobalVar, ucsOpcLoadGlobalArr, ucsOpcStoreGlobalBool, ucsOpcStoreGlobalByte
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcStoreGlobalInt, ucsOpcStoreGlobalLong, ucsOpcStoreGlobalPtr, ucsOpcStoreGlobalSng
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcStoreGlobalDbl, ucsOpcStoreGlobalCur, ucsOpcStoreGlobalDate, ucsOpcStoreGlobalStr
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcStoreGlobalObj, ucsOpcStoreGlobalVar, ucsOpcStoreGlobalArr
        GetOpcodeOperand = ucsOpdGlobal
    Case ucsOpcJump, ucsOpcJumpIf, ucsOpcJumpIfNot, ucsOpcOnError
        GetOpcodeOperand = ucsOpdTarget
    Case ucsOpcResumeAt
        GetOpcodeOperand = ucsOpdTarget
    Case ucsOpcCall, ucsOpcCallMethod, ucsOpcProcAddress, ucsOpcMethodAddress
        GetOpcodeOperand = ucsOpdProc
    Case ucsOpcCallVirtual
        GetOpcodeOperand = ucsOpdProc
    Case ucsOpcCallBuiltin
        GetOpcodeOperand = ucsOpdBuiltin
    Case ucsOpcConvBool, ucsOpcConvByte, ucsOpcConvInt, ucsOpcConvLong
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcConvPtr, ucsOpcConvSng, ucsOpcConvDbl, ucsOpcConvCur
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcConvDate, ucsOpcConvStr, ucsOpcConvObj, ucsOpcConvVar
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcConvArr, ucsOpcFixedRef, ucsOpcCopyRecord, ucsOpcLoadFixed
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcStoreFixed, ucsOpcReDim, ucsOpcReDimPreserve, ucsOpcErase
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcArrayView, ucsOpcFileGet, ucsOpcFilePut, ucsOpcArrayLock
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcNewObject, ucsOpcEnsureObject, ucsOpcCastObject, ucsOpcTypeOf
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcRefToVar, ucsOpcCastArray, ucsOpcStoreSink, ucsOpcStoreSinkElement
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcRecordToAnsi, ucsOpcAnsiToRecord, ucsOpcTypeOfVar, ucsOpcRecordToVar
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcVarRecord
        GetOpcodeOperand = ucsOpdType
    Case ucsOpcFieldRef, ucsOpcMeFieldRef, ucsOpcObjectFieldRef, ucsOpcMeNewFieldRef
        GetOpcodeOperand = ucsOpdField
    Case ucsOpcObjectNewFieldRef
        GetOpcodeOperand = ucsOpdField
    End Select
End Function

'--- number of values taken from the stack, -1 if it depends on the operand
Public Function GetOpcodePops(ByVal eOpcode As UcsOpcodeEnum) As Long
    Select Case eOpcode
    Case ucsOpcCall, ucsOpcCallBuiltin, ucsOpcElementRef, ucsOpcFixedRef
        GetOpcodePops = -1
    Case ucsOpcReDim, ucsOpcReDimPreserve, ucsOpcMakeArray, ucsOpcCallMethod
        GetOpcodePops = -1
    Case ucsOpcCallLate, ucsOpcLateIndex, ucsOpcLateStore, ucsOpcLateRef
        GetOpcodePops = -1
    Case ucsOpcMoveDown, ucsOpcCallVirtual
        GetOpcodePops = -1
    Case ucsOpcJumpIf, ucsOpcJumpIfNot, ucsOpcPopBool, ucsOpcPopByte
        GetOpcodePops = 1
    Case ucsOpcPopInt, ucsOpcPopLong, ucsOpcPopPtr, ucsOpcPopSng
        GetOpcodePops = 1
    Case ucsOpcPopDbl, ucsOpcPopCur, ucsOpcPopDate, ucsOpcPopStr
        GetOpcodePops = 1
    Case ucsOpcPopObj, ucsOpcPopVar, ucsOpcPopArr, ucsOpcStoreLocalBool
        GetOpcodePops = 1
    Case ucsOpcStoreLocalByte, ucsOpcStoreLocalInt, ucsOpcStoreLocalLong, ucsOpcStoreLocalPtr
        GetOpcodePops = 1
    Case ucsOpcStoreLocalSng, ucsOpcStoreLocalDbl, ucsOpcStoreLocalCur, ucsOpcStoreLocalDate
        GetOpcodePops = 1
    Case ucsOpcStoreLocalStr, ucsOpcStoreLocalObj, ucsOpcStoreLocalVar, ucsOpcStoreLocalArr
        GetOpcodePops = 1
    Case ucsOpcStoreGlobalBool, ucsOpcStoreGlobalByte, ucsOpcStoreGlobalInt, ucsOpcStoreGlobalLong
        GetOpcodePops = 1
    Case ucsOpcStoreGlobalPtr, ucsOpcStoreGlobalSng, ucsOpcStoreGlobalDbl, ucsOpcStoreGlobalCur
        GetOpcodePops = 1
    Case ucsOpcStoreGlobalDate, ucsOpcStoreGlobalStr, ucsOpcStoreGlobalObj, ucsOpcStoreGlobalVar
        GetOpcodePops = 1
    Case ucsOpcStoreGlobalArr, ucsOpcStoreRefBool, ucsOpcStoreRefByte, ucsOpcStoreRefInt
        GetOpcodePops = 1
    Case ucsOpcStoreRefLong, ucsOpcStoreRefPtr, ucsOpcStoreRefSng, ucsOpcStoreRefDbl
        GetOpcodePops = 1
    Case ucsOpcStoreRefCur, ucsOpcStoreRefDate, ucsOpcStoreRefStr, ucsOpcStoreRefObj
        GetOpcodePops = 1
    Case ucsOpcStoreRefVar, ucsOpcStoreRefArr, ucsOpcNegInt, ucsOpcNegLong
        GetOpcodePops = 1
    Case ucsOpcNegPtr, ucsOpcNegSng, ucsOpcNegDbl, ucsOpcNegCur
        GetOpcodePops = 1
    Case ucsOpcNegVar, ucsOpcNotBool, ucsOpcNotByte, ucsOpcNotInt
        GetOpcodePops = 1
    Case ucsOpcNotLong, ucsOpcNotPtr, ucsOpcNotVar, ucsOpcConvBool
        GetOpcodePops = 1
    Case ucsOpcConvByte, ucsOpcConvInt, ucsOpcConvLong, ucsOpcConvPtr
        GetOpcodePops = 1
    Case ucsOpcConvSng, ucsOpcConvDbl, ucsOpcConvCur, ucsOpcConvDate
        GetOpcodePops = 1
    Case ucsOpcConvStr, ucsOpcConvObj, ucsOpcConvVar, ucsOpcConvArr
        GetOpcodePops = 1
    Case ucsOpcTestVar, ucsOpcLoadIndBool, ucsOpcLoadIndByte, ucsOpcLoadIndInt
        GetOpcodePops = 1
    Case ucsOpcLoadIndLong, ucsOpcLoadIndPtr, ucsOpcLoadIndSng, ucsOpcLoadIndDbl
        GetOpcodePops = 1
    Case ucsOpcLoadIndCur, ucsOpcLoadIndDate, ucsOpcLoadIndStr, ucsOpcLoadIndObj
        GetOpcodePops = 1
    Case ucsOpcLoadIndVar, ucsOpcLoadIndArr, ucsOpcFieldRef, ucsOpcObjectFieldRef
        GetOpcodePops = 1
    Case ucsOpcCheckRef, ucsOpcLoadFixed, ucsOpcStoreRecord, ucsOpcObjectNewFieldRef
        GetOpcodePops = 1
    Case ucsOpcErase, ucsOpcArrayView, ucsOpcEachStart, ucsOpcArrayLock
        GetOpcodePops = 1
    Case ucsOpcEnsureObject, ucsOpcCastObject, ucsOpcTypeOf, ucsOpcRefToVar
        GetOpcodePops = 1
    Case ucsOpcCastArray, ucsOpcValueVar, ucsOpcMethodAddress, ucsOpcErrorValue
        GetOpcodePops = 1
    Case ucsOpcRecordToAnsi, ucsOpcTypeOfVar, ucsOpcRecordToVar, ucsOpcVarRecord
        GetOpcodePops = 1
    Case ucsOpcConcat, ucsOpcAddByte, ucsOpcAddInt, ucsOpcAddLong
        GetOpcodePops = 2
    Case ucsOpcAddPtr, ucsOpcAddSng, ucsOpcAddDbl, ucsOpcAddCur
        GetOpcodePops = 2
    Case ucsOpcAddVar, ucsOpcSubByte, ucsOpcSubInt, ucsOpcSubLong
        GetOpcodePops = 2
    Case ucsOpcSubPtr, ucsOpcSubSng, ucsOpcSubDbl, ucsOpcSubCur
        GetOpcodePops = 2
    Case ucsOpcSubVar, ucsOpcMulByte, ucsOpcMulInt, ucsOpcMulLong
        GetOpcodePops = 2
    Case ucsOpcMulPtr, ucsOpcMulSng, ucsOpcMulDbl, ucsOpcMulCur
        GetOpcodePops = 2
    Case ucsOpcMulVar, ucsOpcDivSng, ucsOpcDivDbl, ucsOpcDivVar
        GetOpcodePops = 2
    Case ucsOpcIDivByte, ucsOpcIDivInt, ucsOpcIDivLong, ucsOpcIDivPtr
        GetOpcodePops = 2
    Case ucsOpcIDivVar, ucsOpcModByte, ucsOpcModInt, ucsOpcModLong
        GetOpcodePops = 2
    Case ucsOpcModPtr, ucsOpcModVar, ucsOpcPowSng, ucsOpcPowDbl
        GetOpcodePops = 2
    Case ucsOpcPowVar, ucsOpcAndBool, ucsOpcAndByte, ucsOpcAndInt
        GetOpcodePops = 2
    Case ucsOpcAndLong, ucsOpcAndPtr, ucsOpcAndVar, ucsOpcOrBool
        GetOpcodePops = 2
    Case ucsOpcOrByte, ucsOpcOrInt, ucsOpcOrLong, ucsOpcOrPtr
        GetOpcodePops = 2
    Case ucsOpcOrVar, ucsOpcXorBool, ucsOpcXorByte, ucsOpcXorInt
        GetOpcodePops = 2
    Case ucsOpcXorLong, ucsOpcXorPtr, ucsOpcXorVar, ucsOpcEqvBool
        GetOpcodePops = 2
    Case ucsOpcEqvByte, ucsOpcEqvInt, ucsOpcEqvLong, ucsOpcEqvPtr
        GetOpcodePops = 2
    Case ucsOpcEqvVar, ucsOpcImpBool, ucsOpcImpByte, ucsOpcImpInt
        GetOpcodePops = 2
    Case ucsOpcImpLong, ucsOpcImpPtr, ucsOpcImpVar, ucsOpcEqBool
        GetOpcodePops = 2
    Case ucsOpcEqByte, ucsOpcEqInt, ucsOpcEqLong, ucsOpcEqPtr
        GetOpcodePops = 2
    Case ucsOpcEqSng, ucsOpcEqDbl, ucsOpcEqCur, ucsOpcEqDate
        GetOpcodePops = 2
    Case ucsOpcEqStr, ucsOpcEqVar, ucsOpcNeBool, ucsOpcNeByte
        GetOpcodePops = 2
    Case ucsOpcNeInt, ucsOpcNeLong, ucsOpcNePtr, ucsOpcNeSng
        GetOpcodePops = 2
    Case ucsOpcNeDbl, ucsOpcNeCur, ucsOpcNeDate, ucsOpcNeStr
        GetOpcodePops = 2
    Case ucsOpcNeVar, ucsOpcLtBool, ucsOpcLtByte, ucsOpcLtInt
        GetOpcodePops = 2
    Case ucsOpcLtLong, ucsOpcLtPtr, ucsOpcLtSng, ucsOpcLtDbl
        GetOpcodePops = 2
    Case ucsOpcLtCur, ucsOpcLtDate, ucsOpcLtStr, ucsOpcLtVar
        GetOpcodePops = 2
    Case ucsOpcLeBool, ucsOpcLeByte, ucsOpcLeInt, ucsOpcLeLong
        GetOpcodePops = 2
    Case ucsOpcLePtr, ucsOpcLeSng, ucsOpcLeDbl, ucsOpcLeCur
        GetOpcodePops = 2
    Case ucsOpcLeDate, ucsOpcLeStr, ucsOpcLeVar, ucsOpcGtBool
        GetOpcodePops = 2
    Case ucsOpcGtByte, ucsOpcGtInt, ucsOpcGtLong, ucsOpcGtPtr
        GetOpcodePops = 2
    Case ucsOpcGtSng, ucsOpcGtDbl, ucsOpcGtCur, ucsOpcGtDate
        GetOpcodePops = 2
    Case ucsOpcGtStr, ucsOpcGtVar, ucsOpcGeBool, ucsOpcGeByte
        GetOpcodePops = 2
    Case ucsOpcGeInt, ucsOpcGeLong, ucsOpcGePtr, ucsOpcGeSng
        GetOpcodePops = 2
    Case ucsOpcGeDbl, ucsOpcGeCur, ucsOpcGeDate, ucsOpcGeStr
        GetOpcodePops = 2
    Case ucsOpcGeVar, ucsOpcAppend, ucsOpcStoreIndBool, ucsOpcStoreIndByte
        GetOpcodePops = 2
    Case ucsOpcStoreIndInt, ucsOpcStoreIndLong, ucsOpcStoreIndPtr, ucsOpcStoreIndSng
        GetOpcodePops = 2
    Case ucsOpcStoreIndDbl, ucsOpcStoreIndCur, ucsOpcStoreIndDate, ucsOpcStoreIndStr
        GetOpcodePops = 2
    Case ucsOpcStoreIndObj, ucsOpcStoreIndVar, ucsOpcStoreIndArr, ucsOpcCopyRecord
        GetOpcodePops = 2
    Case ucsOpcStoreFixed, ucsOpcIsSame, ucsOpcConcatVar, ucsOpcLike
        GetOpcodePops = 2
    Case ucsOpcLikeText, ucsOpcCompareText, ucsOpcAnsiToRecord, ucsOpcCompareTyped
        GetOpcodePops = 2
    Case ucsOpcFileGet, ucsOpcFilePut, ucsOpcStoreSink
        GetOpcodePops = 3
    Case ucsOpcStoreSinkElement
        GetOpcodePops = 4
    End Select
End Function

'--- type of the value put on the stack, ucsTypRef for the address of a variable
Public Function GetOpcodePush(ByVal eOpcode As UcsOpcodeEnum) As UcsDataTypeEnum
    Select Case eOpcode
    Case ucsOpcPushBool, ucsOpcLoadLocalBool, ucsOpcLoadGlobalBool, ucsOpcLoadRefBool
        GetOpcodePush = ucsTypBool
    Case ucsOpcNotBool, ucsOpcAndBool, ucsOpcOrBool, ucsOpcXorBool
        GetOpcodePush = ucsTypBool
    Case ucsOpcEqvBool, ucsOpcImpBool, ucsOpcEqBool, ucsOpcEqByte
        GetOpcodePush = ucsTypBool
    Case ucsOpcEqInt, ucsOpcEqLong, ucsOpcEqPtr, ucsOpcEqSng
        GetOpcodePush = ucsTypBool
    Case ucsOpcEqDbl, ucsOpcEqCur, ucsOpcEqDate, ucsOpcEqStr
        GetOpcodePush = ucsTypBool
    Case ucsOpcNeBool, ucsOpcNeByte, ucsOpcNeInt, ucsOpcNeLong
        GetOpcodePush = ucsTypBool
    Case ucsOpcNePtr, ucsOpcNeSng, ucsOpcNeDbl, ucsOpcNeCur
        GetOpcodePush = ucsTypBool
    Case ucsOpcNeDate, ucsOpcNeStr, ucsOpcLtBool, ucsOpcLtByte
        GetOpcodePush = ucsTypBool
    Case ucsOpcLtInt, ucsOpcLtLong, ucsOpcLtPtr, ucsOpcLtSng
        GetOpcodePush = ucsTypBool
    Case ucsOpcLtDbl, ucsOpcLtCur, ucsOpcLtDate, ucsOpcLtStr
        GetOpcodePush = ucsTypBool
    Case ucsOpcLeBool, ucsOpcLeByte, ucsOpcLeInt, ucsOpcLeLong
        GetOpcodePush = ucsTypBool
    Case ucsOpcLePtr, ucsOpcLeSng, ucsOpcLeDbl, ucsOpcLeCur
        GetOpcodePush = ucsTypBool
    Case ucsOpcLeDate, ucsOpcLeStr, ucsOpcGtBool, ucsOpcGtByte
        GetOpcodePush = ucsTypBool
    Case ucsOpcGtInt, ucsOpcGtLong, ucsOpcGtPtr, ucsOpcGtSng
        GetOpcodePush = ucsTypBool
    Case ucsOpcGtDbl, ucsOpcGtCur, ucsOpcGtDate, ucsOpcGtStr
        GetOpcodePush = ucsTypBool
    Case ucsOpcGeBool, ucsOpcGeByte, ucsOpcGeInt, ucsOpcGeLong
        GetOpcodePush = ucsTypBool
    Case ucsOpcGePtr, ucsOpcGeSng, ucsOpcGeDbl, ucsOpcGeCur
        GetOpcodePush = ucsTypBool
    Case ucsOpcGeDate, ucsOpcGeStr, ucsOpcConvBool, ucsOpcTestVar
        GetOpcodePush = ucsTypBool
    Case ucsOpcLoadIndBool, ucsOpcEachNext, ucsOpcIsSame, ucsOpcTypeOf
        GetOpcodePush = ucsTypBool
    Case ucsOpcLike, ucsOpcLikeText, ucsOpcTypeOfVar
        GetOpcodePush = ucsTypBool
    Case ucsOpcPushByte, ucsOpcLoadLocalByte, ucsOpcLoadGlobalByte, ucsOpcLoadRefByte
        GetOpcodePush = ucsTypByte
    Case ucsOpcAddByte, ucsOpcSubByte, ucsOpcMulByte, ucsOpcIDivByte
        GetOpcodePush = ucsTypByte
    Case ucsOpcModByte, ucsOpcNotByte, ucsOpcAndByte, ucsOpcOrByte
        GetOpcodePush = ucsTypByte
    Case ucsOpcXorByte, ucsOpcEqvByte, ucsOpcImpByte, ucsOpcConvByte
        GetOpcodePush = ucsTypByte
    Case ucsOpcLoadIndByte
        GetOpcodePush = ucsTypByte
    Case ucsOpcPushInt, ucsOpcLoadLocalInt, ucsOpcLoadGlobalInt, ucsOpcLoadRefInt
        GetOpcodePush = ucsTypInt
    Case ucsOpcAddInt, ucsOpcSubInt, ucsOpcMulInt, ucsOpcIDivInt
        GetOpcodePush = ucsTypInt
    Case ucsOpcModInt, ucsOpcNegInt, ucsOpcNotInt, ucsOpcAndInt
        GetOpcodePush = ucsTypInt
    Case ucsOpcOrInt, ucsOpcXorInt, ucsOpcEqvInt, ucsOpcImpInt
        GetOpcodePush = ucsTypInt
    Case ucsOpcConvInt, ucsOpcLoadIndInt
        GetOpcodePush = ucsTypInt
    Case ucsOpcPushLong, ucsOpcLoadLocalLong, ucsOpcLoadGlobalLong, ucsOpcLoadRefLong
        GetOpcodePush = ucsTypLong
    Case ucsOpcAddLong, ucsOpcSubLong, ucsOpcMulLong, ucsOpcIDivLong
        GetOpcodePush = ucsTypLong
    Case ucsOpcModLong, ucsOpcNegLong, ucsOpcNotLong, ucsOpcAndLong
        GetOpcodePush = ucsTypLong
    Case ucsOpcOrLong, ucsOpcXorLong, ucsOpcEqvLong, ucsOpcImpLong
        GetOpcodePush = ucsTypLong
    Case ucsOpcConvLong, ucsOpcLoadIndLong, ucsOpcCompareText
        GetOpcodePush = ucsTypLong
    Case ucsOpcPushPtr, ucsOpcLoadLocalPtr, ucsOpcLoadGlobalPtr, ucsOpcLoadRefPtr
        GetOpcodePush = ucsTypPtr
    Case ucsOpcAddPtr, ucsOpcSubPtr, ucsOpcMulPtr, ucsOpcIDivPtr
        GetOpcodePush = ucsTypPtr
    Case ucsOpcModPtr, ucsOpcNegPtr, ucsOpcNotPtr, ucsOpcAndPtr
        GetOpcodePush = ucsTypPtr
    Case ucsOpcOrPtr, ucsOpcXorPtr, ucsOpcEqvPtr, ucsOpcImpPtr
        GetOpcodePush = ucsTypPtr
    Case ucsOpcConvPtr, ucsOpcLoadIndPtr, ucsOpcPushWide
        GetOpcodePush = ucsTypPtr
    Case ucsOpcPushSng, ucsOpcLoadLocalSng, ucsOpcLoadGlobalSng, ucsOpcLoadRefSng
        GetOpcodePush = ucsTypSng
    Case ucsOpcAddSng, ucsOpcSubSng, ucsOpcMulSng, ucsOpcDivSng
        GetOpcodePush = ucsTypSng
    Case ucsOpcPowSng, ucsOpcNegSng, ucsOpcConvSng, ucsOpcLoadIndSng
        GetOpcodePush = ucsTypSng
    Case ucsOpcPushDbl, ucsOpcLoadLocalDbl, ucsOpcLoadGlobalDbl, ucsOpcLoadRefDbl
        GetOpcodePush = ucsTypDbl
    Case ucsOpcAddDbl, ucsOpcSubDbl, ucsOpcMulDbl, ucsOpcDivDbl
        GetOpcodePush = ucsTypDbl
    Case ucsOpcPowDbl, ucsOpcNegDbl, ucsOpcConvDbl, ucsOpcLoadIndDbl
        GetOpcodePush = ucsTypDbl
    Case ucsOpcPushCur, ucsOpcLoadLocalCur, ucsOpcLoadGlobalCur, ucsOpcLoadRefCur
        GetOpcodePush = ucsTypCur
    Case ucsOpcAddCur, ucsOpcSubCur, ucsOpcMulCur, ucsOpcNegCur
        GetOpcodePush = ucsTypCur
    Case ucsOpcConvCur, ucsOpcLoadIndCur
        GetOpcodePush = ucsTypCur
    Case ucsOpcPushDate, ucsOpcLoadLocalDate, ucsOpcLoadGlobalDate, ucsOpcLoadRefDate
        GetOpcodePush = ucsTypDate
    Case ucsOpcConvDate, ucsOpcLoadIndDate
        GetOpcodePush = ucsTypDate
    Case ucsOpcConcat, ucsOpcPushStr, ucsOpcLoadLocalStr, ucsOpcLoadGlobalStr
        GetOpcodePush = ucsTypStr
    Case ucsOpcLoadRefStr, ucsOpcConvStr, ucsOpcLoadIndStr, ucsOpcLoadFixed
        GetOpcodePush = ucsTypStr
    Case ucsOpcRecordToAnsi
        GetOpcodePush = ucsTypStr
    Case ucsOpcLoadLocalObj, ucsOpcLoadGlobalObj, ucsOpcLoadRefObj, ucsOpcConvObj
        GetOpcodePush = ucsTypObj
    Case ucsOpcLoadIndObj, ucsOpcPushNothing, ucsOpcNewObject, ucsOpcCastObject
        GetOpcodePush = ucsTypObj
    Case ucsOpcLoadLocalVar, ucsOpcLoadGlobalVar, ucsOpcLoadRefVar, ucsOpcAddVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcSubVar, ucsOpcMulVar, ucsOpcDivVar, ucsOpcIDivVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcModVar, ucsOpcPowVar, ucsOpcNegVar, ucsOpcNotVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcAndVar, ucsOpcOrVar, ucsOpcXorVar, ucsOpcEqvVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcImpVar, ucsOpcEqVar, ucsOpcNeVar, ucsOpcLtVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcLeVar, ucsOpcGtVar, ucsOpcGeVar, ucsOpcConvVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcLoadIndVar, ucsOpcPushSpecial, ucsOpcCallLate, ucsOpcLateIndex
        GetOpcodePush = ucsTypVar
    Case ucsOpcRefToVar, ucsOpcValueVar, ucsOpcConcatVar, ucsOpcLateRef
        GetOpcodePush = ucsTypVar
    Case ucsOpcErrorValue, ucsOpcCompareTyped, ucsOpcRecordToVar
        GetOpcodePush = ucsTypVar
    Case ucsOpcLoadLocalArr, ucsOpcLoadGlobalArr, ucsOpcLoadRefArr, ucsOpcConvArr
        GetOpcodePush = ucsTypArr
    Case ucsOpcLoadIndArr, ucsOpcMakeArray, ucsOpcArrayView, ucsOpcArrayLock
        GetOpcodePush = ucsTypArr
    Case ucsOpcCastArray
        GetOpcodePush = ucsTypArr
    Case ucsOpcPushLocalRef, ucsOpcPushGlobalRef, ucsOpcPushParamRef, ucsOpcFieldRef
        GetOpcodePush = ucsTypRef
    Case ucsOpcMeFieldRef, ucsOpcObjectFieldRef, ucsOpcElementRef, ucsOpcFixedRef
        GetOpcodePush = ucsTypRef
    Case ucsOpcCheckRef, ucsOpcMeNewFieldRef, ucsOpcObjectNewFieldRef, ucsOpcEnsureObject
        GetOpcodePush = ucsTypRef
    Case ucsOpcProcAddress, ucsOpcMethodAddress, ucsOpcVarAddress, ucsOpcPushConstRef
        GetOpcodePush = ucsTypRef
    Case ucsOpcVarRecord
        GetOpcodePush = ucsTypRef
    Case Else
        GetOpcodePush = ucsTypNone
    End Select
End Function
