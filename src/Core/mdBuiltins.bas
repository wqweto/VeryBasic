Attribute VB_Name = "mdBuiltins"
'=========================================================================
'
' VeryBasic
'
' Built-in functions and constants. Generated from build/builtins.txt, do not edit
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsBuiltinEnum
    ucsBltNone = 0
    ucsBltAsc
    ucsBltAscB
    ucsBltAscW
    ucsBltChr
    ucsBltChrB
    ucsBltChrW
    ucsBltFilter
    ucsBltFormat
    ucsBltFormatCurrency
    ucsBltFormatDateTime
    ucsBltFormatNumber
    ucsBltFormatPercent
    ucsBltInStr
    ucsBltInStrB
    ucsBltInStrRev
    ucsBltJoin
    ucsBltLCase
    ucsBltLeft
    ucsBltLeftB
    ucsBltLen
    ucsBltLenB
    ucsBltLetBytes
    ucsBltLetLSet
    ucsBltLetMid
    ucsBltLetMidB
    ucsBltLetRSet
    ucsBltLTrim
    ucsBltMid
    ucsBltMidB
    ucsBltReplace
    ucsBltRight
    ucsBltRightB
    ucsBltRTrim
    ucsBltSpace
    ucsBltSplit
    ucsBltStr
    ucsBltStrComp
    ucsBltStrConv
    ucsBltString
    ucsBltStrReverse
    ucsBltTrim
    ucsBltUCase
    ucsBltVal
    ucsBltAbs
    ucsBltAtn
    ucsBltCos
    ucsBltExp
    ucsBltFix
    ucsBltHex
    ucsBltInt
    ucsBltLog
    ucsBltOct
    ucsBltPartition
    ucsBltRandomize
    ucsBltRnd
    ucsBltRound
    ucsBltSgn
    ucsBltSin
    ucsBltSqr
    ucsBltTan
    ucsBltDate
    ucsBltDateAdd
    ucsBltDateDiff
    ucsBltDatePart
    ucsBltDateSerial
    ucsBltDateValue
    ucsBltDay
    ucsBltHour
    ucsBltLetDate
    ucsBltLetTime
    ucsBltMinute
    ucsBltMonth
    ucsBltMonthName
    ucsBltNow
    ucsBltSecond
    ucsBltTime
    ucsBltTimer
    ucsBltTimeSerial
    ucsBltTimeValue
    ucsBltWeekday
    ucsBltWeekdayName
    ucsBltYear
    ucsBltArray
    ucsBltArrayFrom1Var
    ucsBltArrayCountVar
    ucsBltArrayElementVar
    ucsBltArrayFirstVar
    ucsBltArrayItemVar
    ucsBltArrayLastVar
    ucsBltArrayTrimVar
    ucsBltCDec
    ucsBltCallByName
    ucsBltCheckJumpVar
    ucsBltChoose
    ucsBltClassViewVar
    ucsBltCVErr
    ucsBltFailVar
    ucsBltIIf
    ucsBltIsArray
    ucsBltIsDate
    ucsBltIsEmpty
    ucsBltIsError
    ucsBltIsMissing
    ucsBltIsMissingVar
    ucsBltIsNull
    ucsBltIsNumeric
    ucsBltIsObject
    ucsBltKeepNullVar
    ucsBltLBound
    ucsBltLBoundVar
    ucsBltObjPtr
    ucsBltPopReturnVar
    ucsBltPushReturnVar
    ucsBltSkipNullVar
    ucsBltStrPtr
    ucsBltSwitch
    ucsBltTypeName
    ucsBltUBound
    ucsBltUBoundVar
    ucsBltVarPtr
    ucsBltVarType
    ucsBltDDB
    ucsBltFV
    ucsBltIPmt
    ucsBltIRR
    ucsBltMIRR
    ucsBltNPer
    ucsBltNPV
    ucsBltPmt
    ucsBltPPmt
    ucsBltPV
    ucsBltRate
    ucsBltSLN
    ucsBltSYD
    ucsBltChDir
    ucsBltChDrive
    ucsBltCurDir
    ucsBltDir
    ucsBltEOF
    ucsBltFileAttr
    ucsBltFileCopy
    ucsBltFileDateTime
    ucsBltFileLen
    ucsBltFreeFile
    ucsBltSpc
    ucsBltTab
    ucsBltGetAttr
    ucsBltInput
    ucsBltInputB
    ucsBltKill
    ucsBltLoc
    ucsBltLOF
    ucsBltMkDir
    ucsBltReset
    ucsBltRmDir
    ucsBltSeek
    ucsBltSetAttr
    ucsBltFileClose
    ucsBltFileInput
    ucsBltFileLineInput
    ucsBltFileLock
    ucsBltFileOpen
    ucsBltFilePrint
    ucsBltFileRename
    ucsBltFileSeek
    ucsBltFileWidth
    ucsBltFileWrite
    ucsBltAppActivate
    ucsBltBeep
    ucsBltCommand
    ucsBltCreateObject
    ucsBltCreateClassVar
    ucsBltHasClassVar
    ucsBltDeleteSetting
    ucsBltDoEvents
    ucsBltEnviron
    ucsBltGetObject
    ucsBltGetAllSettings
    ucsBltGetSetting
    ucsBltInputBox
    ucsBltLoadPicture
    ucsBltLoadResData
    ucsBltLoadResPicture
    ucsBltLoadResString
    ucsBltMsgBox
    ucsBltQBColor
    ucsBltRGB
    ucsBltSavePicture
    ucsBltSaveSetting
    ucsBltSendKeys
    ucsBltShell
    ucsBltDebugAssert
    ucsBltDebugPrint
    ucsBltErl
    ucsBltError
    ucsBltErrClear
    ucsBltErrDescription
    ucsBltErrHelpContext
    ucsBltErrHelpFile
    ucsBltErrLastDllError
    ucsBltErrNumber
    ucsBltErrRaise
    ucsBltErrSource
    ucsBltLetErrDescription
    ucsBltLetErrHelpContext
    ucsBltLetErrHelpFile
    ucsBltLetErrNumber
    ucsBltLetErrSource
    ucsBltMax
End Enum

'=========================================================================
' Functions
'=========================================================================

Public Sub LoadBuiltins()
    AddBuiltin "Asc", ucsTypInt, "Str"
    AddBuiltin "AscB", ucsTypByte, "Str"
    AddBuiltin "AscW", ucsTypInt, "Str"
    AddBuiltin "Chr", ucsTypStr, "Long"
    AddBuiltin "ChrB", ucsTypStr, "Long"
    AddBuiltin "ChrW", ucsTypStr, "Long"
    AddBuiltin "Filter", LNG_TYPE_STRINGS, "SourceArray:Var,Match:Str,Include:Bool=True,Compare:Long=0"
    AddBuiltin "Format", ucsTypStr, "Expression:Var,Format:Str=,FirstDayOfWeek:Long=1,FirstWeekOfYear:Long=1"
    AddBuiltin "FormatCurrency", ucsTypStr, "Expression:Var,NumDigitsAfterDecimal:Long=-1,IncludeLeadingDigit:Long=-2,UseParensForNegativeNumbers:Long=-2,GroupDigits:Long=-2"
    AddBuiltin "FormatDateTime", ucsTypStr, "Expression:Var,NamedFormat:Long=0"
    AddBuiltin "FormatNumber", ucsTypStr, "Expression:Var,NumDigitsAfterDecimal:Long=-1,IncludeLeadingDigit:Long=-2,UseParensForNegativeNumbers:Long=-2,GroupDigits:Long=-2"
    AddBuiltin "FormatPercent", ucsTypStr, "Expression:Var,NumDigitsAfterDecimal:Long=-1,IncludeLeadingDigit:Long=-2,UseParensForNegativeNumbers:Long=-2,GroupDigits:Long=-2"
    AddBuiltin "InStr", ucsTypLong, "Long,Str*,Str*,Long=0"
    AddBuiltin "InStrB", ucsTypLong, "Long,Str*,Str*,Long=0"
    AddBuiltin "InStrRev", ucsTypLong, "StringCheck:Str,StringMatch:Str,Start:Long=-1,Compare:Long=0"
    AddBuiltin "Join", ucsTypStr, "SourceArray:Var,Delimiter:Str= "
    AddBuiltin "LCase", ucsTypStr, "Str*"
    AddBuiltin "Left", ucsTypStr, "String:Str*,Length:Long"
    AddBuiltin "LeftB", ucsTypStr, "Str*,Long"
    AddBuiltin "Len", ucsTypLong, "Str*"
    AddBuiltin "LenB", ucsTypLong, "Str*"
    AddBuiltin "Let:Bytes", ucsTypNone, "Ref,Ref,Long"
    AddBuiltin "Let:LSet", ucsTypNone, "Ref,Str"
    AddBuiltin "Let:Mid", ucsTypNone, "Ref,Long,Long=2147483647,Str"
    AddBuiltin "Let:MidB", ucsTypNone, "Ref,Long,Long=2147483647,Str"
    AddBuiltin "Let:RSet", ucsTypNone, "Ref,Str"
    AddBuiltin "LTrim", ucsTypStr, "Str*"
    AddBuiltin "Mid", ucsTypStr, "String:Str*,Start:Long,Length:Long=2147483647"
    AddBuiltin "MidB", ucsTypStr, "Str*,Long,Long=2147483647"
    AddBuiltin "Replace", ucsTypStr, "Expression:Str,Find:Str,Replace:Str,Start:Long=1,Count:Long=-1,Compare:Long=0"
    AddBuiltin "Right", ucsTypStr, "String:Str*,Length:Long"
    AddBuiltin "RightB", ucsTypStr, "Str*,Long"
    AddBuiltin "RTrim", ucsTypStr, "Str*"
    AddBuiltin "Space", ucsTypStr, "Number:Long"
    AddBuiltin "Split", LNG_TYPE_STRINGS, "Expression:Str,Delimiter:Str= ,Limit:Long=-1,Compare:Long=0"
    AddBuiltin "Str", ucsTypStr, "Var*"
    AddBuiltin "StrComp", ucsTypInt, "String1:Str*,String2:Str*,Compare:Long=0"
    AddBuiltin "StrConv", ucsTypStr, "String:Str*,Conversion:Long,LocaleID:Long=0"
    AddBuiltin "String", ucsTypStr, "Number:Long,Character:Var*"
    AddBuiltin "StrReverse", ucsTypStr, "Str"
    AddBuiltin "Trim", ucsTypStr, "Str*"
    AddBuiltin "UCase", ucsTypStr, "Str*"
    AddBuiltin "Val", ucsTypDbl, "Str"
    AddBuiltin "Abs", LNG_TYPE_SAME, "Var"
    AddBuiltin "Atn", ucsTypDbl, "Dbl"
    AddBuiltin "Cos", ucsTypDbl, "Dbl"
    AddBuiltin "Exp", ucsTypDbl, "Dbl"
    AddBuiltin "Fix", LNG_TYPE_SAME, "Var"
    AddBuiltin "Hex", ucsTypStr, "Var*"
    AddBuiltin "Int", LNG_TYPE_SAME, "Var"
    AddBuiltin "Log", ucsTypDbl, "Dbl"
    AddBuiltin "Oct", ucsTypStr, "Var*"
    AddBuiltin "Partition", ucsTypStr, "Long*,Long,Long,Long"
    AddBuiltin "Randomize", ucsTypNone, "Var=missing"
    AddBuiltin "Rnd", ucsTypSng, "Sng=1"
    AddBuiltin "Round", LNG_TYPE_SAME, "Number:Var,NumDigitsAfterDecimal:Long=0"
    AddBuiltin "Sgn", ucsTypInt, "Var"
    AddBuiltin "Sin", ucsTypDbl, "Dbl"
    AddBuiltin "Sqr", ucsTypDbl, "Dbl"
    AddBuiltin "Tan", ucsTypDbl, "Dbl"
    AddBuiltin "Date", ucsTypDate, ""
    AddBuiltin "DateAdd", ucsTypDate, "Interval:Str,Number:Dbl,Date:Date*"
    AddBuiltin "DateDiff", ucsTypLong, "Interval:Str,Date1:Date*,Date2:Date*,FirstDayOfWeek:Long=1,FirstWeekOfYear:Long=1"
    AddBuiltin "DatePart", ucsTypInt, "Interval:Str,Date:Date*,FirstDayOfWeek:Long=1,FirstWeekOfYear:Long=1"
    AddBuiltin "DateSerial", ucsTypDate, "Year:Int,Month:Int,Day:Int"
    AddBuiltin "DateValue", ucsTypDate, "Str"
    AddBuiltin "Day", ucsTypInt, "Date*"
    AddBuiltin "Hour", ucsTypInt, "Date*"
    AddBuiltin "Let:Date", ucsTypNone, "Date"
    AddBuiltin "Let:Time", ucsTypNone, "Date"
    AddBuiltin "Minute", ucsTypInt, "Date*"
    AddBuiltin "Month", ucsTypInt, "Date*"
    AddBuiltin "MonthName", ucsTypStr, "Month:Long,Abbreviate:Bool=False"
    AddBuiltin "Now", ucsTypDate, ""
    AddBuiltin "Second", ucsTypInt, "Date*"
    AddBuiltin "Time", ucsTypDate, ""
    AddBuiltin "Timer", ucsTypSng, ""
    AddBuiltin "TimeSerial", ucsTypDate, "Hour:Int,Minute:Int,Second:Int"
    AddBuiltin "TimeValue", ucsTypDate, "Str"
    AddBuiltin "Weekday", ucsTypInt, "Date:Date*,FirstDayOfWeek:Long=1"
    AddBuiltin "WeekdayName", ucsTypStr, "Weekday:Long,Abbreviate:Bool=False,FirstDayOfWeek:Long=0"
    AddBuiltin "Year", ucsTypInt, "Date*"
    AddBuiltin "Array", ucsTypVar, "Arr"
    AddBuiltin "ArrayFrom1Var", ucsTypVar, "Arr"
    AddBuiltin "ArrayCountVar", ucsTypLong, "Ref"
    AddBuiltin "ArrayElementVar", ucsTypObj, "Ref,Long"
    AddBuiltin "ArrayFirstVar", ucsTypLong, "Ref,Long"
    AddBuiltin "ArrayItemVar", ucsTypObj, "Ref"
    AddBuiltin "ArrayLastVar", ucsTypLong, "Ref,Long"
    AddBuiltin "ArrayTrimVar", ucsTypLong, "Ref,Long"
    AddBuiltin "CDec", ucsTypVar, "Var"
    AddBuiltin "CallByName", ucsTypVar, "Obj,Str,Long,Arr"
    AddBuiltin "CheckJumpVar", ucsTypLong, "Long"
    AddBuiltin "Choose", ucsTypVar, "Dbl,Arr"
    AddBuiltin "ClassViewVar", ucsTypObj, "Obj,Long"
    AddBuiltin "CVErr", ucsTypVar, "Long"
    AddBuiltin "FailVar", ucsTypVar, "Long"
    AddBuiltin "IIf", ucsTypVar, "Expression:Bool,TruePart:Var,FalsePart:Var"
    AddBuiltin "IsArray", ucsTypBool, "Var"
    AddBuiltin "IsDate", ucsTypBool, "Var"
    AddBuiltin "IsEmpty", ucsTypBool, "Var"
    AddBuiltin "IsError", ucsTypBool, "Var"
    AddBuiltin "IsMissing", ucsTypBool, "Var"
    AddBuiltin "IsMissingVar", ucsTypBool, "Var"
    AddBuiltin "IsNull", ucsTypBool, "Var"
    AddBuiltin "IsNumeric", ucsTypBool, "Var"
    AddBuiltin "IsObject", ucsTypBool, "Var"
    AddBuiltin "KeepNullVar", ucsTypVar, "Var,Ref,Ref"
    AddBuiltin "LBound", ucsTypLong, "Ref,Long=1"
    AddBuiltin "LBoundVar", ucsTypLong, "Ref,Long=1"
    AddBuiltin "ObjPtr", ucsTypLong, "Obj"
    AddBuiltin "PopReturnVar", ucsTypLong, "Ref"
    AddBuiltin "PushReturnVar", ucsTypNone, "Ref,Long"
    AddBuiltin "SkipNullVar", ucsTypVar, "Var"
    AddBuiltin "StrPtr", ucsTypLong, "Ref"
    AddBuiltin "Switch", ucsTypVar, "Arr"
    AddBuiltin "TypeName", ucsTypStr, "Var"
    AddBuiltin "UBound", ucsTypLong, "Ref,Long=1"
    AddBuiltin "UBoundVar", ucsTypLong, "Ref,Long=1"
    AddBuiltin "VarPtr", ucsTypLong, "Ref"
    AddBuiltin "VarType", ucsTypInt, "Var"
    AddBuiltin "DDB", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl,Dbl=2"
    AddBuiltin "FV", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "IPmt", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "IRR", ucsTypDbl, "Var,Dbl=0.1"
    AddBuiltin "MIRR", ucsTypDbl, "Var,Dbl,Dbl"
    AddBuiltin "NPer", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "NPV", ucsTypDbl, "Dbl,Var"
    AddBuiltin "Pmt", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "PPmt", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "PV", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl=0,Long=0"
    AddBuiltin "Rate", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl=0,Long=0,Dbl=0.1"
    AddBuiltin "SLN", ucsTypDbl, "Dbl,Dbl,Dbl"
    AddBuiltin "SYD", ucsTypDbl, "Dbl,Dbl,Dbl,Dbl"
    AddBuiltin "ChDir", ucsTypNone, "Str"
    AddBuiltin "ChDrive", ucsTypNone, "Str"
    AddBuiltin "CurDir", ucsTypStr, "Str="
    AddBuiltin "Dir", ucsTypStr, "PathName:Var=missing,Attributes:Long=0"
    AddBuiltin "EOF", ucsTypBool, "Long"
    AddBuiltin "FileAttr", ucsTypLong, "Long,Long=1"
    AddBuiltin "FileCopy", ucsTypNone, "Source:Str,Destination:Str"
    AddBuiltin "FileDateTime", ucsTypDate, "Str"
    AddBuiltin "FileLen", ucsTypLong, "Str"
    AddBuiltin "FreeFile", ucsTypInt, "Long=0"
    AddBuiltin "Spc", ucsTypVar, "Long"
    AddBuiltin "Tab", ucsTypVar, "Long=-2147483648"
    AddBuiltin "GetAttr", ucsTypLong, "Str"
    AddBuiltin "Input", ucsTypStr, "Long,Long"
    AddBuiltin "InputB", ucsTypStr, "Long,Long"
    AddBuiltin "Kill", ucsTypNone, "PathName:Str"
    AddBuiltin "Loc", ucsTypLong, "Long"
    AddBuiltin "LOF", ucsTypLong, "Long"
    AddBuiltin "MkDir", ucsTypNone, "Path:Str"
    AddBuiltin "Reset", ucsTypNone, ""
    AddBuiltin "RmDir", ucsTypNone, "Path:Str"
    AddBuiltin "Seek", ucsTypLong, "Long"
    AddBuiltin "SetAttr", ucsTypNone, "PathName:Str,Attributes:Long"
    AddBuiltin "File:Close", ucsTypNone, "Arr"
    AddBuiltin "File:Input", ucsTypVar, "Long,Long"
    AddBuiltin "File:LineInput", ucsTypStr, "Long"
    AddBuiltin "File:Lock", ucsTypNone, "Long,Bool,Long=-2147483648,Long=-2147483648"
    AddBuiltin "File:Open", ucsTypNone, "Str,Long,Long,Long,Long,Long=-2147483648"
    AddBuiltin "File:Print", ucsTypNone, "Long,Bool,Arr"
    AddBuiltin "File:Rename", ucsTypNone, "Str,Str"
    AddBuiltin "File:Seek", ucsTypNone, "Long,Long"
    AddBuiltin "File:Width", ucsTypNone, "Long,Long"
    AddBuiltin "File:Write", ucsTypNone, "Long,Bool,Arr"
    AddBuiltin "AppActivate", ucsTypNone, "Title:Str,Wait:Bool=False"
    AddBuiltin "Beep", ucsTypNone, ""
    AddBuiltin "Command", ucsTypStr, ""
    AddBuiltin "CreateObject", ucsTypObj, "Class:Str,ServerName:Str="
    AddBuiltin "CreateClassVar", ucsTypObj, "Str"
    AddBuiltin "HasClassVar", ucsTypBool, "Str"
    AddBuiltin "DeleteSetting", ucsTypNone, "AppName:Str,Section:Str=,Key:Str="
    AddBuiltin "DoEvents", ucsTypInt, ""
    AddBuiltin "Environ", ucsTypStr, "Var"
    AddBuiltin "GetObject", ucsTypObj, "PathName:Var=missing,Class:Var=missing"
    AddBuiltin "GetAllSettings", ucsTypVar, "AppName:Str,Section:Str"
    AddBuiltin "GetSetting", ucsTypStr, "AppName:Str,Section:Str,Key:Str,Default:Str="
    AddBuiltin "InputBox", ucsTypStr, "Prompt:Str,Title:Str=,Default:Str=,XPos:Var=missing,YPos:Var=missing,HelpFile:Var=missing,Context:Var=missing"
    AddBuiltin "LoadPicture", ucsTypObj, "FileName:Var=missing,Size:Var=missing,ColorDepth:Var=missing,X:Var=missing,Y:Var=missing"
    AddBuiltin "LoadResData", ucsTypVar, "Var,Var"
    AddBuiltin "LoadResPicture", ucsTypObj, "Var,Int"
    AddBuiltin "LoadResString", ucsTypStr, "Long"
    AddBuiltin "MsgBox", ucsTypLong, "Prompt:Str,Buttons:Long=0,Title:Var=missing,HelpFile:Var=missing,Context:Var=missing"
    AddBuiltin "QBColor", ucsTypLong, "Int"
    AddBuiltin "RGB", ucsTypLong, "Red:Int,Green:Int,Blue:Int"
    AddBuiltin "SavePicture", ucsTypNone, "Picture:Obj,FileName:Str"
    AddBuiltin "SaveSetting", ucsTypNone, "AppName:Str,Section:Str,Key:Str,Setting:Str"
    AddBuiltin "SendKeys", ucsTypNone, "String:Str,Wait:Bool=False"
    AddBuiltin "Shell", ucsTypDbl, "PathName:Str,WindowStyle:Long=2"
    AddBuiltin "Debug.Assert", ucsTypNone, "Bool"
    AddBuiltin "Debug.Print", ucsTypNone, "Arr,Bool"
    AddBuiltin "Erl", ucsTypLong, ""
    AddBuiltin "Error", ucsTypStr, "Var=missing"
    AddBuiltin "Err.Clear", ucsTypNone, ""
    AddBuiltin "Err.Description", ucsTypStr, ""
    AddBuiltin "Err.HelpContext", ucsTypLong, ""
    AddBuiltin "Err.HelpFile", ucsTypStr, ""
    AddBuiltin "Err.LastDllError", ucsTypLong, ""
    AddBuiltin "Err.Number", ucsTypLong, ""
    AddBuiltin "Err.Raise", ucsTypNone, "Number:Long,Source:Var=missing,Description:Var=missing,HelpFile:Var=missing,HelpContext:Var=missing"
    AddBuiltin "Err.Source", ucsTypStr, ""
    AddBuiltin "Let:Err.Description", ucsTypNone, "Str"
    AddBuiltin "Let:Err.HelpContext", ucsTypNone, "Long"
    AddBuiltin "Let:Err.HelpFile", ucsTypNone, "Str"
    AddBuiltin "Let:Err.Number", ucsTypNone, "Long"
    AddBuiltin "Let:Err.Source", ucsTypNone, "Str"
End Sub

Public Sub LoadConstants()
    AddConstant "vbBack", ucsTypStr, Chr$(8)
    AddConstant "vbCr", ucsTypStr, Chr$(13)
    AddConstant "vbCrLf", ucsTypStr, Chr$(13) & Chr$(10)
    AddConstant "vbFormFeed", ucsTypStr, Chr$(12)
    AddConstant "vbLf", ucsTypStr, Chr$(10)
    AddConstant "vbNewLine", ucsTypStr, Chr$(13) & Chr$(10)
    AddConstant "vbNullChar", ucsTypStr, Chr$(0)
    AddConstant "vbNullString", ucsTypStr, vbNullString
    AddConstant "vbTab", ucsTypStr, Chr$(9)
    AddConstant "vbVerticalTab", ucsTypStr, Chr$(11)
    AddConstant "vbObjectError", ucsTypLong, -2147221504&
    AddConstant "vbBinaryCompare", ucsTypLong, 0&
    AddConstant "vbTextCompare", ucsTypLong, 1&
    AddConstant "vbDatabaseCompare", ucsTypLong, 2&
    AddConstant "vbUseCompareOption", ucsTypLong, -1&
    AddConstant "vbUpperCase", ucsTypLong, 1&
    AddConstant "vbLowerCase", ucsTypLong, 2&
    AddConstant "vbProperCase", ucsTypLong, 3&
    AddConstant "vbWide", ucsTypLong, 4&
    AddConstant "vbNarrow", ucsTypLong, 8&
    AddConstant "vbKatakana", ucsTypLong, 16&
    AddConstant "vbHiragana", ucsTypLong, 32&
    AddConstant "vbUnicode", ucsTypLong, 64&
    AddConstant "vbFromUnicode", ucsTypLong, 128&
    AddConstant "vbTrue", ucsTypLong, -1&
    AddConstant "vbFalse", ucsTypLong, 0&
    AddConstant "vbUseDefault", ucsTypLong, -2&
    AddConstant "vbMethod", ucsTypLong, 1&
    AddConstant "vbGet", ucsTypLong, 2&
    AddConstant "vbLet", ucsTypLong, 4&
    AddConstant "vbSet", ucsTypLong, 8&
    AddConstant "vbEmpty", ucsTypLong, 0&
    AddConstant "vbNull", ucsTypLong, 1&
    AddConstant "vbInteger", ucsTypLong, 2&
    AddConstant "vbLong", ucsTypLong, 3&
    AddConstant "vbSingle", ucsTypLong, 4&
    AddConstant "vbDouble", ucsTypLong, 5&
    AddConstant "vbCurrency", ucsTypLong, 6&
    AddConstant "vbDate", ucsTypLong, 7&
    AddConstant "vbString", ucsTypLong, 8&
    AddConstant "vbObject", ucsTypLong, 9&
    AddConstant "vbError", ucsTypLong, 10&
    AddConstant "vbBoolean", ucsTypLong, 11&
    AddConstant "vbVariant", ucsTypLong, 12&
    AddConstant "vbDataObject", ucsTypLong, 13&
    AddConstant "vbDecimal", ucsTypLong, 14&
    AddConstant "vbByte", ucsTypLong, 17&
    AddConstant "vbLongLong", ucsTypLong, 20&
    AddConstant "vbUserDefinedType", ucsTypLong, 36&
    AddConstant "vbArray", ucsTypLong, 8192&
    AddConstant "vbUseSystem", ucsTypLong, 0&
    AddConstant "vbUseSystemDayOfWeek", ucsTypLong, 0&
    AddConstant "vbSunday", ucsTypLong, 1&
    AddConstant "vbMonday", ucsTypLong, 2&
    AddConstant "vbTuesday", ucsTypLong, 3&
    AddConstant "vbWednesday", ucsTypLong, 4&
    AddConstant "vbThursday", ucsTypLong, 5&
    AddConstant "vbFriday", ucsTypLong, 6&
    AddConstant "vbSaturday", ucsTypLong, 7&
    AddConstant "vbFirstJan1", ucsTypLong, 1&
    AddConstant "vbFirstFourDays", ucsTypLong, 2&
    AddConstant "vbFirstFullWeek", ucsTypLong, 3&
    AddConstant "vbGeneralDate", ucsTypLong, 0&
    AddConstant "vbLongDate", ucsTypLong, 1&
    AddConstant "vbShortDate", ucsTypLong, 2&
    AddConstant "vbLongTime", ucsTypLong, 3&
    AddConstant "vbShortTime", ucsTypLong, 4&
    AddConstant "vbOKOnly", ucsTypLong, 0&
    AddConstant "vbOKCancel", ucsTypLong, 1&
    AddConstant "vbAbortRetryIgnore", ucsTypLong, 2&
    AddConstant "vbYesNoCancel", ucsTypLong, 3&
    AddConstant "vbYesNo", ucsTypLong, 4&
    AddConstant "vbRetryCancel", ucsTypLong, 5&
    AddConstant "vbCritical", ucsTypLong, 16&
    AddConstant "vbQuestion", ucsTypLong, 32&
    AddConstant "vbExclamation", ucsTypLong, 48&
    AddConstant "vbInformation", ucsTypLong, 64&
    AddConstant "vbDefaultButton1", ucsTypLong, 0&
    AddConstant "vbDefaultButton2", ucsTypLong, 256&
    AddConstant "vbDefaultButton3", ucsTypLong, 512&
    AddConstant "vbDefaultButton4", ucsTypLong, 768&
    AddConstant "vbApplicationModal", ucsTypLong, 0&
    AddConstant "vbSystemModal", ucsTypLong, 4096&
    AddConstant "vbMsgBoxHelpButton", ucsTypLong, 16384&
    AddConstant "vbMsgBoxSetForeground", ucsTypLong, 65536&
    AddConstant "vbMsgBoxRight", ucsTypLong, 524288&
    AddConstant "vbMsgBoxRtlReading", ucsTypLong, 1048576&
    AddConstant "vbOK", ucsTypLong, 1&
    AddConstant "vbCancel", ucsTypLong, 2&
    AddConstant "vbAbort", ucsTypLong, 3&
    AddConstant "vbRetry", ucsTypLong, 4&
    AddConstant "vbIgnore", ucsTypLong, 5&
    AddConstant "vbYes", ucsTypLong, 6&
    AddConstant "vbNo", ucsTypLong, 7&
    AddConstant "vbIMENoOp", ucsTypLong, 0&
    AddConstant "vbIMEModeNoControl", ucsTypLong, 0&
    AddConstant "vbIMEOn", ucsTypLong, 1&
    AddConstant "vbIMEModeOn", ucsTypLong, 1&
    AddConstant "vbIMEOff", ucsTypLong, 2&
    AddConstant "vbIMEModeOff", ucsTypLong, 2&
    AddConstant "vbIMEDisable", ucsTypLong, 3&
    AddConstant "vbIMEModeDisable", ucsTypLong, 3&
    AddConstant "vbIMEHiragana", ucsTypLong, 4&
    AddConstant "vbIMEModeHiragana", ucsTypLong, 4&
    AddConstant "vbIMEKatakanaDbl", ucsTypLong, 5&
    AddConstant "vbIMEModeKatakana", ucsTypLong, 5&
    AddConstant "vbIMEKatakanaSng", ucsTypLong, 6&
    AddConstant "vbIMEModeKatakanaHalf", ucsTypLong, 6&
    AddConstant "vbIMEAlphaDbl", ucsTypLong, 7&
    AddConstant "vbIMEModeAlphaFull", ucsTypLong, 7&
    AddConstant "vbIMEAlphaSng", ucsTypLong, 8&
    AddConstant "vbIMEModeAlpha", ucsTypLong, 8&
    AddConstant "vbIMEModeHangulFull", ucsTypLong, 9&
    AddConstant "vbIMEModeHangul", ucsTypLong, 10&
    AddConstant "vbCalGreg", ucsTypLong, 0&
    AddConstant "vbCalHijri", ucsTypLong, 1&
    AddConstant "vbNormal", ucsTypLong, 0&
    AddConstant "vbReadOnly", ucsTypLong, 1&
    AddConstant "vbHidden", ucsTypLong, 2&
    AddConstant "vbSystem", ucsTypLong, 4&
    AddConstant "vbVolume", ucsTypLong, 8&
    AddConstant "vbDirectory", ucsTypLong, 16&
    AddConstant "vbArchive", ucsTypLong, 32&
    AddConstant "vbAlias", ucsTypLong, 64&
    AddConstant "vbHide", ucsTypLong, 0&
    AddConstant "vbNormalFocus", ucsTypLong, 1&
    AddConstant "vbMinimizedFocus", ucsTypLong, 2&
    AddConstant "vbMaximizedFocus", ucsTypLong, 3&
    AddConstant "vbNormalNoFocus", ucsTypLong, 4&
    AddConstant "vbMinimizedNoFocus", ucsTypLong, 6&
    AddConstant "vbBlack", ucsTypLong, 0&
    AddConstant "vbRed", ucsTypLong, 255&
    AddConstant "vbGreen", ucsTypLong, 65280&
    AddConstant "vbYellow", ucsTypLong, 65535&
    AddConstant "vbBlue", ucsTypLong, 16711680&
    AddConstant "vbMagenta", ucsTypLong, 16711935&
    AddConstant "vbCyan", ucsTypLong, 16776960&
    AddConstant "vbWhite", ucsTypLong, 16777215&
    AddConstant "vbResBitmap", ucsTypLong, 0&
    AddConstant "vbResIcon", ucsTypLong, 1&
    AddConstant "vbResCursor", ucsTypLong, 2&
    AddConstant "vbLPSmall", ucsTypLong, 0&
    AddConstant "vbLPLarge", ucsTypLong, 1&
    AddConstant "vbLPSmallShell", ucsTypLong, 2&
    AddConstant "vbLPLargeShell", ucsTypLong, 3&
    AddConstant "vbLPCustom", ucsTypLong, 4&
    AddConstant "vbLPDefault", ucsTypLong, 0&
    AddConstant "vbLPMonochrome", ucsTypLong, 1&
    AddConstant "vbLPVGAColor", ucsTypLong, 2&
    AddConstant "vbLPColor", ucsTypLong, 3&
    AddConstant "vbSModeStandalone", ucsTypLong, 0&
    AddConstant "vbSModeAutomation", ucsTypLong, 1&
    AddConstant "vbLogAuto", ucsTypLong, 0&
    AddConstant "vbLogOff", ucsTypLong, 1&
    AddConstant "vbLogToFile", ucsTypLong, 2&
    AddConstant "vbLogToNT", ucsTypLong, 3&
    AddConstant "vbLogOverwrite", ucsTypLong, 16&
    AddConstant "vbLogThreadID", ucsTypLong, 32&
    AddConstant "vbLogEventTypeError", ucsTypLong, 1&
    AddConstant "vbLogEventTypeWarning", ucsTypLong, 2&
    AddConstant "vbLogEventTypeInformation", ucsTypLong, 4&
End Sub
