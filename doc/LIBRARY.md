# Built-in functions and constants

Generated from `build/builtins.txt`, do not edit. They work as in VB6. Values in square brackets are used when an argument is left out.

## Strings

| Function | Result | Parameters |
|---|---|---|
| `Asc` | Integer | String |
| `AscB` | Byte | String |
| `AscW` | Integer | String |
| `Chr` | String | Long |
| `ChrB` | String | Long |
| `ChrW` | String | Long |
| `Filter` | String() | Variant, String, Boolean [True], Long [0] |
| `Format` | String | Variant, String [""], Long [1], Long [1] |
| `FormatCurrency` | String | Variant, Long [-1], Long [-2], Long [-2], Long [-2] |
| `FormatDateTime` | String | Variant, Long [0] |
| `FormatNumber` | String | Variant, Long [-1], Long [-2], Long [-2], Long [-2] |
| `FormatPercent` | String | Variant, Long [-1], Long [-2], Long [-2], Long [-2] |
| `InStr` | Long | Long, String, String, Long [0] |
| `InStrB` | Long | Long, String, String, Long [0] |
| `InStrRev` | Long | String, String, Long [-1], Long [0] |
| `Join` | String | Variant, String [" "] |
| `LCase` | String | String |
| `Left` | String | String, Long |
| `LeftB` | String | String, Long |
| `Len` | Long | String |
| `LenB` | Long | String |
| `LTrim` | String | String |
| `Mid` | String | String, Long, Long [2147483647] |
| `MidB` | String | String, Long, Long [2147483647] |
| `Replace` | String | String, String, String, Long [1], Long [-1], Long [0] |
| `Right` | String | String, Long |
| `RightB` | String | String, Long |
| `RTrim` | String | String |
| `Space` | String | Long |
| `Split` | String() | String, String [" "], Long [-1], Long [0] |
| `Str` | String | Variant |
| `StrComp` | Integer | String, String, Long [0] |
| `StrConv` | String | String, Long, Long [0] |
| `String` | String | Long, Variant |
| `StrReverse` | String | String |
| `Trim` | String | String |
| `UCase` | String | String |
| `Val` | Double | String |

## Math

| Function | Result | Parameters |
|---|---|---|
| `Abs` | type of the argument | Variant |
| `Atn` | Double | Double |
| `Cos` | Double | Double |
| `Exp` | Double | Double |
| `Fix` | type of the argument | Variant |
| `Hex` | String | Variant |
| `Int` | type of the argument | Variant |
| `Log` | Double | Double |
| `Oct` | String | Variant |
| `Partition` | String | Long, Long, Long, Long |
| `Randomize` |  | Variant [] |
| `Rnd` | Single | Single [1] |
| `Round` | type of the argument | Variant, Long [0] |
| `Sgn` | Integer | Variant |
| `Sin` | Double | Double |
| `Sqr` | Double | Double |
| `Tan` | Double | Double |

## Dates

| Function | Result | Parameters |
|---|---|---|
| `Date` | Date |  |
| `DateAdd` | Date | String, Double, Date |
| `DateDiff` | Long | String, Date, Date, Long [1], Long [1] |
| `DatePart` | Integer | String, Date, Long [1], Long [1] |
| `DateSerial` | Date | Integer, Integer, Integer |
| `DateValue` | Date | String |
| `Day` | Integer | Date |
| `Hour` | Integer | Date |
| `Minute` | Integer | Date |
| `Month` | Integer | Date |
| `MonthName` | String | Long, Boolean [False] |
| `Now` | Date |  |
| `Second` | Integer | Date |
| `Time` | Date |  |
| `Timer` | Single |  |
| `TimeSerial` | Date | Integer, Integer, Integer |
| `TimeValue` | Date | String |
| `Weekday` | Integer | Date, Long [1] |
| `WeekdayName` | String | Long, Boolean [False], Long [0] |
| `Year` | Integer | Date |

## Values

| Function | Result | Parameters |
|---|---|---|
| `Array` | Variant | ParamArray |
| `CDec` | Variant | Variant |
| `CallByName` | Variant | Object, String, Long, ParamArray |
| `Choose` | Variant | Double, ParamArray |
| `CVErr` | Variant | Long |
| `IIf` | Variant | Boolean, Variant, Variant |
| `IsArray` | Boolean | Variant |
| `IsDate` | Boolean | Variant |
| `IsEmpty` | Boolean | Variant |
| `IsError` | Boolean | Variant |
| `IsMissing` | Boolean | Variant |
| `IsNull` | Boolean | Variant |
| `IsNumeric` | Boolean | Variant |
| `IsObject` | Boolean | Variant |
| `LBound` | Long | variable, Long [1] |
| `ObjPtr` | Long | Object |
| `StrPtr` | Long | variable |
| `Switch` | Variant | ParamArray |
| `TypeName` | String | Variant |
| `UBound` | Long | variable, Long [1] |
| `VarPtr` | Long | variable |
| `VarType` | Integer | Variant |

## Finance

| Function | Result | Parameters |
|---|---|---|
| `DDB` | Double | Double, Double, Double, Double, Double [2] |
| `FV` | Double | Double, Double, Double, Double [0], Long [0] |
| `IPmt` | Double | Double, Double, Double, Double, Double [0], Long [0] |
| `IRR` | Double | Variant, Double [0.1] |
| `MIRR` | Double | Variant, Double, Double |
| `NPer` | Double | Double, Double, Double, Double [0], Long [0] |
| `NPV` | Double | Double, Variant |
| `Pmt` | Double | Double, Double, Double, Double [0], Long [0] |
| `PPmt` | Double | Double, Double, Double, Double, Double [0], Long [0] |
| `PV` | Double | Double, Double, Double, Double [0], Long [0] |
| `Rate` | Double | Double, Double, Double, Double [0], Long [0], Double [0.1] |
| `SLN` | Double | Double, Double, Double |
| `SYD` | Double | Double, Double, Double, Double |

## Files

| Function | Result | Parameters |
|---|---|---|
| `ChDir` |  | String |
| `ChDrive` |  | String |
| `CurDir` | String | String [""] |
| `Dir` | String | Variant [], Long [0] |
| `EOF` | Boolean | Long |
| `FileAttr` | Long | Long, Long [1] |
| `FileCopy` |  | String, String |
| `FileDateTime` | Date | String |
| `FileLen` | Long | String |
| `FreeFile` | Integer | Long [0] |
| `Spc` | Variant | Long |
| `Tab` | Variant | Long [-2147483648] |
| `GetAttr` | Long | String |
| `Input` | String | Long, Long |
| `InputB` | String | Long, Long |
| `Kill` |  | String |
| `Loc` | Long | Long |
| `LOF` | Long | Long |
| `MkDir` |  | String |
| `Reset` |  |  |
| `RmDir` |  | String |
| `Seek` | Long | Long |
| `SetAttr` |  | String, Long |

## System

| Function | Result | Parameters |
|---|---|---|
| `AppActivate` |  | String, Boolean [False] |
| `Beep` |  |  |
| `Command` | String |  |
| `CreateObject` | Object | String, String [""] |
| `DeleteSetting` |  | String, String [""], String [""] |
| `DoEvents` | Integer |  |
| `Environ` | String | Variant |
| `GetObject` | Object | Variant [], Variant [] |
| `GetAllSettings` | Variant | String, String |
| `GetSetting` | String | String, String, String, String [""] |
| `InputBox` | String | String, String [""], String [""], Variant [], Variant [], Variant [], Variant [] |
| `LoadPicture` | Object | Variant [], Variant [], Variant [], Variant [], Variant [] |
| `LoadResData` | Variant | Variant, Variant |
| `LoadResPicture` | Object | Variant, Integer |
| `LoadResString` | String | Long |
| `MsgBox` | Long | String, Long [0], Variant [], Variant [], Variant [] |
| `QBColor` | Long | Integer |
| `RGB` | Long | Integer, Integer, Integer |
| `SavePicture` |  | Object, String |
| `SaveSetting` |  | String, String, String, String |
| `SendKeys` |  | String, Boolean [False] |
| `Shell` | Double | String, Long [2] |

## Objects

| Function | Result | Parameters |
|---|---|---|
| `Debug.Assert` |  | Boolean |
| `Debug.Print` |  | ParamArray, Boolean |
| `Erl` | Long |  |
| `Error` | String | Variant [] |
| `Err.Clear` |  |  |
| `Err.Description` | String |  |
| `Err.HelpContext` | Long |  |
| `Err.HelpFile` | String |  |
| `Err.LastDllError` | Long |  |
| `Err.Number` | Long |  |
| `Err.Raise` |  | Long, Variant [], Variant [], Variant [], Variant [] |
| `Err.Source` | String |  |

## Characters

| Constant | Value |
|---|---|
| `vbBack` | `\b` |
| `vbCr` | `\r` |
| `vbCrLf` | `\r\n` |
| `vbFormFeed` | `\f` |
| `vbLf` | `\n` |
| `vbNewLine` | `\r\n` |
| `vbNullChar` | `\0` |
| `vbNullString` | empty string |
| `vbTab` | `\t` |
| `vbVerticalTab` | `\v` |
| `vbObjectError` | -2147221504 |

## Comparison and conversion

| Constant | Value |
|---|---|
| `vbBinaryCompare` | 0 |
| `vbTextCompare` | 1 |
| `vbDatabaseCompare` | 2 |
| `vbUseCompareOption` | -1 |
| `vbUpperCase` | 1 |
| `vbLowerCase` | 2 |
| `vbProperCase` | 3 |
| `vbWide` | 4 |
| `vbNarrow` | 8 |
| `vbKatakana` | 16 |
| `vbHiragana` | 32 |
| `vbUnicode` | 64 |
| `vbFromUnicode` | 128 |
| `vbTrue` | -1 |
| `vbFalse` | 0 |
| `vbUseDefault` | -2 |
| `vbMethod` | 1 |
| `vbGet` | 2 |
| `vbLet` | 4 |
| `vbSet` | 8 |

## Types

| Constant | Value |
|---|---|
| `vbEmpty` | 0 |
| `vbNull` | 1 |
| `vbInteger` | 2 |
| `vbLong` | 3 |
| `vbSingle` | 4 |
| `vbDouble` | 5 |
| `vbCurrency` | 6 |
| `vbDate` | 7 |
| `vbString` | 8 |
| `vbObject` | 9 |
| `vbError` | 10 |
| `vbBoolean` | 11 |
| `vbVariant` | 12 |
| `vbDataObject` | 13 |
| `vbDecimal` | 14 |
| `vbByte` | 17 |
| `vbLongLong` | 20 |
| `vbUserDefinedType` | 36 |
| `vbArray` | 8192 |

## Dates and formats

| Constant | Value |
|---|---|
| `vbUseSystem` | 0 |
| `vbUseSystemDayOfWeek` | 0 |
| `vbSunday` | 1 |
| `vbMonday` | 2 |
| `vbTuesday` | 3 |
| `vbWednesday` | 4 |
| `vbThursday` | 5 |
| `vbFriday` | 6 |
| `vbSaturday` | 7 |
| `vbFirstJan1` | 1 |
| `vbFirstFourDays` | 2 |
| `vbFirstFullWeek` | 3 |
| `vbGeneralDate` | 0 |
| `vbLongDate` | 1 |
| `vbShortDate` | 2 |
| `vbLongTime` | 3 |
| `vbShortTime` | 4 |

## Message boxes

| Constant | Value |
|---|---|
| `vbOKOnly` | 0 |
| `vbOKCancel` | 1 |
| `vbAbortRetryIgnore` | 2 |
| `vbYesNoCancel` | 3 |
| `vbYesNo` | 4 |
| `vbRetryCancel` | 5 |
| `vbCritical` | 16 |
| `vbQuestion` | 32 |
| `vbExclamation` | 48 |
| `vbInformation` | 64 |
| `vbDefaultButton1` | 0 |
| `vbDefaultButton2` | 256 |
| `vbDefaultButton3` | 512 |
| `vbDefaultButton4` | 768 |
| `vbApplicationModal` | 0 |
| `vbSystemModal` | 4096 |
| `vbMsgBoxHelpButton` | 16384 |
| `vbMsgBoxSetForeground` | 65536 |
| `vbMsgBoxRight` | 524288 |
| `vbMsgBoxRtlReading` | 1048576 |
| `vbOK` | 1 |
| `vbCancel` | 2 |
| `vbAbort` | 3 |
| `vbRetry` | 4 |
| `vbIgnore` | 5 |
| `vbYes` | 6 |
| `vbNo` | 7 |

## Calendars and input methods

| Constant | Value |
|---|---|
| `vbIMENoOp` | 0 |
| `vbIMEModeNoControl` | 0 |
| `vbIMEOn` | 1 |
| `vbIMEModeOn` | 1 |
| `vbIMEOff` | 2 |
| `vbIMEModeOff` | 2 |
| `vbIMEDisable` | 3 |
| `vbIMEModeDisable` | 3 |
| `vbIMEHiragana` | 4 |
| `vbIMEModeHiragana` | 4 |
| `vbIMEKatakanaDbl` | 5 |
| `vbIMEModeKatakana` | 5 |
| `vbIMEKatakanaSng` | 6 |
| `vbIMEModeKatakanaHalf` | 6 |
| `vbIMEAlphaDbl` | 7 |
| `vbIMEModeAlphaFull` | 7 |
| `vbIMEAlphaSng` | 8 |
| `vbIMEModeAlpha` | 8 |
| `vbIMEModeHangulFull` | 9 |
| `vbIMEModeHangul` | 10 |
| `vbCalGreg` | 0 |
| `vbCalHijri` | 1 |

## Files and windows

| Constant | Value |
|---|---|
| `vbNormal` | 0 |
| `vbReadOnly` | 1 |
| `vbHidden` | 2 |
| `vbSystem` | 4 |
| `vbVolume` | 8 |
| `vbDirectory` | 16 |
| `vbArchive` | 32 |
| `vbAlias` | 64 |
| `vbHide` | 0 |
| `vbNormalFocus` | 1 |
| `vbMinimizedFocus` | 2 |
| `vbMaximizedFocus` | 3 |
| `vbNormalNoFocus` | 4 |
| `vbMinimizedNoFocus` | 6 |

## Colors

| Constant | Value |
|---|---|
| `vbBlack` | 0 |
| `vbRed` | 255 |
| `vbGreen` | 65280 |
| `vbYellow` | 65535 |
| `vbBlue` | 16711680 |
| `vbMagenta` | 16711935 |
| `vbCyan` | 16776960 |
| `vbWhite` | 16777215 |

## Pictures

| Constant | Value |
|---|---|
| `vbResBitmap` | 0 |
| `vbResIcon` | 1 |
| `vbResCursor` | 2 |
| `vbLPSmall` | 0 |
| `vbLPLarge` | 1 |
| `vbLPSmallShell` | 2 |
| `vbLPLargeShell` | 3 |
| `vbLPCustom` | 4 |
| `vbLPDefault` | 0 |
| `vbLPMonochrome` | 1 |
| `vbLPVGAColor` | 2 |
| `vbLPColor` | 3 |

## Application

| Constant | Value |
|---|---|
| `vbSModeStandalone` | 0 |
| `vbSModeAutomation` | 1 |
| `vbLogAuto` | 0 |
| `vbLogOff` | 1 |
| `vbLogToFile` | 2 |
| `vbLogToNT` | 3 |
| `vbLogOverwrite` | 16 |
| `vbLogThreadID` | 32 |
| `vbLogEventTypeError` | 1 |
| `vbLogEventTypeWarning` | 2 |
| `vbLogEventTypeInformation` | 4 |

## Library files

Written in VeryBasic, in `src/Std`. Their names need no `Import` and are used with the prefix, such as `Console.WriteLine`.

| Name | Declaration |
|---|---|
| `ActiveX.Licenses` | `Property Get Licenses() As LicensesCollection` |
| `ActiveX.CreateActiveXControl` | `Function CreateActiveXControl(sClass As String) As Object` |
| `ActiveX.CreateControlSite` | `Function CreateControlSite(oBase As ControlBase) As OleTypes.IOleClientSite` |
| `App.Comments` | `Const Comments As String` |
| `App.CompanyName` | `Const CompanyName As String` |
| `App.FileDescription` | `Const FileDescription As String` |
| `App.LegalCopyright` | `Const LegalCopyright As String` |
| `App.LegalTrademarks` | `Const LegalTrademarks As String` |
| `App.Major` | `Const Major As Integer` |
| `App.Minor` | `Const Minor As Integer` |
| `App.ProductName` | `Const ProductName As String` |
| `App.Revision` | `Const Revision As Integer` |
| `App.Path` | `Property Get Path() As String` |
| `App.EXEName` | `Property Get EXEName() As String` |
| `App.Title` | `Property Get Title() As String` |
| `App.hInstance` | `Property Get hInstance() As LongPtr` |
| `App.PrevInstance` | `Property Get PrevInstance() As Boolean` |
| `App.TaskVisible` | `Property Get TaskVisible() As Boolean` |
| `App.HelpFile` | `Property Get HelpFile() As String` |
| `App.ThreadID` | `Property Get ThreadID() As Long` |
| `App.LogMode` | `Property Get LogMode() As Long` |
| `App.LogPath` | `Property Get LogPath() As String` |
| `App.StartMode` | `Property Get StartMode() As Long` |
| `App.UnattendedApp` | `Property Get UnattendedApp() As Boolean` |
| `App.NonModalAllowed` | `Property Get NonModalAllowed() As Boolean` |
| `App.RetainedProject` | `Property Get RetainedProject() As Boolean` |
| `App.OleServerBusyTimeout` | `Property Get OleServerBusyTimeout() As Long` |
| `App.OleRequestPendingTimeout` | `Property Get OleRequestPendingTimeout() As Long` |
| `App.OleServerBusyRaiseError` | `Property Get OleServerBusyRaiseError() As Boolean` |
| `App.OleServerBusyMsgText` | `Property Get OleServerBusyMsgText() As String` |
| `App.OleServerBusyMsgTitle` | `Property Get OleServerBusyMsgTitle() As String` |
| `App.OleRequestPendingMsgText` | `Property Get OleRequestPendingMsgText() As String` |
| `App.OleRequestPendingMsgTitle` | `Property Get OleRequestPendingMsgTitle() As String` |
| `App.LogEvent` | `Sub LogEvent(ByVal LogBuffer As String, Optional ByVal EventType As Variant)` |
| `App.StartLogging` | `Sub StartLogging(ByVal LogTarget As String, ByVal LogModes As Long)` |
| `Console.Write` | `Sub Write(Optional ByVal Text As String)` |
| `Console.WriteLine` | `Sub WriteLine(Optional ByVal Text As String)` |
| `Console.WriteError` | `Sub WriteError(Optional ByVal Text As String)` |
| `Console.ReadLine` | `Function ReadLine() As String` |
| `Forms.Screen` | `Property Get Screen() As ScreenObject` |
| `Forms.Clipboard` | `Property Get Clipboard() As ClipboardObject` |
| `Forms.Printers` | `Property Get Printers() As PrintersCollection` |
| `Forms.Forms` | `Property Get Forms() As FormsCollection` |
| `Forms.GetControlArray` | `Function GetControlArray(ByVal lpArray As LongPtr, ByVal oOwner As Object) As ControlArray` |
| `Forms.Load` | `Sub Load(ByVal oObject As Object)` |
| `Forms.Unload` | `Sub Unload(ByVal oObject As Object)` |
| `Forms.LoadElement` | `Sub LoadElement(ByVal oFirst As Object, ByVal oControl As Object, ByVal lIndex As Long)` |
| `Forms.CheckElement` | `Sub CheckElement(ByVal oControl As Object, ByVal lIndex As Long)` |
| `Forms.UnloadElement` | `Sub UnloadElement(ByVal oControl As Object)` |
| `Forms.MakeFont` | `Function MakeFont(sName As String, ByVal dblSize As Double, Optional ByVal Bold As Boolean, Optional ByVal Italic As Boolean, Optional ByVal Underline As Boolean, Optional ByVal Strikethrough As Boolean, Optional ByVal Weight As Integer, Optional ByVal Charset As Integer) As StdFont` |
| `Forms.MakePicture` | `Function MakePicture(baImage() As Byte) As StdPicture` |
| `Forms.RunForms` | `Sub RunForms()` |
| `Forms.DoEvents` | `Function DoEvents() As Integer` |
| `Forms.TrackHostFocus` | `Sub TrackHostFocus()` |
| `Forms.GetToolTip` | `Function GetToolTip() As String` |
| `ModernSubclassing.ThunkPrivateData` | `Property Get ThunkPrivateData(pThunk As IUnknown, Optional ByVal Index As Long) As LongPtr` |
| `ModernSubclassing.InitAddressOfMethod` | `Function InitAddressOfMethod(pObj As Object, ByVal MethodParamCount As Long) As Object` |
| `ModernSubclassing.InitSubclassingThunk` | `Function InitSubclassingThunk(ByVal hWnd As LongPtr, pObj As Object, ByVal pfnCallback As LongPtr) As IUnknown` |
| `ModernSubclassing.InitHookingThunk` | `Function InitHookingThunk(ByVal idHook As Long, pObj As Object, ByVal pfnCallback As LongPtr) As IUnknown` |
| `ModernSubclassing.InitFireOnceTimerThunk` | `Function InitFireOnceTimerThunk(pObj As Object, ByVal pfnCallback As LongPtr, Optional ByVal Delay As Long) As IUnknown` |
| `ModernSubclassing.InitCleanupThunk` | `Function InitCleanupThunk(ByVal hHandle As LongPtr, sModuleName As String, sProcName As String) As IUnknown` |
| `ModernSubclassing.CallNextHookProc` | `Function CallNextHookProc(pHook As IUnknown, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr` |
