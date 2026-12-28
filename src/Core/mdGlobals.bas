Attribute VB_Name = "mdGlobals"
'=========================================================================
'
' VeryBasic
'
' Definitions shared by all Core modules
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Public enums
'=========================================================================

#If VeryBasic = 0 Then
Public Enum LongPtr
    [_]
End Enum
#End If

Public Enum UcsCharEnum
    ucsChrTab = 9
    ucsChrLineFeed = 10
    ucsChrReturn = 13
    ucsChrEndOfText = 26
    ucsChrSpace = 32
    ucsChrExclamation = 33
    ucsChrQuote = 34
    ucsChrHash = 35
    ucsChrDollar = 36
    ucsChrPercent = 37
    ucsChrAmpersand = 38
    ucsChrApostrophe = 39
    ucsChrOpenParen = 40
    ucsChrCloseParen = 41
    ucsChrAsterisk = 42
    ucsChrPlus = 43
    ucsChrComma = 44
    ucsChrMinus = 45
    ucsChrDot = 46
    ucsChrSlash = 47
    ucsChr0 = 48
    ucsChr9 = 57
    ucsChrColon = 58
    ucsChrSemicolon = 59
    ucsChrLess = 60
    ucsChrEqual = 61
    ucsChrGreater = 62
    ucsChrAt = 64
    ucsChrUpperA = 65
    ucsChrUpperD = 68
    ucsChrUpperE = 69
    ucsChrUpperF = 70
    ucsChrUpperH = 72
    ucsChrUpperO = 79
    ucsChrUpperZ = 90
    ucsChrOpenBracket = 91
    ucsChrBackslash = 92
    ucsChrCloseBracket = 93
    ucsChrCaret = 94
    ucsChrUnderscore = 95
    ucsChrLowerA = 97
    ucsChrLowerD = 100
    ucsChrLowerE = 101
    ucsChrLowerF = 102
    ucsChrLowerH = 104
    ucsChrLowerO = 111
    ucsChrLowerZ = 122
    ucsChrDelete = 127
    ucsChrNoBreakSpace = 160
End Enum
