VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form fDialogs 
   Caption         =   "Dialogs"
   ClientHeight    =   3000
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3000
   ScaleWidth      =   6000
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog dlgFile 
      Left            =   240
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      CancelError     =   -1  'True
      DefaultExt      =   "tst"
      DialogTitle     =   "Open it"
      Filter          =   "Text (*.txt)|*.txt|Tests (*.tst)|*.tst"
      FilterIndex     =   2
      MaxFileSize     =   2000
   End
   Begin MSComDlg.CommonDialog dlgOther 
      Left            =   960
      Top             =   240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Timer tmrRun 
      Interval        =   50
      Left            =   5400
      Top             =   240
   End
End
Attribute VB_Name = "fDialogs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long

Private m_sFolder       As String

Private Sub Form_Load()
    m_sFolder = App.Path & "\files"
    If GetFileAttributes(m_sFolder) = -1 Then
        MkDir m_sFolder
    End If
    MakeFile "one.tst"
    MakeFile "two.tst"
    With dlgOther
        Log "defaults [" & .FileName & "] [" & .FileTitle & "] [" & .DialogTitle & "] [" & .Filter & "] " & .FilterIndex & " [" & .InitDir & "] [" & .DefaultExt & "] " & .MaxFileSize & " " & .Flags & " " & .CancelError
        Log "color " & .Color & " font [" & .FontName & "] " & .FontSize & " " & .FontBold & " " & .FontItalic & " " & .FontUnderline & " " & .FontStrikethru
        Log "print " & .Min & " " & .Max & " " & .FromPage & " " & .ToPage & " " & .Copies & " " & .PrinterDefault & " " & .Orientation & " " & (.hDC <> 0) & " help [" & .HelpFile & "] " & .HelpCommand & " " & .HelpContext & " [" & .HelpKey & "]"
    End With
End Sub

Private Sub MakeFile(ByVal sFile As String)
    Dim nFile           As Integer

    nFile = FreeFile
    Open m_sFolder & "\" & sFile For Output As #nFile
    Print #nFile, sFile
    Close #nFile
End Sub

Private Function Shorten(ByVal sText As String) As String
    Shorten = Replace(Replace(sText, m_sFolder, "<folder>", , , vbTextCompare), vbNullChar, "<0>")
End Function

Private Sub ShowFile(ByVal sText As String)
    With dlgFile
        Log sText & " [" & Shorten(.FileName) & "] [" & .FileTitle & "] " & .FilterIndex & " " & Hex$(.Flags) & " [" & Shorten(.InitDir) & "] same folder " & (CurDir$ = App.Path)
    End With
End Sub

Private Sub tmrRun_Timer()
    tmrRun.Enabled = False
    On Error Resume Next
    TestFiles
    Log "error " & Err.Number
    TestColors
    Log "error " & Err.Number
    TestFonts
    Log "error " & Err.Number
    TestPrinter
    Log "error " & Err.Number
    TestErrors
    Log "error " & Err.Number
    Unload Me
End Sub

Private Sub TestFiles()
    ChDrive App.Path
    ChDir App.Path
    dlgFile.InitDir = m_sFolder
    AnswerDialog "Open it", "one", 1
    dlgFile.ShowOpen
    ShowFile "opened"
    On Error Resume Next
    AnswerDialog "Open it", "", 2
    dlgFile.ShowOpen
    Log Err.Number & " " & Err.Description
    ShowFile "cancelled"
    Err.Clear
    dlgFile.CancelError = False
    AnswerDialog "Open it", "", 2
    dlgFile.ShowOpen
    Log Err.Number
    ShowFile "cancelled"
    dlgFile.Flags = cdlOFNExplorer Or cdlOFNAllowMultiselect Or cdlOFNHideReadOnly
    dlgFile.FileName = ""
    AnswerDialog "Open it", """one.tst"" ""two.tst""", 1
    dlgFile.ShowOpen
    ShowFile "several"
    dlgFile.FileName = ""
    AnswerDialog "Open it", """one.tst""", 1
    dlgFile.Action = 1
    ShowFile "single"
    dlgFile.Flags = cdlOFNOverwritePrompt Or cdlOFNPathMustExist
    dlgFile.DialogTitle = "Save it"
    dlgFile.FileName = "three"
    AnswerDialog "Save it", "", 1
    dlgFile.ShowSave
    ShowFile "saved"
    dlgFile.DefaultExt = "txt"
    dlgFile.Flags = 0
    dlgFile.FileName = ""
    AnswerDialog "Save it", "one.tst", 1
    dlgFile.ShowOpen
    ShowFile "other extension"
    dlgFile.FileName = "a?b"
    AnswerDialog "Save it", "", 2
    dlgFile.ShowSave
    Log Err.Number & " " & Err.Description
    ShowFile "bad name"
End Sub

Private Sub TestColors()
    dlgOther.Color = &H123456
    dlgOther.Flags = cdlCCRGBInit
    AnswerDialog "Color", "", 1
    dlgOther.ShowColor
    Log "color " & Hex$(dlgOther.Color) & " " & Hex$(dlgOther.Flags)
    dlgOther.CancelError = True
    On Error Resume Next
    AnswerDialog "Color", "", 2
    dlgOther.ShowColor
    Log Err.Number & " " & Hex$(dlgOther.Color)
End Sub

Private Sub ShowFontValues(ByVal sText As String)
    With dlgOther
        Log sText & " " & .FontName & " " & .FontSize & " " & .FontBold & " " & .FontItalic & " " & .FontUnderline & " " & .FontStrikethru & " " & Hex$(.Color) & " " & Hex$(.Flags)
    End With
End Sub

Private Sub TestFonts()
    On Error Resume Next
    dlgOther.Flags = 0
    AnswerDialog "Font", "", 1
    dlgOther.ShowFont
    Log Err.Number & " " & Err.Description
    Err.Clear
    dlgOther.Flags = cdlCFScreenFonts Or cdlCFEffects
    dlgOther.FontName = "Tahoma"
    dlgOther.FontSize = 12
    dlgOther.FontBold = True
    dlgOther.FontUnderline = True
    dlgOther.Color = vbRed
    AnswerDialog "Font", "", 1
    dlgOther.ShowFont
    Log Err.Number & " " & Err.Description
    ShowFontValues "font"
    AnswerDialog "Font", "", 2
    dlgOther.ShowFont
    Log Err.Number
    ShowFontValues "font"
End Sub

'--- without a dialog and without a document
Private Sub TestPrinter()
    dlgOther.PrinterDefault = False
    dlgOther.Flags = cdlPDReturnDefault Or cdlPDReturnDC
    dlgOther.ShowPrinter
    Log "printer " & dlgOther.Copies & " " & dlgOther.Orientation & " " & dlgOther.FromPage
#If VeryBasic Then
    '--- not with VB6, which would change the default printer
    Log (dlgOther.hDC <> 0) & " " & (dlgOther.hDC <> Printer.hDC)
    dlgOther.PrinterDefault = True
    dlgOther.ShowPrinter
    Log (LenB(Printer.DeviceName) <> 0) & " " & (Printer.Orientation = dlgOther.Orientation) & " " & (Printer.ScaleWidth > 0)
    '--- short names, VB6 has another dialog for them
    dlgFile.Flags = cdlOFNAllowMultiselect
    dlgFile.FileName = ""
    AnswerDialog "Save it", """one.tst"" ""two.tst""", 1
    dlgFile.ShowOpen
    Log Mid$(dlgFile.FileName, InStr(dlgFile.FileName, " ")) & " " & (InStr(dlgFile.FileName, ":\") = 2) & " [" & dlgFile.FileTitle & "]"
#End If
    On Error Resume Next
    dlgOther.Flags = cdlPDNoPageNums
    AnswerDialog "Print", "", 2
    dlgOther.ShowPrinter
    Log Err.Number & " " & Hex$(dlgOther.Flags)
End Sub

Private Sub TestErrors()
    On Error Resume Next
    dlgOther.Action = 0
    Log Err.Number
    Err.Clear
    dlgOther.Action = 9
    Log Err.Number & " " & Err.Description
    Err.Clear
    dlgOther.MaxFileSize = 0
    Log Err.Number & " " & Err.Description
    Err.Clear
    dlgOther.FilterIndex = -5
    Log Err.Number & " " & dlgOther.FilterIndex
    Err.Clear
    dlgOther.FontSize = -1
    Log Err.Number & " " & dlgOther.FontSize
    Err.Clear
    dlgOther.Copies = 0
    Log Err.Number & " " & dlgOther.Copies
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "unload"
End Sub