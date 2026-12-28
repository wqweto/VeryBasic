VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "richtx32.ocx"
Begin VB.Form fRich 
   Caption         =   "Rich text"
   ClientHeight    =   4500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4500
   ScaleWidth      =   6000
   StartUpPosition =   3  'Windows Default
   Begin RichTextLib.RichTextBox rtbMain 
      Height          =   2055
      Left            =   240
      TabIndex        =   0
      Top             =   240
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   3625
      _Version        =   393217
      Enabled         =   -1  'True
      HideSelection   =   0   'False
      ScrollBars      =   3
   End
   Begin RichTextLib.RichTextBox rtbOther 
      Height          =   1335
      Left            =   240
      TabIndex        =   1
      Top             =   2520
      Width           =   5415
      _ExtentX        =   9551
      _ExtentY        =   2355
      _Version        =   393217
   End
   Begin RichTextLib.RichTextBox rtbData 
      Height          =   495
      Left            =   960
      TabIndex        =   2
      Top             =   3960
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   873
      _Version        =   393217
      ReadOnly        =   -1  'True
      RightMargin     =   50000
      TextRTF         =   $"fRich.frx":0000
   End
   Begin VB.Label labLong 
      Caption         =   $"fRich.frx":00DE
      Height          =   495
      Left            =   3960
      TabIndex        =   3
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Timer tmrRun 
      Interval        =   50
      Left            =   240
      Top             =   3960
   End
End
Attribute VB_Name = "fRich"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private m_bQuiet            As Boolean
Private m_lSection          As Long

Private Sub Form_Load()
    With rtbOther
        Log "defaults [" & .Text & "] " & .Appearance & " " & .BorderStyle & " " & .AutoVerbMenu & " " & .BulletIndent & " " & .DisableNoScroll & " " & .Enabled & " [" & .FileName & "] " & .HideSelection & " " & .Locked & " " & .MaxLength & " " & .MultiLine & " " & .RightMargin & " " & .ScrollBars & " " & .OLEDragMode & " " & .OLEDropMode & " " & Hex$(.BackColor)
        Log "font " & .Font.Name & " " & .Font.Size & " " & .Font.Bold
        Log "selection " & .SelStart & " " & .SelLength & " " & .SelText & " " & .SelBold & " " & .SelItalic & " " & .SelUnderline & " " & .SelStrikeThru & " " & .SelColor & " " & .SelFontName & " " & .SelFontSize
        Log "paragraph " & .SelAlignment & " " & .SelIndent & " " & .SelHangingIndent & " " & .SelRightIndent & " " & .SelBullet & " " & .SelTabCount & " " & .SelCharOffset & " " & .SelProtected
        Log "types " & TypeName(.SelBold) & " " & TypeName(.SelColor) & " " & TypeName(.SelFontName) & " " & TypeName(.SelFontSize) & " " & TypeName(.SelAlignment) & " " & TypeName(.SelIndent) & " " & TypeName(.SelTabCount) & " " & TypeName(.SelCharOffset) & " " & TypeName(.SelBullet)
    End With
End Sub

Private Sub ShowData()
    With rtbData
        Log "data [" & Shorten(.Text) & "] " & .SelStart & " " & .Locked & " " & .RightMargin
        .SelStart = 6
        Log "  " & ShowNull(.SelBold) & " " & ShowNull(.SelFontName) & " " & ShowNull(.SelFontSize)
        .SelStart = 20
        Log "  " & ShowNull(.SelBold) & " " & ShowNull(.SelColor)
        .SelStart = 27
        Log "  " & ShowNull(.SelAlignment) & " " & ShowNull(.SelFontName)
    End With
    Log "caption " & Len(labLong.Caption) & " " & Left$(labLong.Caption, 20)
End Sub

Private Function Shorten(ByVal sText As String) As String
    Shorten = Replace(Replace(sText, vbCr, "<r>"), vbLf, "<n>")
End Function

Private Function ShowNull(ByVal vValue As Variant) As String
    If IsNull(vValue) Then
        ShowNull = "Null"
    ElseIf VarType(vValue) = vbSingle Then
        ShowNull = Format$(vValue, "0.00")
    Else
        ShowNull = vValue
    End If
End Function

Private Sub ShowText(ByVal sWhat As String)
    m_bQuiet = True
    Log sWhat & ": [" & Shorten(rtbMain.Text) & "] " & rtbMain.SelStart & " " & rtbMain.SelLength & " [" & Shorten(rtbMain.SelText) & "]"
    m_bQuiet = False
End Sub

Private Sub ShowFormat(ByVal sWhat As String)
    With rtbMain
        Log sWhat & ": " & ShowNull(.SelBold) & " " & ShowNull(.SelItalic) & " " & ShowNull(.SelUnderline) & " " & ShowNull(.SelStrikeThru) & " " & ShowNull(.SelColor) & " " & ShowNull(.SelFontName) & " " & ShowNull(.SelFontSize)
        Log "  " & ShowNull(.SelAlignment) & " " & ShowNull(.SelIndent) & " " & ShowNull(.SelHangingIndent) & " " & ShowNull(.SelRightIndent) & " " & ShowNull(.SelBullet) & " " & ShowNull(.SelTabCount) & " " & ShowNull(.SelCharOffset) & " " & ShowNull(.SelProtected)
    End With
End Sub

Private Sub tmrRun_Timer()
    tmrRun.Enabled = False
    m_lSection = m_lSection + 1
    Log "=== " & m_lSection
    On Error Resume Next
    Select Case m_lSection
    Case 1
        ShowData
        TestText
    Case 2
        TestFormats
    Case 3
        TestParagraphs
    Case 4
        TestFind
    Case 5
        TestFiles
    Case 6
        TestRtf
    Case 7
        TestOther
    Case Else
        Unload Me
        Exit Sub
    End Select
    If Err.Number <> 0 Then
        Log "error " & Err.Number & " " & Err.Description
    End If
    tmrRun.Enabled = True
End Sub

Private Sub TestText()
    rtbMain.Text = "one" & vbCrLf & "two" & vbCrLf & "three"
    ShowText "text"
    rtbMain.Text = "one" & vbCrLf & "two" & vbCrLf & "three"
    ShowText "same"
    rtbMain.SelStart = 5
    ShowText "start"
    rtbMain.SelLength = 3
    ShowText "length"
    rtbMain.SelStart = 5
    ShowText "same start"
    rtbMain.SelLength = 100
    ShowText "too long"
    rtbMain.SelStart = 100
    ShowText "too far"
    rtbMain.SelStart = 3
    rtbMain.SelLength = 2
    ShowText "line end"
    rtbMain.SelText = "+"
    ShowText "replaced"
    rtbMain.SelText = "a" & vbCrLf & "b"
    ShowText "two lines"
    rtbMain.SelText = "c" & vbLf & "d" & vbCr & "e"
    ShowText "other line ends"
    Log "lines " & rtbMain.GetLineFromChar(0) & " " & rtbMain.GetLineFromChar(6) & " " & rtbMain.GetLineFromChar(12) & " " & rtbMain.GetLineFromChar(1000)
    rtbMain.SelStart = 1
    rtbMain.SelLength = 1
    rtbMain.SelText = ""
    ShowText "removed"
    On Error Resume Next
    rtbMain.SelLength = -1
    Log "error " & Err.Number & " " & Err.Description
    ShowText "negative"
    rtbMain.SetFocus
    SendMessage rtbMain.hWnd, &H102, 88, 0
    ShowText "typed"
    SendMessage rtbMain.hWnd, &H102, 13, 0
    ShowText "enter"
    SendMessage rtbMain.hWnd, &H102, 8, 0
    ShowText "back"
    rtbMain.Text = ""
    ShowText "empty"
End Sub

Private Sub TestFormats()
    rtbMain.Text = "plain bold end"
    ShowFormat "start"
    rtbMain.SelStart = 6
    rtbMain.SelLength = 4
    rtbMain.SelBold = True
    rtbMain.SelItalic = True
    rtbMain.SelUnderline = True
    rtbMain.SelStrikeThru = True
    rtbMain.SelColor = vbRed
    rtbMain.SelFontName = "Courier New"
    rtbMain.SelFontSize = 14
    rtbMain.SelCharOffset = 60
    ShowFormat "bold"
    rtbMain.SelStart = 0
    ShowFormat "at the start"
    rtbMain.SelLength = 8
    ShowFormat "both"
    rtbMain.SelBold = False
    rtbMain.SelColor = vbBlue
    rtbMain.SelFontSize = 10
    ShowFormat "cleared"
    rtbMain.SelStart = 7
    ShowFormat "caret"
    rtbMain.SelStart = 14
    rtbMain.SelBold = True
    rtbMain.SelText = "new"
    ShowText "added"
    ShowFormat "after it"
    rtbMain.SelStart = 14
    rtbMain.SelLength = 3
    ShowFormat "the new one"
    rtbMain.SelStart = 0
    rtbMain.SelLength = 0
    rtbMain.Text = "other"
    ShowFormat "other text"
    rtbMain.SelColor = vbButtonFace
    Log "system color " & Hex$(rtbMain.SelColor)
End Sub

Private Sub TestParagraphs()
    rtbMain.Text = "first" & vbCrLf & "second" & vbCrLf & "third"
    rtbMain.SelStart = 8
    rtbMain.SelAlignment = rtfCenter
    ShowFormat "center"
    rtbMain.SelStart = 0
    rtbMain.SelLength = 10
    ShowFormat "two"
    rtbMain.SelLength = 0
    rtbMain.SelAlignment = rtfRight
    rtbMain.SelIndent = 300
    ShowFormat "indent"
    rtbMain.SelHangingIndent = 150
    ShowFormat "hanging"
    rtbMain.SelIndent = 600
    rtbMain.SelRightIndent = 450
    ShowFormat "both"
    rtbMain.BulletIndent = 240
    rtbMain.SelBullet = True
    ShowFormat "bullet"
    rtbMain.SelBullet = False
    ShowFormat "no bullet"
    rtbMain.SelStart = 15
    rtbMain.SelTabCount = 2
    rtbMain.SelTabs(0) = 500
    rtbMain.SelTabs(1) = 1200
    Log "tabs " & rtbMain.SelTabCount & " " & ShowNull(rtbMain.SelTabs(0)) & " " & ShowNull(rtbMain.SelTabs(1))
    rtbMain.SelTabCount = 1
    Log "tabs " & rtbMain.SelTabCount & " " & ShowNull(rtbMain.SelTabs(0))
    ScaleMode = vbPixels
    ShowFormat "pixels"
    rtbMain.SelIndent = 10
    ScaleMode = vbTwips
    ShowFormat "twips"
    On Error Resume Next
    rtbMain.SelAlignment = 5
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.SelTabs(4) = 5
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    Log rtbMain.SelTabs(4)
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.SelTabCount = 3
    Log "tabs " & rtbMain.SelTabCount & " " & ShowNull(rtbMain.SelTabs(0)) & " " & ShowNull(rtbMain.SelTabs(1)) & " " & ShowNull(rtbMain.SelTabs(2))
End Sub

Private Sub TestFind()
    rtbMain.Text = "One two" & vbCrLf & "three Two twofold" & vbCrLf & "two"
    Log "find " & rtbMain.Find("two")
    ShowText "found"
    Log "find " & rtbMain.Find("two")
    ShowText "again"
    Log "find " & rtbMain.Find("two", rtbMain.SelStart + 1)
    ShowText "next"
    Log "find " & rtbMain.Find("Two", 0, , rtfMatchCase)
    ShowText "case"
    Log "find " & rtbMain.Find("two", 12, , rtfWholeWord Or rtfMatchCase)
    ShowText "word"
    Log "find " & rtbMain.Find("two", 0, 5)
    ShowText "end"
    Log "find " & rtbMain.Find("three", 0, , rtfNoHighlight)
    ShowText "hidden"
    Log "find " & rtbMain.Find("nothing", 0)
    ShowText "nothing"
    rtbMain.SelStart = 9
    rtbMain.SelLength = 9
    Log "find " & rtbMain.Find("two")
    ShowText "in the selection"
    rtbMain.SelStart = 20
    Log "find " & rtbMain.Find("two")
    ShowText "from the caret"
    rtbMain.SelStart = 20
    Log "find " & rtbMain.Find("one")
    ShowText "before the caret"
    Log "find " & rtbMain.Find("two", 28, 6)
    ShowText "backwards"
    Log "find " & rtbMain.Find("wo" & vbCrLf & "th", 0)
    Log "find " & rtbMain.Find("", 0)
    rtbMain.SelStart = 9
    rtbMain.Span "ehrt"
    ShowText "span"
    rtbMain.SelStart = 9
    rtbMain.Span " ", , True
    ShowText "span until"
    rtbMain.SelStart = 14
    rtbMain.Span " ", False, True
    ShowText "span back"
    rtbMain.SelStart = 0
    rtbMain.UpTo "w"
    ShowText "up to"
    rtbMain.UpTo "e", False
    ShowText "up to back"
    rtbMain.UpTo "#"
    ShowText "up to nothing"
End Sub

Private Sub TestFiles()
    Dim sFile           As String
    Dim nFile           As Integer
    Dim sText           As String

    sFile = App.Path & "\test.rtf"
    rtbMain.Text = "to a file" & vbCrLf & "second"
    rtbMain.SelStart = 3
    rtbMain.SelLength = 1
    rtbMain.SelBold = True
    rtbMain.SaveFile sFile
    Log "file name [" & rtbMain.FileName & "]"
    rtbMain.Text = ""
    rtbMain.LoadFile sFile
    ShowText "loaded"
    Log "file name [" & Replace(rtbMain.FileName, App.Path, "") & "]"
    rtbMain.SelStart = 3
    rtbMain.SelLength = 1
    Log "bold " & rtbMain.SelBold
    rtbMain.SaveFile App.Path & "\test.txt", rtfText
    nFile = FreeFile
    Open App.Path & "\test.txt" For Binary As #nFile
    sText = Input$(LOF(nFile), #nFile)
    Close #nFile
    Log "text file [" & Shorten(sText) & "]"
    rtbMain.LoadFile App.Path & "\test.txt", rtfText
    ShowText "loaded text"
    rtbMain.LoadFile App.Path & "\test.txt"
    ShowText "guessed"
    On Error Resume Next
    rtbMain.LoadFile App.Path & "\test.txt", rtfRTF
    ShowText "wrong kind"
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.LoadFile App.Path & "\nofile.rtf"
    Log "error " & Err.Number & " " & Err.Description
    ShowText "no file"
    Err.Clear
    rtbMain.SaveFile App.Path & "\nofolder\a.rtf"
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.FileName = sFile
    ShowText "file name"
    rtbMain.FileName = ""
    ShowText "no file name"
    Kill sFile
    Kill App.Path & "\test.txt"
End Sub

Private Sub TestRtf()
    Dim sAll            As String
    Dim sPart           As String

    rtbMain.TextRTF = "{\rtf1\ansi{\fonttbl{\f0 Arial;}}\f0\fs24 big \b bold\b0\par second}"
    ShowText "rtf"
    rtbMain.SelStart = 4
    rtbMain.SelLength = 4
    ShowFormat "part"
    sPart = rtbMain.SelRTF
    sAll = rtbMain.TextRTF
    Log "starts " & Left$(sAll, 6) & " " & Left$(sPart, 6) & " " & (Len(sAll) > Len(sPart)) & " " & (InStr(sPart, "big") > 0)
    rtbMain.SelStart = 0
    rtbMain.SelRTF = sPart
    ShowText "inserted"
    rtbMain.SelStart = 0
    rtbMain.SelLength = 4
    ShowFormat "inserted"
    rtbMain.TextRTF = "not rtf"
    ShowText "not rtf"
    rtbMain.SelStart = 0
    rtbMain.SelRTF = "+"
    ShowText "text as rtf"
    rtbMain.TextRTF = sAll
    ShowText "again"
    rtbMain.TextRTF = ""
    ShowText "empty"
    rtbOther.TextRTF = sAll
    rtbOther.Text = rtbOther.Text & "x"
    Log Shorten(rtbOther.Text) & " " & ShowNull(rtbOther.SelBold)
End Sub

Private Sub TestOther()
    rtbMain.Text = "1234567890"
    rtbMain.MaxLength = 5
    ShowText "limited"
    rtbMain.Text = "1234567890"
    ShowText "limited text"
    rtbMain.SelStart = 0
    rtbMain.MaxLength = 0
    rtbMain.Text = "abc"
    rtbMain.Locked = True
    rtbMain.SetFocus
    SendMessage rtbMain.hWnd, &H102, 88, 0
    ShowText "locked"
    rtbMain.SelText = "new"
    ShowText "locked, by the program"
    rtbMain.Locked = False
    rtbMain.Font.Name = "Arial"
    rtbMain.Font.Size = 12
    ShowFormat "font"
    Set rtbMain.Font = Font
    ShowFormat "font of the form"
    rtbMain.Font.Bold = True
    ShowFormat "bold font"
    rtbMain.Text = "after"
    ShowFormat "text after it"
    rtbMain.BackColor = vbYellow
    rtbMain.RightMargin = 3000
    Log "margin " & rtbMain.RightMargin & " " & Hex$(rtbMain.BackColor) & " " & rtbMain.Enabled
    rtbMain.SelStart = 0
    rtbMain.SelLength = 2
    rtbMain.SelProtected = True
    rtbMain.SelText = "x"
    ShowText "protected"
    Log Mid$(rtbMain, 1, 3)
    On Error Resume Next
    rtbMain.ScrollBars = rtfVertical
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.MultiLine = False
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
    rtbMain.SelStart = -1
    Log "error " & Err.Number & " " & Err.Description
    Err.Clear
End Sub

Private Sub rtbMain_Change()
    Log "  change"
End Sub

Private Sub rtbMain_SelChange()
    If Not m_bQuiet Then
        Log "  selchange " & rtbMain.SelStart & " " & rtbMain.SelLength
    End If
End Sub

Private Sub rtbMain_KeyPress(KeyAscii As Integer)
    Log "  key " & KeyAscii
End Sub

Private Sub rtbMain_GotFocus()
    Log "  focus"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "unload"
End Sub