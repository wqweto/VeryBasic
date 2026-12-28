VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form fDates 
   Caption         =   "Dates"
   ClientHeight    =   6500
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6500
   ScaleWidth      =   7000
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtBuddy 
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Text            =   "7"
      Top             =   120
      Width           =   855
   End
   Begin MSComCtl2.UpDown updMain 
      Height          =   285
      Left            =   976
      TabIndex        =   1
      Top             =   120
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   503
      _Version        =   393216
      Value           =   5
      BuddyControl    =   "txtBuddy"
      BuddyDispid     =   196609
      OrigLeft        =   1200
      OrigTop         =   120
      OrigRight       =   1440
      OrigBottom      =   405
      Max             =   20
      Min             =   -5
      SyncBuddy       =   -1  'True
      BuddyProperty   =   65547
      Enabled         =   -1  'True
   End
   Begin VB.TextBox txtOther 
      Height          =   285
      Left            =   2400
      TabIndex        =   2
      Text            =   "other"
      Top             =   120
      Width           =   855
   End
   Begin MSComCtl2.UpDown updOther 
      Height          =   495
      Left            =   4200
      TabIndex        =   3
      Top             =   120
      Width           =   240
      _ExtentX        =   423
      _ExtentY        =   873
      _Version        =   393216
      Enabled         =   -1  'True
   End
   Begin MSComCtl2.DTPicker dtpMain 
      Height          =   315
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      Format          =   19595265
      CurrentDate     =   38152.5
   End
   Begin MSComCtl2.DTPicker dtpOther 
      Height          =   315
      Left            =   2400
      TabIndex        =   5
      Top             =   720
      Width           =   2055
      _ExtentX        =   3625
      _ExtentY        =   556
      _Version        =   393216
      CheckBox        =   -1  'True
      CustomFormat    =   "yyyy-MM-dd XX"
      Format          =   19595267
      CurrentDate     =   39091
      MaxDate         =   73050
      MinDate         =   36526
   End
   Begin MSComCtl2.MonthView mvwMain 
      Height          =   2370
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   19202050
      CurrentDate     =   37547
   End
   Begin MSComCtl2.FlatScrollBar fsbMain 
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   4800
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
      Arrows          =   65536
      LargeChange     =   10
      Max             =   100
      Orientation     =   1245185
      SmallChange     =   2
   End
   Begin MSComCtl2.Animation aniMain 
      Height          =   495
      Left            =   120
      TabIndex        =   8
      Top             =   5400
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   873
      _Version        =   393216
      FullWidth       =   49
      FullHeight      =   33
   End
   Begin VB.Timer tmrRun 
      Interval        =   50
      Left            =   6000
      Top             =   5400
   End
End
Attribute VB_Name = "fDates"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private m_lSection          As Long
Private m_bCancel           As Boolean

Private Sub ShowError(ByVal sWhat As String)
    If Err.Number <> 0 Then
        Log sWhat & ": error " & Err.Number & " " & Err.Description
        Err.Clear
    Else
        Log sWhat & ": no error"
    End If
End Sub

Private Function ShowDate(ByVal vValue As Variant) As String
    If IsNull(vValue) Then
        ShowDate = "Null"
    Else
        ShowDate = TypeName(vValue) & " " & Format$(vValue, "yyyy\-mm\-dd hh\:nn\:ss")
    End If
End Function

Private Function ShowNumber(ByVal vValue As Variant) As String
    If IsNull(vValue) Then
        ShowNumber = "Null"
    Else
        ShowNumber = TypeName(vValue) & " " & vValue
    End If
End Function

Private Sub Click(ByVal hWnd As Long, ByVal lX As Long, ByVal lY As Long)
    SendMessage hWnd, &H201, 1, lX + lY * &H10000
    SendMessage hWnd, &H202, 0, lX + lY * &H10000
End Sub

Private Sub Form_Load()
    With updOther
        Log "updown " & .Value & " " & .Min & " " & .Max & " " & .Increment & " " & .Wrap & " " & .SyncBuddy & " " & .AutoBuddy & " " & .Alignment & " " & .Orientation & " " & .Enabled & " [" & TypeName(.BuddyControl) & "] [" & TypeName(.BuddyProperty) & " " & .BuddyProperty & "]"
    End With
    With updMain
        Log "updown " & .Value & " " & .Min & " " & .Max & " " & .SyncBuddy & " " & .AutoBuddy & " [" & TypeName(.BuddyControl) & "] " & .Left & " " & .Top & " " & .Width & " " & .Height & " " & txtBuddy.Width & " " & txtBuddy.Text
    End With
    With dtpMain
        Log "picker " & ShowDate(.Value) & " " & .Format & " " & .CheckBox & " " & .UpDown & " [" & .CustomFormat & "] " & ShowDate(.MinDate) & " " & ShowDate(.MaxDate) & " " & .Enabled
        Log "  " & ShowNumber(.Day) & " " & ShowNumber(.Month) & " " & ShowNumber(.Year) & " " & ShowNumber(.DayOfWeek) & " " & ShowNumber(.Hour) & " " & ShowNumber(.Minute) & " " & ShowNumber(.Second)
        Log "  " & Hex$(.CalendarBackColor) & " " & Hex$(.CalendarForeColor) & " " & Hex$(.CalendarTitleBackColor) & " " & Hex$(.CalendarTitleForeColor) & " " & Hex$(.CalendarTrailingForeColor)
    End With
    With dtpOther
        Log "picker " & ShowDate(.Value) & " " & .Format & " " & .CheckBox & " " & .UpDown & " [" & .CustomFormat & "] " & ShowDate(.MinDate) & " " & ShowDate(.MaxDate)
        Log "  " & ShowNumber(.Day)
    End With
    With mvwMain
        Log "month " & ShowDate(.Value) & " " & .StartOfWeek & " " & .MultiSelect & " " & .MaxSelCount & " " & .MonthColumns & " " & .MonthRows & " " & .ScrollRate & " " & .ShowToday & " " & .ShowWeekNumbers & " " & .Appearance & " " & .BorderStyle & " " & ShowDate(.MinDate) & " " & ShowDate(.MaxDate)
        Log "  " & Hex$(.BackColor) & " " & Hex$(.ForeColor) & " " & Hex$(.MonthBackColor) & " " & Hex$(.TitleBackColor) & " " & Hex$(.TitleForeColor) & " " & Hex$(.TrailingForeColor)
        Log "  " & ShowNumber(.Day) & " " & ShowNumber(.Month) & " " & ShowNumber(.Year) & " " & ShowNumber(.DayOfWeek) & " " & ShowNumber(.Week) & " " & ShowDate(.SelStart) & " " & ShowDate(.SelEnd)
    End With
    With fsbMain
        Log "bar " & ShowNumber(.Value) & " " & .Min & " " & .Max & " " & .SmallChange & " " & .LargeChange & " " & .Orientation & " " & .Arrows & " " & .Appearance
    End With
    Log "animation " & aniMain.AutoPlay & " " & aniMain.Center & " " & aniMain.BackStyle & " " & Hex$(aniMain.BackColor) & " " & aniMain.Enabled
End Sub

Private Sub tmrRun_Timer()
    tmrRun.Enabled = False
    m_lSection = m_lSection + 1
    Log "=== " & m_lSection
    On Error Resume Next
    Select Case m_lSection
    Case 1
        TestUpDown
    Case 2
        TestBuddy
    Case 3
        TestPicker
    Case 4
        TestMonth
    Case 5
        TestSelection
    Case 6
        TestBar
    Case 7
        TestAnimation
    Case Else
        Unload Me
        Exit Sub
    End Select
    If Err.Number <> 0 Then
        Log "error " & Err.Number & " " & Err.Description
    End If
    tmrRun.Enabled = True
End Sub

Private Sub TestUpDown()
    On Error Resume Next
    Log "start " & updMain.Value & " " & txtBuddy.Text
    updMain.Value = 9
    Log "value " & updMain.Value & " " & txtBuddy.Text
    updMain.Value = 9
    Click updMain.hWnd, 5, 2
    Log "up " & updMain.Value & " " & txtBuddy.Text
    Click updMain.hWnd, 5, 15
    Click updMain.hWnd, 5, 15
    Log "down " & updMain.Value & " " & txtBuddy.Text
    updMain.Value = 50
    ShowError "too large"
    Log "value " & updMain.Value & " " & txtBuddy.Text
    updMain.Value = -50
    ShowError "too small"
    updMain.Value = 20
    Click updMain.hWnd, 5, 2
    Log "at the end " & updMain.Value
    updMain.Wrap = True
    Click updMain.hWnd, 5, 2
    Log "wrap " & updMain.Value & " " & txtBuddy.Text
    updMain.Increment = 4
    updMain.Value = 4
    Click updMain.hWnd, 5, 2
    Log "by 4 " & updMain.Value & " " & txtBuddy.Text
    updMain.Increment = 0
    ShowError "increment 0"
    updMain.Increment = -1
    ShowError "increment -1"
    Log "increment " & updMain.Increment
    updMain.Wrap = False
    updMain.Increment = 1
    txtBuddy.Text = "12"
    Log "text " & updMain.Value
    Click updMain.hWnd, 5, 2
    Log "after a text " & updMain.Value & " " & txtBuddy.Text
    txtBuddy.Text = "abc"
    Click updMain.hWnd, 5, 2
    Log "after letters " & updMain.Value & " " & txtBuddy.Text
    updMain.Max = 3
    ShowError "less max"
    Log "less max " & updMain.Value & " " & updMain.Max & " " & txtBuddy.Text
    updMain.Min = 10
    ShowError "min over max"
    updMain.Value = 5
    ShowError "value between"
    Click updMain.hWnd, 5, 2
    Log "turned " & updMain.Min & " " & updMain.Max & " " & updMain.Value & " " & txtBuddy.Text
    updMain.Orientation = cc2OrientationHorizontal
    Log "horizontal " & updMain.Orientation & " " & updMain.Left & " " & updMain.Width & " " & updMain.Height
    Click updMain.hWnd, 3, 5
    Log "left " & updMain.Value
End Sub

'--- in pixels, one of them is lost sometimes
Private Function ShowPlace() As String
    ShowPlace = Round((updOther.Left - txtOther.Left) / 150) & " " & Round(txtOther.Width / 150) & " " & Round((updOther.Top - txtOther.Top) / 150) & " " & Round((updOther.Height - txtOther.Height) / 150)
End Function

Private Sub TestBuddy()
    On Error Resume Next
    updOther.Value = 3
    Log "alone " & updOther.Value
    Click updOther.hWnd, 5, 2
    Log "alone " & updOther.Value
    updOther.SyncBuddy = True
    ShowError "sync without buddy"
    updOther.BuddyControl = "nothing"
    ShowError "no such buddy"
    updOther.BuddyControl = "txtOther"
    ShowError "buddy"
    Log "buddy " & TypeName(updOther.BuddyControl) & " " & updOther.BuddyControl & " " & ShowPlace() & " [" & TypeName(updOther.BuddyProperty) & " " & updOther.BuddyProperty & "] " & updOther.SyncBuddy
    updOther.SyncBuddy = True
    ShowError "sync"
    Log "sync " & updOther.SyncBuddy & " " & txtOther.Text & " [" & updOther.BuddyProperty & "]"
    Click updOther.hWnd, 5, 2
    Log "sync " & updOther.Value & " " & txtOther.Text
    updOther.BuddyProperty = "Left"
    ShowError "property"
    updOther.BuddyProperty = "Nothing"
    ShowError "no such property"
    updOther.BuddyProperty = "Text"
    updOther.Alignment = cc2AlignmentLeft
    Log "left " & ShowPlace()
    updOther.Alignment = cc2AlignmentRight
    Log "right " & ShowPlace()
    Set updOther.BuddyControl = txtBuddy
    ShowError "object"
    Log "object " & updOther.BuddyControl & " " & Round((updOther.Height - txtBuddy.Height) / 150)
    updOther.AutoBuddy = True
    ShowError "auto"
    Log "auto " & updOther.AutoBuddy & " " & updOther.BuddyControl
End Sub

Private Sub TestPicker()
    On Error Resume Next
    dtpMain.Value = #2/29/2004#
    Log "date " & ShowDate(dtpMain.Value)
    dtpMain.Value = #2/29/2004#
    dtpMain.Value = #2/28/2004 11:22:33 PM#
    Log "time " & ShowDate(dtpMain.Value) & " " & ShowNumber(dtpMain.Hour) & " " & ShowNumber(dtpMain.Minute) & " " & ShowNumber(dtpMain.Second)
    dtpMain.Value = Null
    ShowError "null"
    dtpMain.Value = "15"
    ShowError "text"
    dtpMain.Value = "x"
    ShowError "no date"
    Log ShowDate(dtpMain.Value)
    dtpMain.Value = #5/31/2004#
    dtpMain.Month = 2
    ShowError "month"
    Log ShowDate(dtpMain.Value)
    dtpMain.Day = 7
    dtpMain.Year = 2010
    dtpMain.Hour = 5
    dtpMain.Minute = 6
    dtpMain.Second = 7
    Log ShowDate(dtpMain.Value) & " " & ShowNumber(dtpMain.DayOfWeek)
    dtpMain.DayOfWeek = 2
    ShowError "day of week"
    Log ShowDate(dtpMain.Value)
    dtpMain.Day = 40
    ShowError "day 40"
    dtpMain.Month = 13
    ShowError "month 13"
    dtpMain.Hour = 24
    ShowError "hour 24"
    dtpOther.Value = #1/1/1990#
    ShowError "before min"
    dtpOther.Value = Null
    ShowError "null"
    Log ShowDate(dtpOther.Value) & " " & ShowNumber(dtpOther.Month) & " " & ShowNumber(dtpOther.Hour) & " " & ShowNumber(dtpOther.DayOfWeek)
    dtpOther.Value = #3/4/2005#
    Log ShowDate(dtpOther.Value)
    dtpOther.MinDate = #1/1/2006#
    ShowError "min over the value"
    Log ShowDate(dtpOther.Value) & " " & ShowDate(dtpOther.MinDate)
    dtpOther.MaxDate = #1/1/2001#
    ShowError "max under min"
    Log ShowDate(dtpOther.MaxDate)
    dtpMain.CheckBox = True
    Log "check box " & ShowDate(dtpMain.Value)
    dtpMain.Value = Null
    dtpMain.CheckBox = False
    Log "no check box " & ShowDate(dtpMain.Value)
    dtpMain.Value = #6/15/2004 10:00:00 AM#
    dtpMain.UpDown = True
    dtpMain.Format = dtpTime
    Log "up down " & ShowDate(dtpMain.Value) & " " & dtpMain.UpDown & " " & dtpMain.Format
    dtpMain.UpDown = False
    dtpMain.Format = dtpCustom
    dtpMain.CustomFormat = "yyyy.MM.dd"
    dtpMain.SetFocus
    SendMessage dtpMain.hWnd, &H100, 38, &H1480001
    SendMessage dtpMain.hWnd, &H101, 38, &HC1480001
    Log "key " & ShowDate(dtpMain.Value)
    dtpOther.CustomFormat = "XXX dd X"
    SendMessage dtpOther.hWnd, &HF, 0, 0
    dtpMain = #1/2/2003#
    Log "default " & ShowDate(dtpMain)
End Sub

Private Sub TestMonth()
    On Error Resume Next
    Log "place " & mvwMain.Left & " " & mvwMain.Top
    mvwMain.Value = #2/29/2004#
    Log ShowDate(mvwMain.Value) & " " & mvwMain.Week & " " & mvwMain.DayOfWeek
    mvwMain.Value = #2/29/2004#
    mvwMain.Value = #2/28/2004 1:00:00 PM#
    Log ShowDate(mvwMain.Value) & " " & mvwMain.Week
    mvwMain.Month = 1
    mvwMain.Day = 31
    mvwMain.Month = 2
    ShowError "31 February"
    Log ShowDate(mvwMain.Value)
    mvwMain.Year = 2001
    Log ShowDate(mvwMain.Value)
    mvwMain.DayOfWeek = mvwSunday
    ShowError "day of week"
    Log ShowDate(mvwMain.Value)
    mvwMain.Week = 10
    ShowError "week"
    Log ShowDate(mvwMain.Value) & " " & mvwMain.Week
    mvwMain.Day = 40
    ShowError "day 40"
    mvwMain.Week = 60
    ShowError "week 60"
    mvwMain.MinDate = #1/1/2001#
    mvwMain.MaxDate = #12/31/2001#
    mvwMain.Value = #1/1/1999#
    ShowError "before min"
    mvwMain.Value = #1/1/2010#
    ShowError "after max"
    mvwMain.MinDate = #1/1/2002#
    ShowError "min over max"
    mvwMain.MinDate = #6/1/2001#
    ShowError "min over the value"
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.MinDate) & " " & ShowDate(mvwMain.MaxDate)
    mvwMain.Value = #7/15/2001#
    Log "visible " & Format$(mvwMain.VisibleDays(1), "yyyy\-mm\-dd") & " " & Format$(mvwMain.VisibleDays(42), "yyyy\-mm\-dd")
    Log "visible " & ShowDate(mvwMain.VisibleDays(0))
    ShowError "visible 0"
    Log "visible " & ShowDate(mvwMain.VisibleDays(43))
    ShowError "visible 43"
    mvwMain.DayBold(#7/20/2001#) = True
    ShowError "bold"
    Log "bold " & mvwMain.DayBold(#7/20/2001#) & " " & mvwMain.DayBold(#7/21/2001#)
    mvwMain.Value = #8/15/2001#
    mvwMain.Value = #7/15/2001#
    Log "bold after moving " & mvwMain.DayBold(#7/20/2001#)
    m_bCancel = True
    mvwMain.Value = #7/16/2001#
    Log "canceled " & ShowDate(mvwMain.Value)
    m_bCancel = False
    mvwMain.SetFocus
    SendMessage mvwMain.hWnd, &H100, 39, &H14D0001
    Log "key " & ShowDate(mvwMain.Value)
    mvwMain = #9/9/2001#
    Log "default " & ShowDate(mvwMain)
    mvwMain.ShowToday = False
    mvwMain.ShowWeekNumbers = True
    mvwMain.StartOfWeek = mvwMonday
    mvwMain.StartOfWeek = 9
    ShowError "start of week 9"
    mvwMain.MonthColumns = 2
    ShowError "columns"
    Log "columns " & mvwMain.MonthColumns & " " & mvwMain.MonthRows
    mvwMain.MonthColumns = 13
    ShowError "columns 13"
    mvwMain.MonthColumns = 1
    mvwMain.ScrollRate = 3
    Log "rate " & mvwMain.ScrollRate
End Sub

Private Sub TestSelection()
    On Error Resume Next
    mvwMain.Value = #7/15/2001#
    mvwMain.SelStart = #7/10/2001#
    ShowError "sel start"
    mvwMain.MaxSelCount = 10
    ShowError "max count"
    mvwMain.MultiSelect = True
    ShowError "multi"
    Log "multi " & mvwMain.MultiSelect & " " & mvwMain.MaxSelCount & " " & ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.MaxSelCount = 5
    ShowError "max count"
    mvwMain.SelStart = #7/10/2001#
    ShowError "sel start"
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.SelEnd = #7/12/2001#
    ShowError "sel end"
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.SelEnd = #7/22/2001#
    ShowError "sel end too far"
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.SelEnd = #7/2/2001#
    ShowError "sel end before"
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.SelStart = #7/29/2001#
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.Value = #7/19/2001#
    Log ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelStart) & " " & ShowDate(mvwMain.SelEnd)
    mvwMain.Day = 3
    ShowError "day"
    mvwMain.Month = 8
    ShowError "month"
    mvwMain.Year = 2001
    ShowError "year"
    mvwMain.DayOfWeek = 2
    ShowError "day of week"
    mvwMain.Week = 30
    ShowError "week"
    mvwMain.MultiSelect = False
    ShowError "single"
    Log mvwMain.MaxSelCount & " " & ShowDate(mvwMain.Value) & " " & ShowDate(mvwMain.SelEnd)
End Sub

Private Sub TestBar()
    On Error Resume Next
    fsbMain.Value = 30
    fsbMain.Value = 30
    Log "value " & fsbMain.Value
    fsbMain.Value = 200
    ShowError "too large"
    fsbMain.Value = -1
    ShowError "too small"
    Log "value " & fsbMain.Value
    fsbMain.Max = 20
    ShowError "less max"
    Log "less max " & fsbMain.Value & " " & fsbMain.Max
    fsbMain.Min = 25
    ShowError "min over max"
    Log "turned " & fsbMain.Value & " " & fsbMain.Min & " " & fsbMain.Max
    fsbMain.Min = 0
    fsbMain.Max = 100
    fsbMain.SmallChange = 0
    ShowError "small 0"
    fsbMain.LargeChange = 0
    ShowError "large 0"
    fsbMain.LargeChange = 5
    fsbMain.Orientation = cc2OrientationVertical
    ShowError "vertical"
    Log "vertical " & fsbMain.Orientation & " " & fsbMain.Left & " " & fsbMain.Top & " " & fsbMain.Width & " " & fsbMain.Height
    fsbMain.Orientation = cc2OrientationHorizontal
    fsbMain.Appearance = fsbTrack3D
    fsbMain.Arrows = cc2LeftUp
    Log "arrows " & fsbMain.Arrows & " " & fsbMain.Appearance
    fsbMain = 8
    Log "default " & fsbMain
End Sub

Private Sub TestAnimation()
    Dim nFile           As Integer

    nFile = FreeFile
    Open App.Path & "\text.avi" For Output As #nFile
    Print #nFile, "This is not a video"
    Close #nFile
    On Error Resume Next
    aniMain.Open App.Path & "\nofile.avi"
    ShowError "no file"
    aniMain.Open App.Path & "\text.avi"
    ShowError "no video"
    Kill App.Path & "\text.avi"
    aniMain.Play
    ShowError "play"
    aniMain.Stop
    ShowError "stop"
    aniMain.Close
    ShowError "close"
    aniMain.AutoPlay = True
    ShowError "auto"
    aniMain.Stop
    ShowError "stop"
    aniMain.AutoPlay = False
    aniMain.Center = True
    aniMain.BackStyle = cc2BackstyleOpaque
    Log "animation " & aniMain.Center & " " & aniMain.BackStyle
End Sub

Private Sub updMain_Change()
    Log "  main change " & updMain.Value & " " & txtBuddy.Text
End Sub

Private Sub updMain_UpClick()
    Log "  main up " & updMain.Value & " " & txtBuddy.Text
End Sub

Private Sub updMain_DownClick()
    Log "  main down " & updMain.Value & " " & txtBuddy.Text
End Sub

Private Sub updOther_Change()
    Log "  other change " & updOther.Value
End Sub

Private Sub updOther_UpClick()
    Log "  other up " & updOther.Value
End Sub

Private Sub txtBuddy_Change()
    Log "  buddy " & txtBuddy.Text
End Sub

Private Sub dtpMain_Change()
    Log "  picker change " & ShowDate(dtpMain.Value)
End Sub

Private Sub dtpMain_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "  picker key " & KeyCode
End Sub

Private Sub dtpOther_Change()
    Log "  other picker change " & ShowDate(dtpOther.Value)
End Sub

Private Sub dtpOther_Format(ByVal CallbackField As String, FormattedString As String)
    FormattedString = "<" & CallbackField & ">"
End Sub

Private Sub dtpOther_FormatSize(ByVal CallbackField As String, Size As Integer)
    Size = 8
End Sub

Private Sub mvwMain_SelChange(ByVal StartDate As Date, ByVal EndDate As Date, Cancel As Boolean)
    Log "  sel change " & ShowDate(StartDate) & " " & ShowDate(EndDate) & " " & Cancel
    Cancel = m_bCancel
End Sub

Private Sub mvwMain_DateClick(ByVal DateClicked As Date)
    Log "  date click " & ShowDate(DateClicked)
End Sub

Private Sub mvwMain_GetDayBold(ByVal StartDate As Date, ByVal Count As Integer, State() As Boolean)
    Log "  get bold " & ShowDate(StartDate) & " " & Count & " " & LBound(State) & " " & UBound(State)
End Sub

Private Sub mvwMain_KeyDown(KeyCode As Integer, Shift As Integer)
    Log "  month key " & KeyCode
End Sub

Private Sub fsbMain_Change()
    Log "  bar change " & fsbMain.Value
End Sub

Private Sub fsbMain_Scroll()
    Log "  bar scroll " & fsbMain.Value
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Log "unload"
End Sub
