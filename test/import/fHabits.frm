VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form fHabits 
   Caption         =   "Habits"
   ClientHeight    =   2400
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   3600
   LinkTopic       =   "Form1"
   ScaleHeight     =   2400
   ScaleWidth      =   3600
   Begin HabitsTest.ucHabit ucHabit1 
      Height          =   300
      Left            =   1800
      TabIndex        =   3
      Top             =   120
      Width           =   900
      _ExtentX        =   1588
      _ExtentY        =   529
      Ratio           =   2,5
   End
   Begin MSComctlLib.ListView lvwItems 
      Height          =   900
      Left            =   120
      TabIndex        =   2
      Top             =   960
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   1588
      Icons           =   "imlOfAnotherForm"
      _Version        =   393217
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.Label labItem 
      Caption         =   "one"
      Height          =   200
      Index           =   1
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   900
   End
   Begin VB.Label labItem 
      Caption         =   "two"
      Height          =   200
      Index           =   2
      Left            =   120
      TabIndex        =   1
      Top             =   480
      Width           =   900
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu Hide 
         Caption         =   "&Hide"
      End
   End
End
Attribute VB_Name = "fHabits"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'--- names that VB6 does not have in a form, and variables without a declaration
Private Sub Form_Load()
    Dim oForm           As Form
    Dim oHabits         As fHabits

    For Index = 1 To 2
        sNames = sNames & labItem(Index).Caption & " "
    Next
    mdLog.Log sNames & VarType(Index)
    With labItem
        mdLog.Log .Count & " " & .Item(2).Caption & " " & .UBound
    End With
    mdLog.Log "ratio " & CLng(ucHabit1.Ratio * 10) & " " & ucHabit1.Text
    mdLog.Log "controls " & (Count = Controls.Count)
    '--- a form with its own class comes out of a variable for all forms
    Set oForm = Me
    Set oHabits = oForm
    mdLog.Log oHabits.labItem(1).Caption & " " & (oHabits Is Me) & " " & (TypeOf oForm Is MDIForm)
    '--- the menu has the name of a method
    Visible = True
    mdLog.Log "visible " & Me.Visible
    fHabits.Hide
    mdLog.Log "hidden " & Me.Visible
    Unload Me
End Sub

'--- it is never called
Private Sub ChangeClock()
    Date = "2001-01-01"
    Time = "12:00"
End Sub
