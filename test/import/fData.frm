VERSION 5.00
Begin VB.Form fData 
   Caption         =   "T"
   ClientHeight    =   2000
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4000
   ScaleHeight     =   2000
   ScaleWidth      =   4000
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   100
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "People"
      Top             =   1500
      Width           =   3000
   End
   Begin VB.TextBox Text1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   100
      TabIndex        =   0
      Top             =   100
      Width           =   900
   End
   Begin VB.TextBox Text2 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   1033
         SubFormatType   =   1
      EndProperty
      DataField       =   "Age"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   100
      TabIndex        =   1
      Top             =   500
      Width           =   900
   End
   Begin VB.CheckBox Check1 
      DataField       =   "Active"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   1100
      TabIndex        =   2
      Top             =   500
      Width           =   900
   End
   Begin VB.Label Label1 
      DataField       =   "Name"
      DataSource      =   "Data1"
      Height          =   300
      Left            =   1100
      TabIndex        =   3
      Top             =   100
      Width           =   900
   End
End
Attribute VB_Name = "fData"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private m_lDone As Long

Private Sub Data1_Reposition()
    Log "reposition"
End Sub

Private Sub Data1_Validate(Action As Integer, Save As Integer)
    Log "validate " & Action & " " & Save
End Sub

Private Sub Form_Load()
    Data1.DatabaseName = MakeDatabase()
    Log "load " & Text1.DataField & " " & (Text1.DataSource Is Nothing)
End Sub

Private Sub Note(s As String)
    Log s & ": " & Text1.Text & "|" & Text2.Text & "|" & Check1.Value & "|" & Label1.Caption & "|" & Text1.DataChanged
End Sub

Private Sub Form_Activate()
    If m_lDone > 0 Then Exit Sub
    m_lDone = 1
    On Error GoTo EH
    Note "first"
    Log Data1.Recordset.RecordCount & " " & TypeName(Data1.Recordset) & " " & Data1.Recordset.Fields.Count
    Data1.Recordset.MoveNext
    Note "next"
    Data1.Recordset.FindFirst "Name = 'Cid'"
    Note "find"
    Text1.Text = "Cyd"
    Log "changed " & Text1.DataChanged
    Text1.SetFocus
    Text2.SetFocus
    Data1.Recordset.MoveFirst
    Note "back"
    Data1.Recordset.MoveLast
    Note "last"
    Data1.Recordset.AddNew
    Note "new"
    Data1.Recordset.CancelUpdate
    Data1.RecordSource = "Select * From People Where Age > 25 Order By Name"
    Data1.Refresh
    Note "query"
    Data1.Recordset.MoveNext
    Data1.Recordset.MoveNext
    Data1.Recordset.MoveNext
    Log Data1.Recordset.EOF
    Unload Me
    Exit Sub
EH:
    Log "error " & Err.Number & " " & Err.Description
    Unload Me
End Sub