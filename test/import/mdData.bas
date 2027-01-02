Attribute VB_Name = "mdData"
'--- a database with one table, in the format that the data control of VB6 can open
Option Explicit

Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long

Private Const STR_LOCALE                As String = ";LANGID=0x0409;CP=1252;COUNTRY=0"
Private Const LNG_VERSION_30            As Long = 32

Public Function MakeDatabase() As String
    Dim oDatabase       As Object

    MakeDatabase = Environ$("TEMP") & "\veb-data-" & App.ThreadID & ".mdb"
    If GetFileAttributes(MakeDatabase) <> -1 Then
        Kill MakeDatabase
    End If
    Set oDatabase = CreateObject("DAO.DBEngine.36").CreateDatabase(MakeDatabase, STR_LOCALE, LNG_VERSION_30)
    oDatabase.Execute "Create Table People (Id Counter Primary Key, Name Text(30), Age Double, Active YesNo)"
    oDatabase.Execute "Insert Into People (Name, Age, Active) Values ('Ann', 30.5, True)"
    oDatabase.Execute "Insert Into People (Name, Age, Active) Values ('Bob', 20, False)"
    oDatabase.Execute "Insert Into People (Name, Active) Values ('Cid', True)"
    oDatabase.Close
End Function