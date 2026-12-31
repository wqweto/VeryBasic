Attribute VB_Name = "mdValues"
Option Explicit
Sub Main()
    fValues.Show
    DoEvents
    fValues.Start
    DoEvents
    Unload fValues
    Set fValues = Nothing
    Log "end"
End Sub
