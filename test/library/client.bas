Attribute VB_Name = "mdClient"
'--- uses the DLL of shop.veb early bound and late bound
Option Explicit
DefObj A-Z

Private Declare Function GetStdHandle Lib "kernel32" (ByVal nStdHandle As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, ByVal lpBuffer As String, ByVal nNumberOfBytesToWrite As Long, lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal uExitCode As Long)

Private Sub Main()
    On Error GoTo EH
    pvTestEarly
    pvTestTypes
    pvTestErrors
    pvTestLate
    pvTestSecond
    pvTestInterfaces
    pvPrint "Done"
    Call ExitProcess(0)
EH:
    pvPrint "Error " & Err.Number & " " & Err.Source & " " & Err.Description
    Call ExitProcess(1)
End Sub

Private Sub pvPrint(sText As String)
    Dim lWritten        As Long

    Call WriteFile(GetStdHandle(-11), sText & vbCrLf, Len(sText) + 2, lWritten, 0)
End Sub

Private Sub pvTestEarly()
    Dim oBasket         As cBasket
    Dim oItem           As cItem

    Set oBasket = New cBasket
    oBasket.Add "tea"
    Set oItem = oBasket.Add("milk", 1.25, 7)
    oItem.Price = oItem.Price * 2
    Set oItem.Owner = oBasket
    pvPrint oItem.Name & " " & oItem.Price & " " & oItem.Tag & " " & (oItem.Owner Is oBasket)
    Set oItem.Tag = oItem
    pvPrint oItem.Tag.Name & " " & TypeName(oItem) & " " & TypeName(oBasket)
    oItem.Tag = Empty
    Set oItem.Owner = Nothing
    For Each oItem In oBasket
        pvPrint "each " & oItem.Name & " " & oItem.Tag
    Next
    pvPrint oBasket("milk").Name & oBasket(1).Price & " " & oBasket.Count
    oBasket.Mark(2) = 5
    oBasket.Mark(3) = oBasket.Mark(2) + 1
    pvPrint oBasket.Mark(2) & oBasket.Mark(3)
    pvPrint oBasket.GetText(1)
    pvPrint "alive " & oBasket.Items
    Set oBasket = Nothing
    Set oBasket = New cBasket
    pvPrint "alive " & oBasket.Items
    pvPrint oBasket.Path
End Sub

Private Sub pvTestTypes()
    Dim oBasket         As New cBasket
    Dim bFlag           As Boolean
    Dim bytSmall        As Byte
    Dim nShort          As Integer
    Dim lLong           As Long
    Dim sngSingle       As Single
    Dim dblDouble       As Double
    Dim cyMoney         As Currency
    Dim dDate           As Date
    Dim sText           As String
    Dim vAny            As Variant
    Dim oItem           As cItem
    Dim aNumbers()      As Long
    Dim aSorted()       As Long
    Dim cList           As Collection

    bytSmall = 254
    nShort = 1234
    lLong = -70000
    sngSingle = 1.5
    dblDouble = 1E+100
    cyMoney = 9.9999
    dDate = DateSerial(1999, 12, 31)
    sText = "text"
    vAny = 5#
    oBasket.Add "first"
    oBasket.Change bFlag, bytSmall, nShort, lLong, sngSingle, dblDouble, cyMoney, dDate, sText, vAny, oItem
    pvPrint oBasket.Join(bFlag, bytSmall, nShort, lLong, sngSingle, dblDouble, cyMoney, dDate, sText, vAny, oItem)
    ReDim aNumbers(0 To 4) As Long
    aNumbers(1) = 30
    aNumbers(2) = 10
    aNumbers(4) = 20
    aSorted = oBasket.Sort(aNumbers)
    pvPrint aSorted(0) & " " & aSorted(1) & " " & aSorted(2) & " " & UBound(aSorted) & " " & aNumbers(0)
    pvPrint oBasket.Sum() & " " & oBasket.Sum(1, 2.5, "3", lLong)
    Set cList = New Collection
    cList.Add 1
    pvPrint oBasket.Measure(cList, oItem) & cList.Count
End Sub

Private Sub pvTestErrors()
    Dim oBasket         As New cBasket

    On Error Resume Next
    oBasket.Fail 1234
    pvPrint Err.Number & " " & Err.Source & " " & Err.Description
    Err.Clear
    oBasket.Fail vbObjectError + 5
    pvPrint Err.Number & " " & Err.Description
    Err.Clear
    oBasket.Fail 0
    pvPrint Err.Number & " " & Err.Description
    Err.Clear
    pvPrint oBasket("missing").Name
    pvPrint Err.Number & " " & Err.Description
    Err.Clear
    CreateObject("shop.cItem").Name = "x"
    pvPrint "create " & Err.Number
End Sub

Private Sub pvTestLate()
    Dim oBasket         As Object
    Dim oItem           As Object
    Dim nShort          As Integer
    Dim aNumbers()      As Long
    Dim vElem           As Variant

    Set oBasket = CreateObject("shop.cBasket")
    Set oItem = oBasket.Add("late", vTag:="named")
    pvPrint oItem.Name & " " & oItem.Price & " " & oItem.Tag
    oItem.Name = "changed"
    For Each oItem In oBasket
        pvPrint "each " & oItem.Name
    Next
    oBasket.Mark(1) = 9
    pvPrint oBasket.Mark(1) & " " & oBasket(1).Name & " " & oBasket.Sum(1, 2)
    ReDim aNumbers(0 To 2) As Long
    aNumbers(2) = 8
    For Each vElem In oBasket.Sort(aNumbers)
        nShort = nShort * 10 + vElem
    Next
    pvPrint nShort & " " & aNumbers(0)
    On Error Resume Next
    oBasket.Fail 1234
    pvPrint Err.Number & " " & Err.Source & " " & Err.Description
    Err.Clear
    oBasket.Missing
    pvPrint CStr(Err.Number)
End Sub

'--- the same source built with another name, so one of the DLLs cannot have the address it was made for
Private Sub pvTestSecond()
    Dim oFirst          As Object
    Dim oSecond         As Object
    Dim aNumbers()      As Long
    Dim aSorted()       As Long

    Set oFirst = CreateObject("shop.cBasket")
    Set oSecond = CreateObject("depot.cBasket")
    oSecond.Add "one"
    oSecond.Add "two"
    Set oFirst.Add("other").Owner = oSecond
    pvPrint oFirst.Items & " " & oSecond.Items & " " & oFirst(1).Owner(2).Name
    ReDim aNumbers(0 To 1) As Long
    aNumbers(1) = 4
    aSorted = oSecond.Sort(aNumbers)
    pvPrint aSorted(0) & " " & oSecond.Path
End Sub

'--- the methods of the interfaces are called by their places in the tables
Private Sub pvTestInterfaces()
    Dim oBasket         As cBasket
    Dim oItem           As cShape
    Dim oShape          As ITestShape
    Dim oOther          As ITestShape
    Dim oPlain          As ITestPlain
    Dim oObject         As Object
    Dim vValue          As Variant
    Dim uFirst          As TestPoint
    Dim uSecond         As TestPoint
    Dim aItems()        As Long
    Dim baData()        As Byte
    Dim sText           As String

    Set oBasket = New cBasket
    Set oItem = oBasket.AddShape
    Set oShape = oItem
    Set oPlain = oItem
    oShape.Name = "one"
    pvPrint oShape.Name & " " & oItem.Name & " " & oShape.Area(1.5) & " " & TypeName(oShape.Owner) & " " & (oShape Is oPlain)
    uFirst.X = 1
    uFirst.Y = 2
    oShape.Move uFirst.X, uFirst.Y
    vValue = oShape.Cell(5)
    pvPrint uFirst.X & " " & uFirst.Y & " " & vValue(0) & vValue(1) & oShape.Cell(6, 7)(1)
    oShape.Cell(5) = "five"
    pvPrint oShape.Name & " " & (oShape.Owner Is oItem)
    sText = "text"
    pvPrint oShape.Join(sText, True, DateSerial(2001, 1, 1), 1.5) & " " & sText & " " & oShape.Mix(testGreen, -1, 255, 0.25)
    Set oOther = oBasket.AddShape
    Set oOther = oShape.Swap(oOther)
    pvPrint oOther.Name & " " & (oOther Is oShape)
    oPlain.Shift 10, uFirst
    uSecond.Y = 9
    uSecond = oPlain.Middle(uFirst, uSecond)
    ReDim aItems(0 To 3) As Long
    baData = oPlain.Bytes(2)
    pvPrint oPlain.Echo("e", 2) & " " & uFirst.X & " " & uSecond.Y & " " & oPlain.Sum(aItems) & " " & UBound(aItems) & " " & UBound(baData)
    Set oPlain.Other = oOther
    Set oOther = Nothing
    Set oOther = oPlain.Other
    pvPrint oOther.Name
    Set oPlain.Other = Nothing
    Set oOther = Nothing
    oPlain.Both = 8
    Set oObject = oShape
    oPlain.Give oOther, vValue, oObject
    pvPrint vValue & " " & (oOther Is oShape) & " " & (oObject Is Nothing)
    Set oObject = oShape
    pvPrint oObject.Area(2) & " " & oObject.Name
    Set oObject = oPlain
    pvPrint oObject.Name
    On Error Resume Next
    oShape.Fail 1234
    pvPrint Err.Number & " " & Err.Source & " " & Err.Description
    Err.Clear
    oObject.Fail 1
    pvPrint Err.Number & " " & oBasket.Items
    Set oShape = Nothing
    Set oOther = Nothing
    Set oPlain = Nothing
    Set oItem = Nothing
    Set oObject = Nothing
    pvPrint oBasket.Items
End Sub
