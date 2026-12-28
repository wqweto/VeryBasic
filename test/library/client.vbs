'--- uses the DLL of shop.veb for x64 from Windows Script Host. The argument is the manifest with its classes
Option Explicit

Dim oContext, oBasket, oItem, sText

Set oContext = CreateObject("Microsoft.Windows.ActCtx")
oContext.Manifest = WScript.Arguments(0)
Set oBasket = oContext.CreateObject("shop.cBasket")
oBasket.Add "tea"
Set oItem = oBasket.Add("milk", 1.25, 7)
oItem.Price = oItem.Price * 2
sText = "text"
Set oItem.Owner = oBasket
For Each oItem In oBasket
    WScript.Echo oItem.Name & " " & oItem.Price & " " & oItem.Tag
Next
oBasket.Mark(2) = 5
WScript.Echo oBasket.Mark(2) & " " & oBasket("milk").Owner.Count & " " & oBasket.Sum(1, 2.5, "3")
WScript.Echo oBasket.Join(True, 255, -5, 100000, 0.5, 1E+100, 9.99, DateSerial(1999, 12, 31), sText, Null, oBasket(1))
WScript.Echo oBasket.GetText(1)
On Error Resume Next
oBasket.Fail 1234
WScript.Echo Err.Number & " " & Err.Source & " " & Err.Description
Err.Clear
oBasket.Missing
WScript.Echo Err.Number
Set oBasket("milk").Owner = Nothing
