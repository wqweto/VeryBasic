# Makes the files for the tests. icon.res has only an icon that takes the number of App.Icon, twice.res the same
# data two times, manifest.res a manifest, sample.res strings, data, bitmaps, an icon and a cursor, with numbers and names and in more than one language
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

function Start-Resources {
    $script:oFile = New-Object IO.MemoryStream
    Add-Resource 0 0 ([byte[]]::new(0))
}

function Save-Resources([string]$Name) {
    [IO.File]::WriteAllBytes((Join-Path $PSScriptRoot $Name), $oFile.ToArray())
}

function Join-Bytes([object[]]$Parts) {
    [byte[]]($Parts | ForEach-Object { $_ })
}

function Get-Bytes([object]$Value) {
    [BitConverter]::GetBytes($Value)
}

function Get-NameBytes([object]$Name) {
    if ($Name -is [int]) { return Join-Bytes ([byte[]](255, 255)), (Get-Bytes ([uint16]$Name)) }
    [Text.Encoding]::Unicode.GetBytes("$Name`0")
}

function Add-Resource([object]$Type, [object]$Name, [byte[]]$Data, [int]$Language = 0) {
    $baNames = Join-Bytes (Get-NameBytes $Type), (Get-NameBytes $Name)
    if ($baNames.Length % 4 -ne 0) { $baNames += [byte[]](0, 0) }
    $baHeader = Join-Bytes (Get-Bytes ([int]$Data.Length)), (Get-Bytes ([int](24 + $baNames.Length))), $baNames, (Get-Bytes 0), (Get-Bytes ([uint16]0x1030)), (Get-Bytes ([uint16]$Language)), (Get-Bytes 0), (Get-Bytes 0)
    $oFile.Write($baHeader, 0, $baHeader.Length)
    $oFile.Write($Data, 0, $Data.Length)
    while ($oFile.Length % 4 -ne 0) { $oFile.WriteByte(0) }
}

# The strings of a block of 16, by their place in it
function Get-StringBytes([hashtable]$Strings) {
    Join-Bytes (0..15 | ForEach-Object {
        $sText = [string]$Strings[$_]
        , (Join-Bytes (Get-Bytes ([uint16]$sText.Length)), ([Text.Encoding]::Unicode.GetBytes($sText)))
    })
}

function Get-DibBytes([int]$Width, [int]$Height, [int]$Bits, [byte[]]$Colors, [byte[]]$Pixels) {
    Join-Bytes (Get-Bytes 40), (Get-Bytes $Width), (Get-Bytes $Height), (Get-Bytes ([uint16]1)), (Get-Bytes ([uint16]$Bits)), ([byte[]]::new(24)), $Colors, $Pixels
}

# Black and white, a filled square with a border that is transparent
function Get-IconBytes([int]$Size) {
    $lRow = $Size / 8
    $baXor = [byte[]]::new($Size * [Math]::Ceiling($lRow / 4) * 4)
    $baAnd = [byte[]]::new($baXor.Length)
    for ($lIdx = 0; $lIdx -lt $baAnd.Length; $lIdx++) {
        $lColumn = $lIdx % ($baAnd.Length / $Size)
        if ($lColumn -eq 0 -or $lColumn -eq $lRow - 1) { $baAnd[$lIdx] = 255 }
    }
    Get-DibBytes $Size ($Size * 2) 1 ([byte[]](0, 0, 0, 0, 255, 255, 255, 0)) (Join-Bytes $baXor, $baAnd)
}

function Get-GroupBytes([int]$Kind, [object[]]$Items) {
    Join-Bytes (Get-Bytes ([uint16]0)), (Get-Bytes ([uint16]$Kind)), (Get-Bytes ([uint16]$Items.Count)), ($Items | ForEach-Object {
        if ($Kind -eq 1) {
            Join-Bytes ([byte[]]($_.Size, $_.Size, 2, 0)), (Get-Bytes ([uint16]1)), (Get-Bytes ([uint16]1)), (Get-Bytes ([int]$_.Bytes)), (Get-Bytes ([uint16]$_.Id))
        } else {
            Join-Bytes (Get-Bytes ([uint16]$_.Size)), (Get-Bytes ([uint16]($_.Size * 2))), (Get-Bytes ([uint16]1)), (Get-Bytes ([uint16]1)), (Get-Bytes ([int]$_.Bytes)), (Get-Bytes ([uint16]$_.Id))
        }
    })
}

Start-Resources
#--- strings 1, 3, 4, 15 and 1001, the first one also in French
Add-Resource 6 1 (Get-StringBytes @{ 1 = 'First'; 3 = 'Third'; 4 = "Caf$([char]0xE9) $([char]0x3A9)"; 15 = 'Last of the block' })
Add-Resource 6 1 (Get-StringBytes @{ 1 = 'Premier' }) 1036
Add-Resource 6 63 (Get-StringBytes @{ 9 = 'One thousand and one' })
#--- data with the types that VB6 uses and with its own
Add-Resource 'CUSTOM' 101 ([Text.Encoding]::ASCII.GetBytes('Custom data'))
Add-Resource 'CUSTOM' 'Readme' ([Text.Encoding]::ASCII.GetBytes('Data with a name'))
Add-Resource 'CUSTOM' 'READONLY' ([Text.Encoding]::ASCII.GetBytes('Longer'))
Add-Resource 10 1 ([byte[]](1, 2, 3))
Add-Resource 300 5 ([byte[]](4, 5))
#--- pictures: 24 and 1 bits, two sizes of an icon, a cursor with its hot spot at 3, 5
Add-Resource 2 101 (Get-DibBytes 4 2 24 @() ([byte[]](0, 0, 255, 0, 255, 0, 255, 0, 0, 9, 9, 9, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12)))
Add-Resource 2 'PIC_SMALL' (Get-DibBytes 8 3 1 ([byte[]](0, 0, 0, 0, 255, 255, 255, 0)) ([byte[]](1, 0, 0, 0, 2, 0, 0, 0, 4, 0, 0, 0)))
$baSmall = Get-IconBytes 16
$baLarge = Get-IconBytes 32
Add-Resource 3 1 $baSmall
Add-Resource 3 2 $baLarge
Add-Resource 14 102 (Get-GroupBytes 1 @(@{ Size = 16; Bytes = $baSmall.Length; Id = 1 }, @{ Size = 32; Bytes = $baLarge.Length; Id = 2 }))
$baCursor = Join-Bytes (Get-Bytes ([uint16]3)), (Get-Bytes ([uint16]5)), $baLarge
Add-Resource 1 3 $baCursor
Add-Resource 12 'CUR_HAND' (Get-GroupBytes 2 @(, @{ Size = 32; Bytes = $baCursor.Length; Id = 3 }))
Save-Resources 'sample.res'
Start-Resources
Add-Resource 3 1 $baSmall
Add-Resource 14 1 (Get-GroupBytes 1 @(, @{ Size = 16; Bytes = $baSmall.Length; Id = 1 }))
Save-Resources 'icon.res'
Start-Resources
Add-Resource 'CUSTOM' 1 ([byte[]](1, 2))
Add-Resource 'custom' 1 ([byte[]](3, 4))
Save-Resources 'twice.res'
Start-Resources
Add-Resource 24 1 ([IO.File]::ReadAllBytes((Join-Path $PSScriptRoot '..\..\build\sample.manifest')))
Save-Resources 'manifest.res'
