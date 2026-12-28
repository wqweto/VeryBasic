# Makes src\Ide\ide.res, the icons of the IDE in 3 sizes, from the PNG files in third_party\fugue-icons
#
# Each icon is a resource of type RCDATA named RUN16, RUN24, RUN32 with what CreateIconFromResourceEx reads.
# A size without a file of its own is made from the one with 16 pixels
param([string]$Output)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$sRoot = Split-Path $PSScriptRoot
$sIcons = Join-Path $sRoot 'third_party\fugue-icons'
if (-not $Output) { $Output = Join-Path $sRoot 'src\Ide\ide.res' }

#--- Hue gives another color to the whole icon. Parts are drawn over each other, each at its place on 16 pixels
$aIcons = @(
    @{ Name = 'new'; File = 'document' }
    @{ Name = 'open'; File = 'folder-open-document' }
    @{ Name = 'openfolder'; File = 'folder-horizontal-open' }
    @{ Name = 'folder'; File = 'folder-horizontal' }
    @{ Name = 'save'; File = 'disk' }
    @{ Name = 'saveall'; File = 'disks' }
    @{ Name = 'undo'; File = 'arrow-return-180-left' }
    @{ Name = 'redo'; File = 'arrow-return' }
    @{ Name = 'run'; File = 'control'; Hue = 120 }
    @{ Name = 'break'; File = 'control-pause' }
    @{ Name = 'end'; File = 'control-stop-square'; Hue = 0 }
    @{ Name = 'restart'; File = 'arrow-circle-315' }
    @{ Name = 'into'; File = 'arrow-step' }
    @{ Name = 'over'; File = 'arrow-step-over' }
    @{ Name = 'out'; File = 'arrow-step-out' }
    @{ Name = 'toggle'; Parts = @(@('document-text', 3, 0), @('status-busy', -4, 4)) }
    @{ Name = 'program'; File = 'blue-document-code' }
    @{ Name = 'form'; File = 'application-form' }
    @{ Name = 'text'; File = 'document-text' }
    @{ Name = 'image'; File = 'image' }
    @{ Name = 'library'; File = 'book' }
    @{ Name = 'libraries'; File = 'books' }
    @{ Name = 'class'; File = 'block' }
    @{ Name = 'type'; File = 'table' }
    @{ Name = 'procedure'; File = 'function' }
    @{ Name = 'error'; File = 'cross-circle' }
    @{ Name = 'warning'; File = 'exclamation' }
    @{ Name = 'locals'; File = 'tag-label' }
    @{ Name = 'globals'; File = 'tags-label' }
    @{ Name = 'watches'; File = 'eye' }
    @{ Name = 'calls'; File = 'layers-stack' }
    @{ Name = 'immediate'; File = 'terminal' }
    @{ Name = 'found'; File = 'binocular' }
)

function Draw-Part($oGraphics, [string]$Name, [int]$Left, [int]$Top, [int]$Size) {
    $sFile = Join-Path $sIcons "$Size\$Name.png"
    if (-not (Test-Path $sFile)) { $sFile = Join-Path $sIcons "16\$Name.png" }
    $oImage = [Drawing.Image]::FromFile($sFile)
    $oAttributes = New-Object Drawing.Imaging.ImageAttributes
    $oAttributes.SetWrapMode('TileFlipXY')
    $oPlace = New-Object Drawing.Rectangle ($Left * $Size / 16), ($Top * $Size / 16), $Size, $Size
    $oGraphics.DrawImage($oImage, $oPlace, 0, 0, $oImage.Width, $oImage.Height, 'Pixel', $oAttributes)
    $oImage.Dispose()
}

#--- the same light and saturation
function Get-Colored($clrPixel, [int]$Hue) {
    $dblHigh = [Math]::Max($clrPixel.R, [Math]::Max($clrPixel.G, $clrPixel.B))
    $dblLow = [Math]::Min($clrPixel.R, [Math]::Min($clrPixel.G, $clrPixel.B))
    if ($Hue -eq 120) { return [Drawing.Color]::FromArgb($clrPixel.A, [int]$dblLow, [int]($dblHigh * 0.8), [int]$dblLow) }
    [Drawing.Color]::FromArgb($clrPixel.A, [int]($dblHigh * 0.9), [int]$dblLow, [int]$dblLow)
}

function Get-IconBytes($uIcon, [int]$Size) {
    $oBitmap = New-Object Drawing.Bitmap $Size, $Size, 'Format32bppArgb'
    $oGraphics = [Drawing.Graphics]::FromImage($oBitmap)
    $oGraphics.InterpolationMode = 'HighQualityBicubic'
    $oGraphics.PixelOffsetMode = 'HighQuality'
    if ($uIcon.ContainsKey('Parts')) {
        foreach ($aPart in $uIcon.Parts) { Draw-Part $oGraphics $aPart[0] $aPart[1] $aPart[2] $Size }
    } else {
        Draw-Part $oGraphics $uIcon.File 0 0 $Size
    }
    $oGraphics.Dispose()
    $oStream = New-Object IO.MemoryStream
    $oWriter = New-Object IO.BinaryWriter $oStream
    #--- BITMAPINFOHEADER, the height is that of the picture and the mask
    foreach ($lValue in 40, $Size, (2 * $Size), (1 + 32 * 65536), 0, 0, 0, 0, 0, 0) { $oWriter.Write([int]$lValue) }
    $aMask = New-Object 'Collections.Generic.List[byte]'
    $lStride = [int]([Math]::Ceiling($Size / 32) * 4)
    for ($lY = $Size - 1; $lY -ge 0; $lY--) {
        $baRow = New-Object byte[] $lStride
        for ($lX = 0; $lX -lt $Size; $lX++) {
            $clrPixel = $oBitmap.GetPixel($lX, $lY)
            if ($uIcon.ContainsKey('Hue')) { $clrPixel = Get-Colored $clrPixel $uIcon.Hue }
            if ($clrPixel.A -eq 0) {
                $oWriter.Write([int]0)
                $baRow[$lX -shr 3] = $baRow[$lX -shr 3] -bor (128 -shr ($lX -band 7))
            } else {
                $oWriter.Write($clrPixel.ToArgb())
            }
        }
        $aMask.AddRange($baRow)
    }
    $oWriter.Write($aMask.ToArray())
    $oBitmap.Dispose()
    , $oStream.ToArray()
}

$oFile = New-Object IO.MemoryStream
$oResult = New-Object IO.BinaryWriter $oFile
#--- the first entry of a 32-bit file is empty
foreach ($lValue in 0, 32, 0xFFFF, 0xFFFF, 0, 0, 0, 0) { $oResult.Write([int]$lValue) }
foreach ($uIcon in $aIcons) {
    foreach ($lSize in 16, 24, 32) {
        $baIcon = Get-IconBytes $uIcon $lSize
        $baName = [Text.Encoding]::Unicode.GetBytes($uIcon.Name.ToUpperInvariant() + $lSize + [char]0)
        $lPadding = (4 - $baName.Length % 4) % 4
        $oResult.Write([int]$baIcon.Length)
        $oResult.Write([int](28 + $baName.Length + $lPadding))
        #--- RT_RCDATA
        $oResult.Write([int]0x000AFFFF)
        $oResult.Write($baName)
        $oResult.Write((New-Object byte[] $lPadding))
        foreach ($lValue in 0, 0x1030, 0, 0) { $oResult.Write([int]$lValue) }
        $oResult.Write($baIcon)
        $oResult.Write((New-Object byte[] ((4 - $baIcon.Length % 4) % 4)))
    }
}
$baFile = $oFile.ToArray()
if (-not (Test-Path $Output) -or [Convert]::ToBase64String([IO.File]::ReadAllBytes($Output)) -cne [Convert]::ToBase64String($baFile)) {
    [IO.File]::WriteAllBytes($Output, $baFile)
}
Write-Host "  $($aIcons.Count) icons, $($baFile.Length) bytes"
