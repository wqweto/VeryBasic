# Draws src\Cli\veb.ico, which every program made by veb build has too, and src\Ide\ide.ico. Run it by hand after a change
#
# Both are drawn on a square of 16 units, so the lines are sharp at 16, 32 and 48 pixels. -Preview saves the sizes as one PNG
param([string]$Output, [string]$Preview)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$sRoot = Split-Path $PSScriptRoot

function New-Color([string]$Hex) { [Drawing.ColorTranslator]::FromHtml($Hex) }

function Get-Rounded([double]$Left, [double]$Top, [double]$Width, [double]$Height, [double]$Radius) {
    $oPath = New-Object Drawing.Drawing2D.GraphicsPath
    $dblSize = 2 * $Radius
    $oPath.AddArc($Left, $Top, $dblSize, $dblSize, 180, 90)
    $oPath.AddArc($Left + $Width - $dblSize, $Top, $dblSize, $dblSize, 270, 90)
    $oPath.AddArc($Left + $Width - $dblSize, $Top + $Height - $dblSize, $dblSize, $dblSize, 0, 90)
    $oPath.AddArc($Left, $Top + $Height - $dblSize, $dblSize, $dblSize, 90, 90)
    $oPath.CloseFigure()
    , $oPath
}

function Fill-Box($oGraphics, [string]$Color, [double]$Left, [double]$Top, [double]$Width, [double]$Height, [double]$Radius = 0) {
    $oBrush = New-Object Drawing.SolidBrush (New-Color $Color)
    if ($Radius -gt 0) {
        $oGraphics.FillPath($oBrush, (Get-Rounded $Left $Top $Width $Height $Radius))
    } else {
        $oGraphics.FillRectangle($oBrush, [single]$Left, [single]$Top, [single]$Width, [single]$Height)
    }
    $oBrush.Dispose()
}

#--- a dark console with a prompt
function Draw-Console($oGraphics) {
    Fill-Box $oGraphics '#6C5CE0' 0 1 16 14 2
    Fill-Box $oGraphics '#1D1B2E' 1 2 14 12 1.2
    $oPen = New-Object Drawing.Pen (New-Color '#5BE3A0'), 2
    $oPen.LineJoin = 'Miter'
    $oGraphics.DrawLines($oPen, [Drawing.PointF[]]@((New-Object Drawing.PointF 3.2, 4.7), (New-Object Drawing.PointF 6.6, 8), (New-Object Drawing.PointF 3.2, 11.3)))
    $oPen.Dispose()
    Fill-Box $oGraphics '#FFFFFF' 8 10 5 2
}

#--- a window with a list of files, code and the triangle that starts a program
function Draw-Window($oGraphics) {
    Fill-Box $oGraphics '#6C5CE0' 0 1 16 14 2
    Fill-Box $oGraphics '#FFFFFF' 1 4 14 10 0.8
    Fill-Box $oGraphics '#DAD6F7' 1 4 4 10 0.8
    foreach ($lTop in 6, 8, 10) { Fill-Box $oGraphics '#8E82E6' 2 $lTop 2 1 }
    Fill-Box $oGraphics '#3F51B5' 6 6 3 1
    Fill-Box $oGraphics '#9AA0AE' 10 6 4 1
    Fill-Box $oGraphics '#9AA0AE' 7 8 3 1
    Fill-Box $oGraphics '#3F51B5' 6 10 2 1
    Fill-Box $oGraphics '#FFFFFF' 13 2 1 1
    Fill-Box $oGraphics '#FFFFFF' 11 2 1 1
    $aPoints = [Drawing.PointF[]]@((New-Object Drawing.PointF 9, 7.4), (New-Object Drawing.PointF 15, 11.2), (New-Object Drawing.PointF 9, 15))
    $oPen = New-Object Drawing.Pen (New-Color '#FFFFFF'), 1.6
    $oPen.LineJoin = 'Round'
    $oGraphics.DrawPolygon($oPen, $aPoints)
    $oBrush = New-Object Drawing.SolidBrush (New-Color '#1FA463')
    $oGraphics.FillPolygon($oBrush, $aPoints)
    $oPen.Dispose()
    $oBrush.Dispose()
}

function Get-Bitmap([string]$Draw, [int]$Size) {
    $oBitmap = New-Object Drawing.Bitmap $Size, $Size, 'Format32bppArgb'
    $oGraphics = [Drawing.Graphics]::FromImage($oBitmap)
    $oGraphics.SmoothingMode = 'AntiAlias'
    $oGraphics.PixelOffsetMode = 'HighQuality'
    $oGraphics.ScaleTransform($Size / 16, $Size / 16)
    & $Draw $oGraphics
    $oGraphics.Dispose()
    $oBitmap
}

#--- a DIB with a mask, Windows XP reads nothing else. The largest one is a PNG, only newer versions of Windows use it
function Get-ImageBytes($oBitmap) {
    $lSize = $oBitmap.Width
    $oStream = New-Object IO.MemoryStream
    if ($lSize -eq 256) {
        $oBitmap.Save($oStream, [Drawing.Imaging.ImageFormat]::Png)
        return , $oStream.ToArray()
    }
    $oWriter = New-Object IO.BinaryWriter $oStream
    foreach ($lValue in 40, $lSize, (2 * $lSize), (1 + 32 * 65536), 0, 0, 0, 0, 0, 0) { $oWriter.Write([int]$lValue) }
    $aMask = New-Object 'Collections.Generic.List[byte]'
    for ($lY = $lSize - 1; $lY -ge 0; $lY--) {
        $baRow = New-Object byte[] ([int]([Math]::Ceiling($lSize / 32) * 4))
        for ($lX = 0; $lX -lt $lSize; $lX++) {
            $clrPixel = $oBitmap.GetPixel($lX, $lY)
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
    , $oStream.ToArray()
}

$aSizes = 16, 20, 24, 32, 48, 256
$lRow = 0
if ($Preview) {
    $oSheet = New-Object Drawing.Bitmap 1000, 620
    $oSheetGraphics = [Drawing.Graphics]::FromImage($oSheet)
    $oSheetGraphics.Clear([Drawing.Color]::White)
    $oSheetGraphics.FillRectangle([Drawing.Brushes]::DimGray, 500, 0, 500, 620)
    $oSheetGraphics.InterpolationMode = 'NearestNeighbor'
    $oSheetGraphics.PixelOffsetMode = 'Half'
}
foreach ($uIcon in @{ File = 'src\Cli\veb.ico'; Draw = 'Draw-Console' }, @{ File = 'src\Ide\ide.ico'; Draw = 'Draw-Window' }) {
    $oFile = New-Object IO.MemoryStream
    $oWriter = New-Object IO.BinaryWriter $oFile
    foreach ($lValue in 0, 1, $aSizes.Count) { $oWriter.Write([uint16]$lValue) }
    $lPlace = 6 + 16 * $aSizes.Count
    $aImages = @()
    $lLeft = 10
    foreach ($lSize in $aSizes) {
        $oBitmap = Get-Bitmap $uIcon.Draw $lSize
        $baImage = Get-ImageBytes $oBitmap
        $aImages += , $baImage
        $oWriter.Write([byte]($lSize -band 255))
        $oWriter.Write([byte]($lSize -band 255))
        $oWriter.Write([uint16]0)
        $oWriter.Write([uint16]1)
        $oWriter.Write([uint16]32)
        $oWriter.Write([int]$baImage.Length)
        $oWriter.Write([int]$lPlace)
        $lPlace += $baImage.Length
        if ($Preview) {
            $lTop = 10 + 300 * $lRow
            foreach ($lShift in 0, 500) { $oSheetGraphics.DrawImage($oBitmap, $lLeft + $lShift, $lTop, $lSize, $lSize) }
            if ($lSize -eq 16) { $oSheetGraphics.DrawImage($oBitmap, 10, $lTop + 150, 128, 128) }
        }
        $lLeft += $lSize + 10
        $oBitmap.Dispose()
    }
    foreach ($baImage in $aImages) { $oWriter.Write($baImage) }
    $sFile = Join-Path $sRoot $uIcon.File
    if ($Output) { $sFile = Join-Path $Output (Split-Path $sFile -Leaf) }
    [IO.File]::WriteAllBytes($sFile, $oFile.ToArray())
    Write-Host "  $sFile, $($oFile.Length) bytes"
    $lRow++
}
if ($Preview) {
    $oSheetGraphics.Dispose()
    $oSheet.Save($Preview, [Drawing.Imaging.ImageFormat]::Png)
}