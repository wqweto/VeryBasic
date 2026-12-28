# Makes src\Ide\ide.res, the icons of the IDE in 3 sizes, from the PNG files in third_party\fugue-icons
#
# Each icon is a resource of type RCDATA named RUN16, RUN24, RUN32 with what CreateIconFromResourceEx reads.
# A size without a file of its own is made from the one with 16 pixels. Those of the toolbar have 48 pixels too
param([string]$Output)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$sRoot = Split-Path $PSScriptRoot
$sIcons = Join-Path $sRoot 'third_party\fugue-icons'
if (-not $Output) { $Output = Join-Path $sRoot 'src\Ide\ide.res' }

#--- Hue gives another color to the whole icon. Parts are drawn over each other, each at its place on 16 pixels.
#--- IsTool is for the toolbar. Large has the parts for 24 and 48 pixels, each a file, its size and its place on 24 pixels.
#--- Shape is drawn by Draw-Shape in all sizes above 16
$aIcons = @(
    @{ Name = 'new'; File = 'document'; IsTool = $true }
    @{ Name = 'open'; File = 'folder-open-document'; IsTool = $true; Large = @(@('folder-open', 24, -3, 0), @('document', 16, 8, 7)) }
    @{ Name = 'openfolder'; File = 'folder-horizontal-open'; IsTool = $true }
    @{ Name = 'import'; File = 'block--arrow'; IsTool = $true; Large = @(@('application-blue', 24, 3, -2), @('arrow', 16, -1, 8)) }
    @{ Name = 'folder'; File = 'folder-horizontal' }
    @{ Name = 'save'; File = 'disk'; IsTool = $true }
    @{ Name = 'saveall'; File = 'disks'; IsTool = $true; Large = @(@('disk', 16, 8, 0), @('disk', 16, 0, 8)) }
    @{ Name = 'undo'; File = 'arrow-return-180-left'; IsTool = $true; Large = @(, @('arrow-curve-180', 24, 0, 0)) }
    @{ Name = 'redo'; File = 'arrow-return'; IsTool = $true; Large = @(, @('arrow-curve', 24, 0, 0)) }
    @{ Name = 'run'; File = 'control'; Hue = 120; IsTool = $true; Shape = $true }
    @{ Name = 'break'; File = 'control-pause'; IsTool = $true; Shape = $true }
    @{ Name = 'end'; File = 'control-stop-square'; Hue = 0; IsTool = $true; Shape = $true }
    @{ Name = 'restart'; File = 'arrow-circle-315'; IsTool = $true }
    @{ Name = 'into'; File = 'arrow-step'; IsTool = $true; Shape = $true }
    @{ Name = 'over'; File = 'arrow-step-over'; IsTool = $true; Shape = $true }
    @{ Name = 'out'; File = 'arrow-step-out'; IsTool = $true; Shape = $true }
    @{ Name = 'toggle'; Parts = @(@('document-text', 3, 0), @('status-busy', -4, 4)); IsTool = $true; Large = @(@('document-text', 24, 3, 0), @('status-busy', 16, -2, 8)) }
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
    if (-not (Test-Path $sFile) -and $Size -eq 48) { $sFile = Join-Path $sIcons "24\$Name.png" }
    if (-not (Test-Path $sFile)) { $sFile = Join-Path $sIcons "16\$Name.png" }
    Draw-File $oGraphics $sFile ($Left * $Size / 16) ($Top * $Size / 16) $Size
}

function Draw-File($oGraphics, [string]$File, [int]$Left, [int]$Top, [int]$Size) {
    $oImage = [Drawing.Image]::FromFile($File)
    $oAttributes = New-Object Drawing.Imaging.ImageAttributes
    $oAttributes.SetWrapMode('TileFlipXY')
    $oPlace = New-Object Drawing.Rectangle $Left, $Top, $Size, $Size
    $oGraphics.DrawImage($oImage, $oPlace, 0, 0, $oImage.Width, $oImage.Height, 'Pixel', $oAttributes)
    $oImage.Dispose()
}

#--- with coordinates on 24 pixels and the colors of the arrows in the other icons
function Draw-Shape($oGraphics, [string]$Name, [int]$Size) {
    $oPath = New-Object Drawing.Drawing2D.GraphicsPath
    $aColors = 0x96DCFF, 0x00AAFF, 0x3A7CC4
    switch ($Name) {
        'run' {
            $aColors = 0x8CE68C, 0x18B428, 0x208030
            $oPath.AddPolygon([Drawing.PointF[]](@(6.5, 2.5), @(20, 11.5), @(6.5, 20.5) | ForEach-Object { New-Object Drawing.PointF $_ }))
        }
        'break' {
            $oPath.AddRectangle((New-Object Drawing.RectangleF 4.5, 3.5, 5, 16))
            $oPath.AddRectangle((New-Object Drawing.RectangleF 13.5, 3.5, 5, 16))
        }
        'end' {
            $aColors = 0xFF9A8C, 0xE02818, 0xA02820
            $oPath.AddRectangle((New-Object Drawing.RectangleF 4.5, 4.5, 15, 15))
        }
        'into' {
            $oPath.AddPolygon([Drawing.PointF[]](@(9.5, 0.5), @(14.5, 0.5), @(14.5, 6.5), @(19.5, 6.5), @(12, 14), @(4.5, 6.5), @(9.5, 6.5) | ForEach-Object { New-Object Drawing.PointF $_ }))
            $oPath.AddEllipse(9, 16.5, 6, 6)
        }
        'out' {
            $oPath.AddPolygon([Drawing.PointF[]](@(12, 0.5), @(19.5, 8), @(14.5, 8), @(14.5, 14), @(9.5, 14), @(9.5, 8), @(4.5, 8) | ForEach-Object { New-Object Drawing.PointF $_ }))
            $oPath.AddEllipse(9, 16.5, 6, 6)
        }
        'over' {
            $oPath.AddArc(1.5, 2.5, 17, 18, 180, 180)
            $oPath.AddLines([Drawing.PointF[]](@(23.5, 11.5), @(16, 19), @(8.5, 11.5) | ForEach-Object { New-Object Drawing.PointF $_ }))
            $oPath.AddArc(6.5, 7.5, 7, 8, 0, -180)
            $oPath.CloseFigure()
            $oPath.AddEllipse(1, 15.5, 6, 6)
        }
    }
    $oGraphics.SmoothingMode = 'AntiAlias'
    $oGraphics.PixelOffsetMode = 'Half'
    $oGraphics.ScaleTransform($Size / 24, $Size / 24)
    $aBrushes = $aColors | ForEach-Object { [Drawing.Color]::FromArgb(255, ($_ -shr 16), (($_ -shr 8) -band 255), ($_ -band 255)) }
    #--- a light shadow below it, like the other icons
    $oGraphics.TranslateTransform(0, 1)
    $oShadow = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(40, 0, 0, 0)), 1.5
    $oGraphics.DrawPath($oShadow, $oPath)
    $oGraphics.TranslateTransform(0, -1)
    $oFill = New-Object Drawing.Drawing2D.LinearGradientBrush (New-Object Drawing.PointF 0, 0), (New-Object Drawing.PointF 0, 24), $aBrushes[0], $aBrushes[1]
    $oGraphics.FillPath($oFill, $oPath)
    $oGraphics.DrawPath((New-Object Drawing.Pen $aBrushes[2], 1), $oPath)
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
    if ($uIcon.ContainsKey('Shape') -and $Size -gt 16) {
        Draw-Shape $oGraphics $uIcon.Name $Size
    } elseif ($uIcon.ContainsKey('Large') -and $Size % 24 -eq 0) {
        $lScale = $Size / 24
        foreach ($aPart in $uIcon.Large) { Draw-File $oGraphics (Join-Path $sIcons "$($aPart[1])\$($aPart[0]).png") ($aPart[2] * $lScale) ($aPart[3] * $lScale) ($aPart[1] * $lScale) }
    } elseif ($uIcon.ContainsKey('Parts')) {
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
            if ($uIcon.ContainsKey('Hue') -and $Size -eq 16) { $clrPixel = Get-Colored $clrPixel $uIcon.Hue }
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
    foreach ($lSize in $(if ($uIcon.ContainsKey('IsTool')) { 16, 24, 32, 48 } else { 16, 24, 32 })) {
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
