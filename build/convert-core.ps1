# Converts the VB6 source of Core and Cli to .veb files in bin\core and checks them with veb as one program
#
# Declare is not supported yet, so errors about API functions do not count unless -All is given
param(
    [switch]$All,
    [int]$Timeout = 60
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sVeb = Join-Path $sRoot 'bin\veb.exe'
$sFolder = Join-Path $sRoot 'bin\core'
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder -Filter *.veb | Remove-Item
$aFiles = @(Get-ChildItem (Join-Path $sRoot 'src\Core\*'), (Join-Path $sRoot 'src\Cli\*') -Include *.bas, *.cls)
foreach ($oFile in $aFiles) {
    $sText = [IO.File]::ReadAllText($oFile.FullName)
    if ($oFile.Extension -eq '.cls') {
        #--- the header is replaced by Class, attributes and options stay in place, so line numbers change by a constant
        $sText = [regex]::Replace($sText, '(?s)^VERSION 1\.0 CLASS.*?\r\nEND\r\n', '')
        $sText = [regex]::Replace($sText, '(?m)^Option Explicit\r\n', '')
        $sText = "Class $($oFile.BaseName)`r`n$($sText.TrimEnd())`r`nEnd Class`r`n"
    }
    $sPath = Join-Path $sFolder "$($oFile.BaseName).veb"
    [IO.File]::WriteAllText($sPath, $sText, [Text.Encoding]::ASCII)
}
#--- the start file imports the others at its end, where they do not change line numbers
$aImports = $aFiles.BaseName | Where-Object { $_ -ne 'mdMain' } | ForEach-Object { "Import `"$_.veb`"`r`n" }
[IO.File]::AppendAllText((Join-Path $sFolder 'mdMain.veb'), -join $aImports)
$oResult = Invoke-Program $sVeb 'check mdMain.veb' $sFolder -Timeout $Timeout
if ($oResult.Exit -notin '0', '1') {
    "  FAILED exit code $($oResult.Exit) $($oResult.Error)"
    exit 1
}
$aErrors = @($oResult.Error -split "`r?`n" | Where-Object { $_ })
$aDeclares = @([regex]::Matches($oResult.Error, "error 1007: '(\w+)'") | ForEach-Object { $_.Groups[1].Value })
if (-not $All) {
    $aErrors = @($aErrors | Where-Object { -not ($_ -match "error (1007|1010): '(\w+)'" -and $Matches[2] -in $aDeclares) })
}
$aErrors | Select-Object -First 40 | ForEach-Object { "    $_" }
"  $($aFiles.Count) files, $($aErrors.Count) errors"
exit [int]($aErrors.Count -ne 0)
