# Converts the VB6 source of Core and Cli to .veb files in bin\core and checks them with veb
#
# Until the compiler supports the whole language only errors of the scanner and the parser count,
# unless -All is given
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
$lFailed = 0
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
    $oResult = Invoke-Program $sVeb "check `"$sPath`"" $sFolder -Timeout $Timeout
    if ($oResult.Exit -notin '0', '1') {
        "  FAILED $($oFile.Name): exit code $($oResult.Exit)"
        $lFailed++
        continue
    }
    $aErrors = @("$($oResult.Error)`n$($oResult.Output)" -split "`r?`n" | Where-Object { $_ -match 'error (\d+)' -and ($All -or $Matches[1] -in 1001..1006 + 1022, 1025) })
    if ($aErrors.Count) {
        "  FAILED $($oFile.Name): $($aErrors.Count) errors"
        $aErrors | Select-Object -First 10 | ForEach-Object { "    $_" }
        $lFailed++
    }
}
"  $($aFiles.Count - $lFailed) passed, $lFailed failed"
exit [int]($lFailed -ne 0)
