# Converts the VB6 source of Core and Cli to .veb files in bin\core and checks them with veb as one program
param(
    [string]$Folder,
    [int]$Timeout = 60
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sVeb = Join-Path $sRoot 'bin\veb.exe'
$sFolder = $(if ($Folder) { $Folder } else { Join-Path $sRoot 'bin\core' })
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
    #--- when Core runs on its own VM, the command line of the process belongs to the outer one
    $sText = $sText.Replace('lpCommandLine = GetCommandLine()', 'sCommandLine = "veb " & Command$: lpCommandLine = StrPtr(sCommandLine)')
    $sPath = Join-Path $sFolder "$($oFile.BaseName).veb"
    [IO.File]::WriteAllText($sPath, $sText, [Text.Encoding]::ASCII)
}
#--- the start file imports the others at its end, where they do not change line numbers
$aImports = $aFiles.BaseName | Where-Object { $_ -ne 'mdMain' } | ForEach-Object { "Import `"$_.veb`"`r`n" }
[IO.File]::AppendAllText((Join-Path $sFolder 'mdMain.veb'), "Attribute App.ResFile = `"$(Join-Path $sRoot 'src\Core\library.res')`"`r`nImport Library `"ComTypes`"`r`n$(-join $aImports)")
$oResult = Invoke-Program $sVeb 'check mdMain.veb' $sFolder -Timeout $Timeout
if ($oResult.Exit -notin '0', '1') {
    "  FAILED exit code $($oResult.Exit) $($oResult.Error)"
    exit 1
}
$aErrors = @($oResult.Error -split "`r?`n" | Where-Object { $_ })
$aErrors | Select-Object -First 40 | ForEach-Object { "    $_" }
#--- modules must also be as veb fmt writes them, classes have no indentation for their new Class
$sNames = ($aFiles | Where-Object { $_.Extension -eq '.bas' } | ForEach-Object { "$($_.BaseName).veb" }) -join ' '
$oResult = Invoke-Program $sVeb "fmt --check $sNames" $sFolder -Timeout $Timeout
if ($oResult.Exit -ne '0') {
    $aErrors += @(($oResult.Output + $oResult.Error) -split "`r?`n" | Where-Object { $_ })
    $aErrors | Select-Object -Last 10 | ForEach-Object { "    $_" }
}
"  $($aFiles.Count) files, $($aErrors.Count) errors"
exit [int]($aErrors.Count -ne 0)
