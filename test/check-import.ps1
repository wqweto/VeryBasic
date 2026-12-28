# Imports the projects of test\import that have a .txt file, runs them and compares the output with this file
#
# With -Vb6 the projects are also built with VB6 and the differences between the outputs are shown. Not all of them are
# errors: Visible of controls while the form is loading, rounded positions, events that VB6 does not raise for sent clicks
param(
    [string]$Filter = '*',
    [int]$Timeout = 30,
    [switch]$Update,
    [switch]$Vb6
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sVeb = Join-Path $sRoot 'bin\veb.exe'
$sIde = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE"
$sFolder = Join-Path $sRoot 'bin\import'
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder | Remove-Item -Recurse

function Format-Output([string]$Text) { $Text.Replace("`r", '').TrimEnd("`n") }

$lPassed = 0
$lFailed = 0
foreach ($oFile in Get-ChildItem (Join-Path $PSScriptRoot 'import') -Filter '*.txt' | Where-Object { $_.BaseName -like $Filter }) {
    $sName = $oFile.BaseName
    $sProject = [IO.Path]::ChangeExtension($oFile.FullName, '.vbp')
    $oImport = Invoke-Program $sVeb "import `"$sProject`" $sName" $sFolder -Timeout $Timeout
    $sActual = Format-Output "$($oImport.Output)$($oImport.Error)"
    if ($oImport.Exit -eq '0') {
        $oFormat = Invoke-Program $sVeb "fmt --check $(@(Get-ChildItem (Join-Path $sFolder $sName) -Filter '*.veb' | Where-Object { $_.Name -like '*.designer.veb' -or $_.Name -eq 'main.veb' } | ForEach-Object { $_.Name }) -join ' ')" (Join-Path $sFolder $sName) -Timeout $Timeout
        $oResult = Invoke-Program $sVeb 'run main.veb' (Join-Path $sFolder $sName) -Timeout $Timeout
        $sActual += "`n" + (Format-Output "$($oFormat.Output)$($oFormat.Error)$($oResult.Output)$($oResult.Error)exit $($oResult.Exit)")
        #--- the built program does the same
        $oBuild = Invoke-Program $sVeb "build main.veb -o `"$sFolder\$sName.exe`"" (Join-Path $sFolder $sName) -Timeout $Timeout
        $oBuilt = Invoke-Program $(if ($oBuild.Exit -eq '0') { "$sFolder\$sName.exe" } else { $sVeb }) '' $sFolder -Timeout $Timeout
        if ($oBuilt.Output -cne $oResult.Output) { $sActual += "`nbuilt: $($oBuild.Error)$($oBuilt.Output)$($oBuilt.Error)" }
    }
    if ($Update) { [IO.File]::WriteAllText($oFile.FullName, $sActual.Replace("`n", "`r`n") + "`r`n") }
    if ($sActual -ceq (Format-Output ([IO.File]::ReadAllText($oFile.FullName)))) {
        $lPassed++
    } else {
        $lFailed++
        [IO.File]::WriteAllText("$sFolder\$sName.txt", $sActual.Replace("`n", "`r`n") + "`r`n")
        Write-Host "  FAILED $sName"
        & git diff --no-index --no-color -U1 $oFile.FullName "$sFolder\$sName.txt" | Select-Object -Skip 4 -First 60 | ForEach-Object { Write-Host "    $_" }
    }
    if ($Vb6) {
        Copy-Item (Join-Path $PSScriptRoot 'import\*') $sFolder -Recurse -Force
        $null = Invoke-Program $sIde "/make $sName.vbp /out vb6.log /outdir ." $sFolder -Timeout 60
        $oOther = Invoke-Program "$sFolder\$sName.exe" '' $sFolder -Timeout $Timeout
        [IO.File]::WriteAllText("$sFolder\vb6.txt", $oOther.Output)
        [IO.File]::WriteAllText("$sFolder\veb.txt", $oResult.Output)
        & git diff --no-index --no-color -U2 "$sFolder\vb6.txt" "$sFolder\veb.txt" | Select-Object -Skip 4 | Write-Host
    }
}
Write-Host "  $lPassed passed, $lFailed failed"
if ($lFailed -ne 0 -or $lPassed -eq 0) { exit 1 }
exit 0