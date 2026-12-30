# Imports the projects of test\import that have a .txt file, runs them and compares the output with this file
#
# A project next to a group with the same name is not used. With -Vb6 the projects, but not the groups, are also built with VB6
# and the differences between the outputs are shown. Not all of them are errors: Visible of controls while the form is loading,
# rounded positions, events that VB6 does not raise for sent clicks
# Several projects run at once, in Windows PowerShell only one
param(
    [string]$Filter = '*',
    [int]$Timeout = 30,
    [int]$Parallel = 8,
    [switch]$Update,
    [switch]$Vb6
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$sFolder = Join-Path $sRoot 'bin\import'
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder | Remove-Item -Recurse

$sWork = {
    param($oFile, [string]$sRoot, [string]$sFolder, [int]$Timeout, [bool]$Vb6)
    Set-StrictMode -Version 2
    $ErrorActionPreference = 'Stop'
    . (Join-Path $sRoot 'build\run-program.ps1')
    function Format-Output([string]$Text) { $Text.Replace("`r", '').TrimEnd("`n") }
    $sVeb = Join-Path $sRoot 'bin\veb.exe'
    $sIde = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE"
    $sName = $oFile.BaseName
    $sOther = ''
    $sProject = [IO.Path]::ChangeExtension($oFile.FullName, '.vbg')
    if (-not (Test-Path $sProject)) { $sProject = [IO.Path]::ChangeExtension($oFile.FullName, '.vbp') }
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
        if ($Vb6 -and $sProject -like '*.vbp') {
            $sCopy = "$sFolder\$sName-vb6"
            Copy-Item (Join-Path $sRoot 'test\import') $sCopy -Recurse
            $null = Invoke-Program $sIde "/make $sName.vbp /out vb6.log /outdir ." $sCopy -Timeout 60
            $oOther = Invoke-Program "$sCopy\$sName.exe" '' $sCopy -Timeout $Timeout
            [IO.File]::WriteAllText("$sCopy\vb6.txt", $oOther.Output)
            [IO.File]::WriteAllText("$sCopy\veb.txt", $oResult.Output)
            $sOther = (& git diff --no-index --no-color -U2 "$sCopy\vb6.txt" "$sCopy\veb.txt" | Select-Object -Skip 4) -join "`n"
        }
    }
    [pscustomobject]@{ File = $oFile; Actual = $sActual; Other = $sOther }
}

$aFiles = @(Get-ChildItem (Join-Path $PSScriptRoot 'import') -Filter '*.txt' | Where-Object { $_.BaseName -like $Filter })
if ($PSVersionTable.PSVersion.Major -ge 7) {
    $sText = $sWork.ToString()
    $aRuns = @($aFiles | ForEach-Object -ThrottleLimit $Parallel -Parallel {
        & ([scriptblock]::Create($using:sText)) $_ $using:sRoot $using:sFolder $using:Timeout $using:Vb6
    } | Sort-Object { $_.File.FullName })
} else {
    $aRuns = @(foreach ($oItem in $aFiles) { & $sWork $oItem $sRoot $sFolder $Timeout $Vb6 })
}
$lPassed = 0
$lFailed = 0
foreach ($oRun in $aRuns) {
    $sName = $oRun.File.BaseName
    $sText = $oRun.Actual.Replace("`n", "`r`n") + "`r`n"
    if ($Update) { [IO.File]::WriteAllText($oRun.File.FullName, $sText) }
    if ($oRun.Actual -ceq [IO.File]::ReadAllText($oRun.File.FullName).Replace("`r", '').TrimEnd("`n")) {
        $lPassed++
    } else {
        $lFailed++
        [IO.File]::WriteAllText("$sFolder\$sName.txt", $sText)
        Write-Host "  FAILED $sName"
        & git diff --no-index --no-color -U1 $oRun.File.FullName "$sFolder\$sName.txt" | Select-Object -Skip 4 -First 60 | ForEach-Object { Write-Host "    $_" }
    }
    if ($oRun.Other) { Write-Host "  $sName and VB6:`n$($oRun.Other)" }
}
Write-Host "  $lPassed passed, $lFailed failed"
if ($lFailed -ne 0 -or $lPassed -eq 0) { exit 1 }
exit 0
