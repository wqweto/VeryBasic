# Runs the IDE with every *.steps file of the ide folder, which has what the user does, each after "> ", and what they see
#
# The steps are in src\Ide\Steps.veb and src\Ide\fMainSteps.veb
# With -X64 the IDE itself is made again as a program of 64 bits, with bytecode. Then crash.steps is left out, it is for native code
# With -Update the actual text is written in the tests that fail, check them after that
param(
    [string]$Filter = '*',
    [string]$Exe,
    [int]$Timeout = 60,
    [int]$Parallel = 8,
    [switch]$X64,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRunner = Join-Path (Split-Path $PSScriptRoot) 'build\run-program.ps1'
if (-not $Exe) { $Exe = Join-Path (Split-Path $PSScriptRoot) $(if ($X64) { 'bin\veb-ide-x64.exe' } else { 'bin\veb-ide.exe' }) }
if ($X64) {
    . $sRunner
    $sRoot = Split-Path $PSScriptRoot
    $oResult = Invoke-Program (Join-Path $sRoot 'bin\veb.exe') "build --x64 src\Ide\main.veb -o `"$Exe`"" $sRoot -Timeout 60
    if ($oResult.Exit -ne '0') { throw "Compile failed: $($oResult.Error)" }
}
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host '  skipped, PowerShell 7 is needed'
    exit 0
}
$aRuns = @(Get-ChildItem (Join-Path $PSScriptRoot 'ide') -Filter '*.steps' | Where-Object { $_.BaseName -like $Filter -and -not ($X64 -and $_.BaseName -eq 'crash') } | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    . $using:sRunner
    #--- the programs can be saved by a test, so each one has a folder of its own
    $sFolder = Join-Path ([IO.Path]::GetTempPath()) "veb-ide-$PID-$($_.BaseName)"
    New-Item -ItemType Directory -Force $sFolder | Out-Null
    Copy-Item (Join-Path $_.DirectoryName '*') $sFolder
    $sExpected = [IO.File]::ReadAllText($_.FullName).Replace("`r", '').TrimEnd() + "`n"
    $oResult = Invoke-Program $using:Exe "--steps $($_.Name)" $sFolder -Timeout $using:Timeout
    $sActual = $oResult.Output.Replace("`r", '').Replace("$sFolder\", '').TrimEnd() + "`n"
    if ($oResult.Exit -ne '0' -or $oResult.Error) { $sActual += "exit $($oResult.Exit) $($oResult.Error) $($oResult.Windows)`n" }
    if (Test-Path (Join-Path $sFolder '*.dmp')) { $sActual += "crash dump`n" }
    Remove-Item -Recurse $sFolder
    [pscustomobject]@{ File = $_; Expected = $sExpected; Actual = $sActual }
} | Sort-Object { $_.File.Name })
$lFailed = 0
foreach ($oRun in $aRuns) {
    if ($oRun.Actual -ceq $oRun.Expected) { continue }
    if ($Update) {
        [IO.File]::WriteAllText($oRun.File.FullName, $oRun.Actual.Replace("`n", "`r`n"))
        Write-Host "  UPDATED $($oRun.File.Name)"
        continue
    }
    $lFailed++
    Write-Host "  FAILED $($oRun.File.Name)"
    Compare-Object $oRun.Expected.Split("`n") $oRun.Actual.Split("`n") -SyncWindow 5 | ForEach-Object { "    $($_.SideIndicator) $($_.InputObject)" } | Write-Host
}
Write-Host "  $($aRuns.Count - $lFailed) passed, $lFailed failed"
exit [int]($lFailed -ne 0)
