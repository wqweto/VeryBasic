# Works with the window of the debugger as every *.steps file in the window folder tells
#
# The first line has the program, "program: <file>". After it come the steps of window-driver.ps1, each after "> ",
# with what the window has to show
# With -Update the actual text is written in the tests that fail, check them after that
param(
    [string]$Filter = '*',
    [string]$Exe,
    [int]$Timeout = 30,
    [int]$Parallel = 4,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
if (-not $Exe) { $Exe = Join-Path (Split-Path $PSScriptRoot) 'bin\veb.exe' }
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Host '  skipped, PowerShell 7 is needed'
    exit 0
}
$sDriver = Join-Path $PSScriptRoot 'window-driver.ps1'
$aRuns = @(Get-ChildItem (Join-Path $PSScriptRoot 'window') -Filter '*.steps' | Where-Object { $_.BaseName -like $Filter } | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    . $using:sDriver
    $aLines = [IO.File]::ReadAllLines($_.FullName)
    $sProgram = Join-Path $_.DirectoryName ($aLines[0] -replace '^program: ', '')
    $aSteps = @($aLines | Where-Object { $_.StartsWith('> ') } | ForEach-Object { $_.Substring(2) })
    $oResult = Invoke-DebugWindow $using:Exe $sProgram $_.BaseName $aSteps $using:Timeout
    $sActual = $aLines[0] + "`n" + $oResult.Output.TrimEnd() + "`n"
    if ($oResult.Exit -ne '0' -or $oResult.Error) { $sActual += "exit $($oResult.Exit) $($oResult.Error) $($oResult.Windows)`n" }
    [pscustomobject]@{ File = $_; Expected = ($aLines -join "`n").TrimEnd() + "`n"; Actual = $sActual }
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
