# Runs every *.test file below this folder and compares output and exit code
#
# A test is a UTF-8 text file. The command runs in the folder of the test:
#   args: arguments for veb.exe
#   exit: expected exit code, 0 if missing
#   input: text for the standard input, \n starts a new line. A longer one follows after --- input
#   vb6: no, if compare-programs.ps1 has to skip the test
#   x64: no, if -X64 and check-build.ps1 -X64 have to skip it
#   self: no, if -Self has to skip it
#   leaks: no, if check-leaks.ps1 has to skip it
#   native: no, if check-self.ps1 has to skip it
#   own: no, if check-build.ps1 has to skip it with the stubs that do not use msvbvm60.dll
#   --- output
#   expected standard output
#   --- error
#   expected standard error, empty if missing
# Several tests run at once, in Windows PowerShell only one
# With -Self Core is compiled by itself and the tests run on this second VM, which runs on the first one
# With -X64 the tests run on veb-x64.exe
# With -Folder only the tests below this folder
# With -Update the actual results are written in the tests that fail, check them after that
param(
    [string]$Filter = '*',
    [string]$Folder = '.',
    [string]$Exe,
    [int]$Timeout = 20,
    [int]$Parallel = 8,
    [switch]$Self,
    [switch]$X64,
    [switch]$Native,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path $PSScriptRoot) "build\run-program.ps1")
if (-not $Exe) { $Exe = Join-Path (Split-Path $PSScriptRoot) $(if ($X64) { 'bin\veb-x64.exe' } else { 'bin\veb.exe' }) }
if (-not (Test-Path $Exe)) { throw "Not found: $Exe. Run build\build.cmd first." }

$sSelf = $(if ($Self) { "run `"$(Join-Path (Split-Path $PSScriptRoot) 'bin\core\mdMain.veb')`" " })

if ($Self) {
    & (Join-Path (Split-Path $PSScriptRoot) "build\convert-core.ps1")
    if ($LASTEXITCODE -ne 0) { exit 1 }
}

function Read-Test([string]$Path) {
    $oTest = @{ args = ''; exit = '0'; input = ''; vb6 = ''; x64 = ''; self = ''; leaks = ''; native = ''; own = ''; output = @(); error = @() }
    $sSection = ''
    foreach ($sLine in [IO.File]::ReadAllLines($Path)) {
        if ($sLine -match '^--- (input|output|error)$') {
            $sSection = $Matches[1]
        } elseif ($sSection -eq 'input') {
            $oTest.input += "$sLine`n"
        } elseif ($sSection -ne '') {
            $oTest[$sSection] += $sLine
        } elseif ($sLine -match '^(args|exit|input|vb6|x64|self|leaks|native|own):\s*(.*)$') {
            $oTest[$Matches[1]] = $(if ($Matches[1] -eq 'input') { $Matches[2].Replace('\n', "`n") } else { $Matches[2] })
        } elseif ($sLine.Trim() -ne '') {
            throw "${Path}: Unknown line '$sLine'"
        }
    }
    $oTest
}

function Format-Output([string[]]$Lines) {
    ($Lines -join "`n").Replace("`r", '').TrimEnd("`n")
}

$lPassed = 0
$lFailed = 0
$aTests = @(foreach ($oFile in Get-ChildItem (Join-Path $PSScriptRoot $Folder) -Recurse -Filter '*.test' | Where-Object { $_.BaseName -like $Filter } | Sort-Object FullName) {
    $oTest = Read-Test $oFile.FullName
    if ($Self -and $oTest.self -eq "no") { continue }
    if ($X64 -and $oTest.x64 -eq "no") { continue }
    if ($Native -and $oTest.native -eq "no") { continue }
    #--- the code page makes redirected output UTF-8
    $sArguments = "/d /s /c `"chcp 65001>nul & `"$Exe`" $sSelf$($oTest.args)`""
    [pscustomobject]@{ File = $oFile; Test = $oTest; Arguments = $sArguments; Input = $oTest.input.Replace("`n", "`r`n") }
})
$sLibrary = Join-Path (Split-Path $PSScriptRoot) "build\run-program.ps1"
if ($PSVersionTable.PSVersion.Major -ge 7) {
    $aRuns = @($aTests | ForEach-Object -ThrottleLimit $Parallel -Parallel {
        . $using:sLibrary
        $oResult = Invoke-Program $env:ComSpec $_.Arguments $_.File.DirectoryName -InputText $_.Input -Timeout $using:Timeout
        [pscustomobject]@{ File = $_.File; Test = $_.Test; Result = $oResult }
    } | Sort-Object { $_.File.FullName })
} else {
    $aRuns = @(foreach ($oItem in $aTests) {
        $oResult = Invoke-Program $env:ComSpec $oItem.Arguments $oItem.File.DirectoryName -InputText $oItem.Input -Timeout $Timeout
        [pscustomobject]@{ File = $oItem.File; Test = $oItem.Test; Result = $oResult }
    })
}
foreach ($oRun in $aRuns) {
    $oFile = $oRun.File
    $oTest = $oRun.Test
    $oResult = $oRun.Result
    $aProblems = @()
    foreach ($sPart in 'exit', 'output', 'error') {
        $sExpected = Format-Output $oTest[$sPart]
        $sActual = Format-Output $oResult[$sPart]
        if ($sActual -cne $sExpected) {
            $aProblems += "    $sPart expected:", $sExpected, "    $sPart actual:", $sActual
        }
    }
    if ($aProblems.Count -ne 0 -and $Update) {
        $aLines = @([IO.File]::ReadAllLines($oFile.FullName) | Where-Object { $_ -match "^(args|input|vb6|x64|self|leaks|native):" })
        if ($oResult.Exit -ne "0") { $aLines += "exit: $($oResult.Exit)" }
        if ($oTest.input -ne '' -and -not ($aLines -match '^input:')) {
            $aLines += @('--- input') + $oTest.input.TrimEnd("`n").Split("`n")
        }
        foreach ($sPart in "output", "error") {
            $sActual = Format-Output $oResult[$sPart]
            if ($sActual -ne "") { $aLines += @("--- $sPart") + $sActual.Split("`n") }
        }
        [IO.File]::WriteAllText($oFile.FullName, ($aLines -join "`r`n") + "`r`n")
        Write-Host "  UPDATED $($oFile.FullName.Substring($PSScriptRoot.Length + 1))"
        $lPassed++
    } elseif ($aProblems.Count -eq 0) {
        $lPassed++
    } else {
        $lFailed++
        Write-Host "  FAILED $($oFile.FullName.Substring($PSScriptRoot.Length + 1))"
        $aProblems | Write-Host
    }
}
Write-Host "  $lPassed passed, $lFailed failed"
if ($lFailed -ne 0 -or $lPassed -eq 0) { exit 1 }
exit 0
