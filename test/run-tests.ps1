# Runs every *.test file below this folder and compares output and exit code
#
# A test is a UTF-8 text file. The command runs in the folder of the test:
#   args: arguments for veb.exe
#   exit: expected exit code, 0 if missing
#   --- output
#   expected standard output
#   --- error
#   expected standard error, empty if missing
param(
    [string]$Filter = '*',
    [string]$Exe,
    [int]$Timeout = 20
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
if (-not $Exe) { $Exe = Join-Path (Split-Path $PSScriptRoot) 'bin\veb.exe' }
if (-not (Test-Path $Exe)) { throw "Not found: $Exe. Run build\build.cmd first." }

function Read-Test([string]$Path) {
    $oTest = @{ args = ''; exit = '0'; output = @(); error = @() }
    $sSection = ''
    foreach ($sLine in [IO.File]::ReadAllLines($Path)) {
        if ($sLine -match '^--- (output|error)$') {
            $sSection = $Matches[1]
        } elseif ($sSection -ne '') {
            $oTest[$sSection] += $sLine
        } elseif ($sLine -match '^(args|exit):\s*(.*)$') {
            $oTest[$Matches[1]] = $Matches[2]
        } elseif ($sLine.Trim() -ne '') {
            throw "${Path}: Unknown line '$sLine'"
        }
    }
    $oTest
}

function Format-Output([string[]]$Lines) {
    ($Lines -join "`n").Replace("`r", '').TrimEnd("`n")
}

function Invoke-Veb([string]$Arguments, [string]$Folder) {
    $oInfo = New-Object Diagnostics.ProcessStartInfo
    $oInfo.FileName = $env:ComSpec
    #--- the code page makes redirected output UTF-8
    $oInfo.Arguments = "/d /s /c `"chcp 65001>nul & `"$Exe`" $Arguments`""
    $oInfo.WorkingDirectory = $Folder
    $oInfo.UseShellExecute = $false
    $oInfo.CreateNoWindow = $true
    $oInfo.RedirectStandardOutput = $true
    $oInfo.RedirectStandardError = $true
    $oInfo.StandardOutputEncoding = New-Object Text.UTF8Encoding $false
    $oInfo.StandardErrorEncoding = New-Object Text.UTF8Encoding $false
    $oProcess = [Diagnostics.Process]::Start($oInfo)
    $oOutput = $oProcess.StandardOutput.ReadToEndAsync()
    $oError = $oProcess.StandardError.ReadToEndAsync()
    if (-not $oProcess.WaitForExit($Timeout * 1000)) {
        & taskkill.exe /f /t /pid $oProcess.Id | Out-Null
        return @{ exit = 'timeout'; output = ''; error = '' }
    }
    $oProcess.WaitForExit()
    @{ exit = [string]$oProcess.ExitCode; output = Format-Output $oOutput.Result; error = Format-Output $oError.Result }
}

$lPassed = 0
$lFailed = 0
foreach ($oFile in @(Get-ChildItem $PSScriptRoot -Recurse -Filter '*.test' | Where-Object { $_.BaseName -like $Filter } | Sort-Object FullName)) {
    $oTest = Read-Test $oFile.FullName
    $oResult = Invoke-Veb $oTest.args $oFile.DirectoryName
    $aProblems = @()
    foreach ($sPart in 'exit', 'output', 'error') {
        $sExpected = Format-Output $oTest[$sPart]
        if ($oResult[$sPart] -cne $sExpected) {
            $aProblems += "    $sPart expected:", $sExpected, "    $sPart actual:", $oResult[$sPart]
        }
    }
    if ($aProblems.Count -eq 0) {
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
