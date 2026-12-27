# Generates the opcode files, compiles all VB6 projects into bin and runs the tests
param(
    [string]$Vb6 = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE",
    [switch]$NoTest
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sBin = Join-Path $sRoot 'bin'
$aProjects = @(
    @{ Project = 'src\Cli\veb.vbp'; Output = 'veb.exe'; Subsystem = 3 }
)

function Get-Subsystem([string]$Path) {
    $baFile = [IO.File]::ReadAllBytes($Path)
    [BitConverter]::ToUInt16($baFile, [BitConverter]::ToInt32($baFile, 0x3C) + 24 + 68)
}

if (-not (Test-Path $Vb6)) { throw "VB6 not found: $Vb6. Use -Vb6 to set its path." }
if (-not (Test-Path $sBin)) { New-Item -ItemType Directory $sBin | Out-Null }

Write-Host 'Opcodes'
& (Join-Path $PSScriptRoot 'make-opcodes.ps1')
Write-Host 'Built-in functions'
& (Join-Path $PSScriptRoot 'make-builtins.ps1')

foreach ($oItem in $aProjects) {
    Write-Host "Compile $($oItem.Project)"
    $sProject = Join-Path $sRoot $oItem.Project
    $sOutput = Join-Path $sBin $oItem.Output
    $sLog = [IO.Path]::ChangeExtension($sOutput, '.log')
    foreach ($sFile in $sOutput, $sLog) {
        if (Test-Path $sFile) { Remove-Item $sFile }
    }
    $oResult = Invoke-Program $Vb6 "/make `"$sProject`" /out `"$sLog`" /outdir `"$sBin`"" $sRoot -Timeout 120
    if ($oResult.Exit -ne '0' -or -not (Test-Path $sOutput)) {
        $oResult.Error | Write-Host
        if (Test-Path $sLog) { Get-Content $sLog | Write-Host }
        throw "Compile failed: $($oItem.Project)"
    }
    if ((Get-Subsystem $sOutput) -ne $oItem.Subsystem) { throw "Wrong subsystem: $sOutput" }
}

if (-not $NoTest) {
    Write-Host 'Tests'
    & (Join-Path $sRoot 'test\run-tests.ps1')
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
Write-Host 'Done'
exit 0
