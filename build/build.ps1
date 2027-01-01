# Generates the opcode files, compiles all VB6 projects into bin and runs the short tests: the language, the IDE and built files
#
# With -AllTests it runs all of them, also with Core on its own VM, veb-x64.exe, native code, other compilers, leaks and VB6 programs,
# and the IDE is made with an optimizing compiler, as in a release
param(
    [string]$Vb6 = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE",
    [switch]$NoTest,
    [switch]$AllTests
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sBin = Join-Path $sRoot 'bin'
$sRegister = Join-Path $env:windir 'SysWOW64\regsvr32.exe'
if (-not (Test-Path $sRegister)) { $sRegister = Join-Path $env:windir 'System32\regsvr32.exe' }
$aProjects = @(
    @{ Project = 'src\Cli\veb.vbp'; Output = 'veb.exe'; Subsystem = 3 }
    @{ Project = 'src\Stub\stub.vbp'; Output = 'Runtime\stub-x86.exe'; Subsystem = 3 }
    @{ Project = 'src\Stub\library.vbp'; Output = 'Runtime\stub-x86.dll'; Subsystem = 2 }
)

function Get-Subsystem([string]$Path) {
    $baFile = [IO.File]::ReadAllBytes($Path)
    [BitConverter]::ToUInt16($baFile, [BitConverter]::ToInt32($baFile, 0x3C) + 24 + 68)
}

if (-not (Test-Path $Vb6)) { throw "VB6 not found: $Vb6. Use -Vb6 to set its path." }
New-Item -ItemType Directory -Force (Join-Path $sBin 'Runtime') | Out-Null

Write-Host 'Opcodes'
& (Join-Path $PSScriptRoot 'make-opcodes.ps1')
Write-Host 'Built-in functions'
& (Join-Path $PSScriptRoot 'make-builtins.ps1')
function Invoke-Vb6($oItem) {
    $sProject = Join-Path $sRoot $oItem.Project
    $sOutput = Join-Path $sBin $oItem.Output
    $sLog = Join-Path $sBin "$([IO.Path]::GetFileNameWithoutExtension($oItem.Project)).log"
    foreach ($sFile in $sOutput, $sLog) {
        if (Test-Path $sFile) { Remove-Item $sFile }
    }
    $oResult = Invoke-Program $Vb6 "/make `"$sProject`" /out `"$sLog`" /outdir `"$(Split-Path $sOutput)`"" $sRoot -Timeout 120
    if ($oResult.Exit -ne '0' -or -not (Test-Path $sOutput)) {
        $oResult.Error | Write-Host
        if (Test-Path $sLog) { Get-Content $sLog | Write-Host }
        throw "Compile failed: $($oItem.Project)"
    }
    if ((Get-Subsystem $sOutput) -ne $oItem.Subsystem) { throw "Wrong subsystem: $sOutput" }
    if ($sOutput -like '*.dll') {
        Remove-Item ([IO.Path]::ChangeExtension($sOutput, '.exp')), ([IO.Path]::ChangeExtension($sOutput, '.lib')) -ErrorAction SilentlyContinue
        #--- VB6 registers each DLL that it makes, but nobody uses the class of the stub
        $oResult = Invoke-Program $sRegister "/u /s `"$sOutput`"" $sBin
        if ($oResult.Exit -ne '0') { Write-Host "Cannot remove the registration of $sOutput" }
    }
}

#--- the standard library, made by the program that has it inside. The hash tells if it is another one now
function Update-Library {
    $oResult = Invoke-Program (Join-Path $sBin 'veb.exe') 'res library.veb' (Join-Path $sRoot 'src\Core')
    if ($oResult.Exit -ne '0') { throw "Cannot make library.res: $($oResult.Error)" }
    (Get-FileHash (Join-Path $sRoot 'src\Core\library.res')).Hash
}

foreach ($oItem in $aProjects) {
    Write-Host "Compile $($oItem.Project)"
    $sLibrary = Join-Path $sRoot 'src\Core\library.res'
    $sHash = $(if (Test-Path $sLibrary) { (Get-FileHash $sLibrary).Hash })
    Invoke-Vb6 $oItem
    if ($oItem.Output -eq 'veb.exe') {
        if ((Update-Library) -ne $sHash) {
            Write-Host "Compile $($oItem.Project) with the new standard library"
            Invoke-Vb6 $oItem
        }
        $oResult = Invoke-Program (Join-Path $sBin 'veb.exe') 'res stub.veb' (Join-Path $sRoot 'src\Stub')
        if ($oResult.Exit -ne '0') { throw "Cannot make stub.res: $($oResult.Error)" }
    }
}

Write-Host 'Icons'
& (Join-Path $PSScriptRoot 'make-icons.ps1')

Write-Host 'Compile the C compiler'
& (Join-Path $PSScriptRoot 'make-tcc.ps1')

#--- native code. The one of a release is optimized, and all tests run with it
Write-Host 'Compile src\Ide\main.veb'
$oResult = Invoke-Program (Join-Path $sBin 'veb.exe') "build src\Ide\main.veb $(if ($AllTests) { '--native llvm' } else { '--native' }) -o `"$(Join-Path $sBin 'veb-ide.exe')`"" $sRoot -Timeout 180
if ($oResult.Exit -ne '0') { throw "Compile failed: $($oResult.Error)" }
$oResult.Output.TrimEnd().Split("`n") | Select-Object -Skip 1 | ForEach-Object { "  $_" } | Write-Host

Write-Host 'Compile the stubs without msvbvm60.dll, for x86 and x64, and veb-x64.exe'
$oStart = New-Object Diagnostics.ProcessStartInfo (Get-Process -Id $PID).Path, "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'make-x64.ps1')`""
$oStart.UseShellExecute = $false
$oStart.WorkingDirectory = $sRoot
$oProgram = [Diagnostics.Process]::Start($oStart)
& (Join-Path $PSScriptRoot 'make-runtime.ps1')
$oProgram.WaitForExit()
if ($oProgram.ExitCode -ne 0) { throw 'Compile failed: veb-x64.exe' }

if (-not $NoTest) {
    #--- four checks run at the same time, each in its own process with at most two programs
    $lMaximum = 4
    $sShell = (Get-Process -Id $PID).Path
    $cStarted = New-Object Collections.ArrayList
    $aScripts = 'test\check-own.ps1', 'test\check-ide.ps1 -Parallel 2', 'test\check-build.ps1 -Extra -Parallel 2', 'test\check-build.ps1 -Extra -X64 -Parallel 2', 'test\check-build.ps1 -Compiler tcc -Parallel 2'
    if ($AllTests) {
        $aScripts = 'test\check-own.ps1', 'test\run-tests.ps1 -Self -Timeout 120 -Parallel 2', 'test\run-tests.ps1 -X64 -Parallel 2', 'test\check-self.ps1 -Parallel 2', 'test\check-self.ps1 -Compiler clang -Parallel 2', 'test\check-leaks.ps1 -Timeout 90 -Parallel 2', 'test\check-leaks.ps1 -X64 -Timeout 90 -Parallel 2', 'test\check-leaks.ps1 -Native -Timeout 90 -Parallel 2', 'test\check-leaks.ps1 -Native -X64 -Timeout 90 -Parallel 2', 'test\check-ide.ps1 -Parallel 2', 'test\check-ide.ps1 -X64 -Parallel 2', 'test\check-build.ps1 -Parallel 2', 'test\check-build.ps1 -Compiler tcc -Parallel 2', 'test\check-build.ps1 -X64 -Parallel 2', 'test\check-build.ps1 -X64 -Compiler tcc -Parallel 2', 'test\check-build.ps1 -X64 -Compiler vs -Parallel 2', 'test\check-build.ps1 -X64 -Compiler tcc -Exe bin\veb-x64.exe -Parallel 2', 'test\check-self.ps1 -Compiler tcc -Parallel 2', 'test\check-tcc.ps1', 'test\check-build.ps1 -Compiler vs -Parallel 2', 'test\check-build.ps1 -Compiler clang -Parallel 2', 'test\check-build.ps1 -X64 -Compiler clang -Parallel 2', 'test\check-build.ps1 -Exe bin\own\veb.exe -Parallel 2', 'test\check-import.ps1 -Parallel 2', 'test\check-threads.ps1', 'test\check-threads.ps1 -X64 -Compiler vs', 'test\check-threads.ps1 -Compiler clang', "test\check-res.ps1 -Vb6 '$Vb6'; if (`$LASTEXITCODE -eq 0) { test\check-res.ps1 -Vb6 '$Vb6' -Exe bin\own\veb.exe }", "test\check-library.ps1 -X64; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -X64 -Compiler vs }; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -X64 -Compiler tcc }; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -X64 -Compiler clang }", "test\check-library.ps1 -Vb6 '$Vb6'; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -Vb6 '$Vb6' -Compiler vs }; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -Vb6 '$Vb6' -Compiler tcc }; if (`$LASTEXITCODE -eq 0) { test\check-library.ps1 -Vb6 '$Vb6' -Compiler clang }", "test\check-library.ps1 -Vb6 '$Vb6' -Exe bin\own\veb.exe"
    }
    $aChecks = foreach ($sScript in $aScripts) {
        while ($true) {
            $aRunning = @($cStarted | Where-Object { -not $_.HasExited })
            if ($aRunning.Count -lt $lMaximum) { break }
            Start-Sleep -Milliseconds 200
        }
        $oStart = New-Object Diagnostics.ProcessStartInfo $sShell, "-NoProfile -ExecutionPolicy Bypass -Command `"`$ErrorActionPreference = 'Stop'; .\$sScript; exit `$LASTEXITCODE`""
        $oStart.UseShellExecute = $false
        $oStart.RedirectStandardOutput = $true
        $oStart.WorkingDirectory = $sRoot
        $oProcess = [Diagnostics.Process]::Start($oStart)
        [void]$cStarted.Add($oProcess)
        [pscustomobject]@{ Script = $sScript; Process = $oProcess; Output = $oProcess.StandardOutput.ReadToEndAsync() }
    }
    $lFailed = 0
    foreach ($oCheck in $aChecks) {
        $oCheck.Process.WaitForExit()
        Write-Host $oCheck.Script
        Write-Host $oCheck.Output.Result.TrimEnd()
        if ($oCheck.Process.ExitCode -ne 0) { $lFailed++ }
    }
    if ($lFailed -ne 0) { exit 1 }
}
Write-Host 'Done'
exit 0
