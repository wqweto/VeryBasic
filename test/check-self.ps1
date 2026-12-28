# Makes veb.exe with veb itself as native code and runs all tests with it
#
# The new compiler has to write the same C code for its own source as the one that VB6 makes
param(
    [string]$Compiler = 'vs',
    [int]$Parallel = 4,
    [int]$Timeout = 180
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sFolder = Join-Path $sRoot "bin\self-$([IO.Path]::GetFileNameWithoutExtension($Compiler))"
New-Item -ItemType Directory -Force $sFolder | Out-Null
$sVeb = Join-Path $sRoot 'bin\veb.exe'
$sSelf = Join-Path $sFolder 'veb.exe'

function Invoke-Build([string]$Exe, [string]$Arguments) {
    $oResult = Invoke-Program $Exe "build mdMain.veb $Arguments" $sFolder -Timeout $Timeout
    if ($oResult.Exit -ne '0') {
        Write-Host "  FAILED $Exe $Arguments, exit code $($oResult.Exit)"
        Write-Host "$($oResult.Output)$($oResult.Error)"
        exit 1
    }
}

& (Join-Path $sRoot 'build\convert-core.ps1') -Folder $sFolder
if ($LASTEXITCODE -ne 0) { exit 1 }
Invoke-Build $sVeb "--cc `"$Compiler`" -o `"$sSelf`""
Invoke-Build $sVeb '--emit-c first.c'
Invoke-Build $sSelf '--emit-c second.c'
$sFirst = (Get-FileHash (Join-Path $sFolder 'first.c')).Hash
if ($sFirst -ne (Get-FileHash (Join-Path $sFolder 'second.c')).Hash) {
    Write-Host "  FAILED first.c and second.c in $sFolder are different"
    exit 1
}
Write-Host '  the same C code'
& (Join-Path $PSScriptRoot 'run-tests.ps1') -Exe $sSelf -Native -Parallel $Parallel
exit $LASTEXITCODE