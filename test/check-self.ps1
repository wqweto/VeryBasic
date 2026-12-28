# Makes veb.exe with veb itself as native code and runs all tests with it
#
# The new compiler has to write the same C code for its own source as the one that VB6 makes. With -Exe another veb.exe
# builds it, with the stub in its folder
param(
    [string]$Compiler = 'vs',
    [string]$Exe,
    [int]$Parallel = 8,
    [int]$Timeout = 180
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sVeb = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot 'bin\veb.exe' })
$sFolder = Join-Path $sRoot "bin\self-$(if ($Exe) { (Split-Path (Split-Path $sVeb) -Leaf) + '-' })$([IO.Path]::GetFileNameWithoutExtension($Compiler))"
New-Item -ItemType Directory -Force $sFolder | Out-Null
$sSelf = Join-Path $sFolder 'veb.exe'

function Invoke-Build([string]$Exe, [string]$Arguments) {
    $oResult = Invoke-Program $Exe "build $Arguments" $sFolder -Timeout $Timeout
    if ($oResult.Exit -ne '0') {
        Write-Host "  FAILED $Exe $Arguments, exit code $($oResult.Exit)"
        Write-Host "$($oResult.Output)$($oResult.Error)"
        exit 1
    }
}

#--- each source has its own files, an antivirus program can still hold the ones before
function Compare-Code([string]$Source, [string]$Name) {
    Invoke-Build $sVeb "$Source --emit-c $Name-first.c"
    Invoke-Build $sSelf "$Source --emit-c $Name-second.c"
    if ((Get-FileHash (Join-Path $sFolder "$Name-first.c")).Hash -ne (Get-FileHash (Join-Path $sFolder "$Name-second.c")).Hash) {
        Write-Host "  FAILED $Name-first.c and $Name-second.c in $sFolder are different"
        exit 1
    }
}

& (Join-Path $sRoot 'build\convert-core.ps1') -Folder $sFolder
if ($LASTEXITCODE -ne 0) { exit 1 }
Invoke-Build $sVeb "mdMain.veb --cc `"$Compiler`" -o `"$sSelf`""
Compare-Code 'mdMain.veb' 'compiler'
if ($Exe) {
    #--- nothing of VB6 is left then: the compiler, its stub and the source of the stub are all from VeryBasic
    New-Item -ItemType Directory -Force (Join-Path $sFolder 'Runtime') | Out-Null
    Copy-Item (Join-Path (Split-Path $sVeb) 'Runtime\stub-x86.*') (Join-Path $sFolder 'Runtime') -Force
    Compare-Code '..\stub-source\program\mdStub.veb --runtime' 'stub-exe'
    Compare-Code '..\stub-source\library\mdStubLibrary.veb --runtime --dll' 'stub-dll'
}
Write-Host '  the same C code'
if ($Exe) {
    #--- this one compresses with cabinet.dll
    & (Join-Path $PSScriptRoot 'check-res.ps1') -Exe $sSelf -Vb6 'none'
    if ($LASTEXITCODE -ne 0) { exit 1 }
}
& (Join-Path $PSScriptRoot 'run-tests.ps1') -Exe $sSelf -Native -Parallel $Parallel
exit $LASTEXITCODE