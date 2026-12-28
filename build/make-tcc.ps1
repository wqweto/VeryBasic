# Compiles third_party\tinycc to veb-tcc-x86.dll in bin\Runtime, the C compiler of veb build --native, and to
# veb-tcc-x64.dll. That one has 32 bits too, but it makes code for x64
#
# Any C compiler can make the first tcc.exe: Visual Studio, GCC or TCC. That one compiles itself, and the result compiles
# the DLLs, so they are always the same. -Compiler is the path of cl.exe, gcc.exe or tcc.exe when none is found
param([string]$Compiler)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sSource = Join-Path $sRoot 'third_party\tinycc'
$sWork = Join-Path $sRoot 'bin\tcc'
$sTarget = '-DTCC_TARGET_PE -DTCC_TARGET_I386'

function Invoke-Tool([string]$Exe, [string]$Arguments, [string]$Folder = $sWork) {
    $oResult = Invoke-Program $Exe $Arguments $Folder -Timeout 120
    if ($oResult.Exit -ne '0') { throw "Compile failed: $Exe $Arguments`n$($oResult.Output)$($oResult.Error)" }
}

function Find-Compiler {
    $sWhere = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer\vswhere.exe"
    if (Test-Path $sWhere) {
        $sFound = & $sWhere -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -find 'VC\Tools\MSVC\*\bin\Hostx86\x86\cl.exe' | Select-Object -Last 1
        if ($sFound) { return $sFound }
    }
    foreach ($sName in 'gcc.exe', 'tcc.exe') {
        $oCommand = Get-Command $sName -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($oCommand) { return $oCommand.Source }
    }
    throw 'A C compiler is needed: Visual Studio, GCC or TCC. Use -Compiler to set its path.'
}

#--- the program that has every definition in files
function Build-First([string]$Path) {
    $sFirst = Join-Path $sWork 'first.exe'
    $sCode = Join-Path $sSource 'tcc.c'
    if ((Split-Path $Path -Leaf) -eq 'cl.exe') {
        $sBatch = Join-Path ($Path -replace '\\Tools\\MSVC\\.*$', '') 'Auxiliary\Build\vcvarsall.bat'
        $sCommand = "call `"$sBatch`" x86 >nul && cl /nologo /O2 /W0 /MT /GS- $($sTarget.Replace('-D', '/D')) /I. /Fe:first.exe `"$sCode`""
        Invoke-Tool $env:ComSpec "/s /c `"$sCommand`""
    } else {
        Invoke-Tool $Path "$sTarget -w -I. -o `"$sFirst`" `"$sCode`""
    }
    $sFirst
}

#--- the functions that code of TCC calls, only for its own programs
function Build-Library([string]$Tcc) {
    $aObjects = foreach ($sFile in 'lib\libtcc1.c', 'win32\lib\crt1.c', 'win32\lib\dllcrt1.c', 'win32\lib\dllmain.c', 'win32\lib\chkstk.S', 'lib\alloca.S') {
        $sObject = [IO.Path]::GetFileNameWithoutExtension($sFile) + '.o'
        Invoke-Tool $Tcc "$sInclude -c -o $sObject `"$sSource\$sFile`""
        $sObject
    }
    Invoke-Tool $Tcc "-ar lib\libtcc1.a $aObjects"
}

if (Test-Path $sWork) { Get-ChildItem $sWork | Remove-Item -Recurse }
New-Item -ItemType Directory -Force (Join-Path $sWork 'lib') | Out-Null
Copy-Item (Join-Path $sSource 'win32\lib\*.def') (Join-Path $sWork 'lib')
New-Item -ItemType Directory -Force (Join-Path $sRoot 'bin\Runtime') | Out-Null
$sVersion = [IO.File]::ReadAllText((Join-Path $sSource 'VERSION')).Trim()
[IO.File]::WriteAllText((Join-Path $sWork 'config.h'), "#define TCC_VERSION `"$sVersion`"`n")
$sInclude = "-B. -nostdinc -I. -I`"$sSource\include`" -I`"$sSource\win32\include`" -I`"$sSource\win32\include\winapi`""
$sFirst = Build-First $(if ($Compiler) { (Resolve-Path $Compiler).Path } else { Find-Compiler })
Build-Library $sFirst
Invoke-Tool $sFirst "$sInclude -DC2STR -o c2str.exe `"$sSource\conftest.c`""
Invoke-Tool (Join-Path $sWork 'c2str.exe') "`"$sSource\include\tccdefs.h`" tccdefs_.h"
Invoke-Tool $sFirst "$sInclude $sTarget -DCONFIG_TCC_PREDEFS=1 -o tcc.exe `"$sSource\tcc.c`""
$sTcc = Join-Path $sWork 'tcc.exe'
Build-Library $sTcc
foreach ($sPlatform in 'x86', 'x64') {
    $sCode = $(if ($sPlatform -eq 'x64') { '-DTCC_TARGET_PE -DTCC_TARGET_X86_64' } else { $sTarget })
    Invoke-Tool $sTcc "$sInclude -I`"$sSource`" $sCode -DCONFIG_TCC_PREDEFS=1 -DCONFIG_TCCDIR=\`"\`" -shared -o veb-tcc-$sPlatform.dll `"$sRoot\src\Native\veb-tcc.c`""
    Copy-Item (Join-Path $sWork "veb-tcc-$sPlatform.dll") (Join-Path $sRoot 'bin\Runtime') -Force
}
Copy-Item (Join-Path $sSource 'COPYING') (Join-Path $sRoot 'bin\Runtime\veb-tcc-license.txt') -Force
exit 0