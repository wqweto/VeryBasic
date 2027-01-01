# Makes src\Core\ComTypes.tlb from src\Core\ComTypes.odl, the types of COM for Import Library "ComTypes"
#
# It needs mktyplib.exe of Visual C++ 6.0. The result is in the repository, so the script is only for a change of the .odl
# file. build.ps1 puts the result in veb.exe. With -Name test\lang\TestTypes it makes the library of the tests. Align is
# the largest distance between the fields of a UDT
param(
    [string]$Name = 'src\Core\ComTypes',
    [int]$Align = 4,
    [string]$MkTypLib = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VC98\Bin\MKTYPLIB.EXE"
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sFile = Join-Path (Split-Path $PSScriptRoot) $Name
$sFolder = Split-Path $sFile
$sName = Split-Path $sFile -Leaf
if (-not (Test-Path $MkTypLib)) { throw "mktyplib.exe not found: $MkTypLib. Use -MkTypLib to set its path." }
$oResult = Invoke-Program $MkTypLib "/nologo /nocpp /win32 /align $Align /tlb $sName.tlb $sName.odl" $sFolder -Timeout 30
if ($oResult.Exit -ne '0') { throw "mktyplib failed: $($oResult.Output)$($oResult.Error)" }
"$sName.tlb, $((Get-Item "$sFile.tlb").Length) bytes"
