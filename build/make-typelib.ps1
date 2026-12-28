# Makes src\Core\ComTypes.tlb from src\Core\ComTypes.odl, the types of COM for Import Library "ComTypes"
#
# It needs mktyplib.exe of Visual C++ 6.0. The result is in the repository, so the script is only for a change of the .odl
# file. build.ps1 puts the result in veb.exe
param([string]$MkTypLib = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VC98\Bin\MKTYPLIB.EXE")
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sFolder = Join-Path (Split-Path $PSScriptRoot) 'src\Core'
if (-not (Test-Path $MkTypLib)) { throw "mktyplib.exe not found: $MkTypLib. Use -MkTypLib to set its path." }
$oResult = Invoke-Program $MkTypLib '/nologo /nocpp /win32 /tlb ComTypes.tlb ComTypes.odl' $sFolder -Timeout 30
if ($oResult.Exit -ne '0') { throw "mktyplib failed: $($oResult.Output)$($oResult.Error)" }
"ComTypes.tlb, $((Get-Item (Join-Path $sFolder 'ComTypes.tlb')).Length) bytes"
