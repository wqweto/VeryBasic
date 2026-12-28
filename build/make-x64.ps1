# Compiles veb.exe again as a program for x64, bin\veb-x64.exe, which runs and debugs programs of 64 bits
# -Compiler is an optimizing C compiler. When it is not installed the one that comes with veb is used
param([string]$Compiler = 'vs')
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sVeb = Join-Path $sRoot 'bin\veb.exe'
$sFolder = Join-Path $sRoot 'bin\veb-x64'
& (Join-Path $PSScriptRoot 'convert-core.ps1') -Folder $sFolder
if ($LASTEXITCODE -ne 0) { throw 'The source has errors' }
$sProject = [IO.File]::ReadAllText((Join-Path $sRoot 'src\Cli\veb.vbp'))
$sVersion = ('Major', 'Minor', 'Revision' | ForEach-Object { [regex]::Match($sProject, "(?m)^${_}Ver=(\d+)").Groups[1].Value }) -join '.'
$sIcon = Join-Path $sRoot 'src\Cli\veb.ico'
[IO.File]::AppendAllText((Join-Path $sFolder 'mdMain.veb'), "Attribute App.Version = `"$sVersion`"`r`nAttribute App.Title = `"veb`"`r`nAttribute App.ProductName = `"VeryBasic`"`r`nAttribute App.Icon = `"$sIcon`"`r`n")
$sCommand = "build mdMain.veb --x64 --memory -o `"$(Join-Path $sRoot 'bin\veb-x64.exe')`" --cc"
$oResult = Invoke-Program $sVeb "$sCommand `"$Compiler`"" $sFolder -Timeout 280
if ($oResult.Error -like '*cannot find the C compiler*') {
    Write-Host "  $Compiler is not installed"
    $oResult = Invoke-Program $sVeb "$sCommand tcc" $sFolder -Timeout 280
}
if ($oResult.Exit -ne '0') { throw "Compile failed: $($oResult.Error)" }
exit 0