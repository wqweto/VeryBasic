# Converts the source of the stub and of the runtime without msvbvm60.dll to .veb files in bin\runtime, compiles them to
# bin\own\stub.exe with bin\veb.exe and puts a copy of the compiler beside it, which then builds with this stub
param([string]$Folder, [string]$Compiler = 'vs', [switch]$NoCompile)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$sFolder = $(if ($Folder) { $Folder } else { Join-Path $sRoot 'bin\runtime' })
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder -Filter *.veb | Remove-Item
$sProject = Join-Path $sRoot 'src\Stub\stub.vbp'
$aFiles = @(Select-String -Path $sProject -Pattern '^(?:Module=\w+; |Class=(?!cCompiled;)\w+; )(.+)$' | ForEach-Object { Join-Path (Split-Path $sProject) $_.Matches[0].Groups[1].Value })
$aFiles += @(Get-ChildItem (Join-Path $sRoot 'src\Runtime') -Filter *.bas | ForEach-Object { $_.FullName })
$aNames = @()
foreach ($sFile in $aFiles) {
    $sText = [IO.File]::ReadAllText($sFile)
    $sName = [IO.Path]::GetFileNameWithoutExtension($sFile)
    if ([IO.Path]::GetExtension($sFile) -eq '.cls') {
        $sText = [regex]::Replace($sText, '(?s)^VERSION 1\.0 CLASS.*?\r\nEND\r\n', '')
        $sText = [regex]::Replace($sText, '(?m)^Option Explicit\r\n', '')
        $sText = "Class $sName`r`n$($sText.TrimEnd())`r`nEnd Class`r`n"
    }
    [IO.File]::WriteAllText((Join-Path $sFolder "$sName.veb"), "#Const STUB = 1`r`n#Const OWN = 1`r`n$sText", [Text.Encoding]::ASCII)
    if ($sName -ne 'mdStub') {
        $aNames += "Import `"$sName.veb`"`r`n"
    }
}
[IO.File]::AppendAllText((Join-Path $sFolder 'mdStub.veb'), -join $aNames)
Write-Host "  $($aFiles.Count) files"
if (-not $NoCompile) {
    . (Join-Path $PSScriptRoot 'run-program.ps1')
    $sOwn = Join-Path $sRoot 'bin\own'
    New-Item -ItemType Directory -Force $sOwn | Out-Null
    $oResult = Invoke-Program (Join-Path $sRoot 'bin\veb.exe') "build `"$(Join-Path $sFolder 'mdStub.veb')`" --runtime --cc $Compiler -o `"$(Join-Path $sOwn 'stub.exe')`"" $sRoot -Timeout 280
    if ($oResult.Exit -ne '0') { throw "Compile failed: $($oResult.Error)" }
    Copy-Item (Join-Path $sRoot 'bin\veb.exe') $sOwn -Force
}
