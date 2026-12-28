# Compiles the stubs again without msvbvm60.dll: converts their source and the runtime to .veb files in bin\runtime and
# builds bin\own\stub.exe and stub.dll with bin\veb.exe. The copy of the compiler beside them then builds with these stubs
# -Compiler is an optimizing C compiler. When it is not installed the one that comes with veb is used
param([string]$Compiler = 'vs', [switch]$NoCompile)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sOwn = Join-Path $sRoot 'bin\own'
New-Item -ItemType Directory -Force $sOwn | Out-Null

#--- the class that only VB6 needs and the one that calls compiled code are left out
function Convert-Source([string]$Project, [string]$Start, [string]$Constants, [string]$Folder) {
    New-Item -ItemType Directory -Force $Folder | Out-Null
    Get-ChildItem $Folder -Filter *.veb | Remove-Item
    $sProject = Join-Path $sRoot $Project
    $aFiles = @(Select-String -Path $sProject -Pattern '^(?:Module|Class)=(?!cCompiled;|cStub;)\w+; (.+)$' | ForEach-Object { Join-Path (Split-Path $sProject) $_.Matches[0].Groups[1].Value })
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
        [IO.File]::WriteAllText((Join-Path $Folder "$sName.veb"), "$Constants$sText", [Text.Encoding]::ASCII)
        if ($sName -ne $Start) {
            $aNames += "Import `"$sName.veb`"`r`n"
        }
    }
    [IO.File]::AppendAllText((Join-Path $Folder "$Start.veb"), -join $aNames)
    Write-Host "  $($aFiles.Count) files of $Project"
}

$sFolder = Join-Path $sRoot 'bin\runtime'
Convert-Source 'src\Stub\stub.vbp' 'mdStub' "#Const STUB = 1`r`n#Const OWN = 1`r`n" "$sFolder\program"
Convert-Source 'src\Stub\library.vbp' 'mdStubLibrary' "#Const STUB = 1`r`n#Const STUB_DLL = 1`r`n#Const OWN = 1`r`n" "$sFolder\library"
if ($NoCompile) { exit 0 }
foreach ($sCommand in "build `"$sFolder\program\mdStub.veb`" -o `"$sOwn\stub.exe`"", "build `"$sFolder\library\mdStubLibrary.veb`" --dll -o `"$sOwn\stub.dll`"") {
    $oResult = Invoke-Program (Join-Path $sRoot 'bin\veb.exe') "$sCommand --runtime --cc `"$Compiler`"" $sRoot -Timeout 280
    if ($oResult.Error -like '*cannot find the C compiler*') {
        Write-Host "  $Compiler is not installed"
        $Compiler = 'tcc'
        $oResult = Invoke-Program (Join-Path $sRoot 'bin\veb.exe') "$sCommand --runtime --cc $Compiler" $sRoot -Timeout 280
    }
    if ($oResult.Exit -ne '0') { throw "Compile failed: $($oResult.Error)" }
}
Copy-Item (Join-Path $sRoot 'bin\veb.exe'), (Join-Path $sRoot 'bin\vebtcc-x86.dll') $sOwn -Force
exit 0
