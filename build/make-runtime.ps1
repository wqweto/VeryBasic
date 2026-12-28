# Compiles the stubs again without msvbvm60.dll: converts their source and the runtime to .veb files in bin\stub-source and
# builds stub-x86.exe and stub-x86.dll in bin\own\Runtime with bin\veb.exe. The copy of the compiler in bin\own then builds with these
# stubs. The same source gives stub-x64.exe and stub-x64.dll in bin\Runtime, for programs of 64 bits
# -Compiler is an optimizing C compiler. When it is not installed the one that comes with veb is used
param([string]$Compiler = 'vs', [switch]$NoCompile)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sOwn = Join-Path $sRoot 'bin\own'
New-Item -ItemType Directory -Force "$sOwn\Runtime", "$sRoot\bin\Runtime" | Out-Null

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

$sFolder = Join-Path $sRoot 'bin\stub-source'
Convert-Source 'src\Stub\stub.vbp' 'mdStub' "#Const STUB = 1`r`n#Const OWN = 1`r`n" "$sFolder\program"
Convert-Source 'src\Stub\library.vbp' 'mdStubLibrary' "#Const STUB = 1`r`n#Const STUB_DLL = 1`r`n#Const OWN = 1`r`n" "$sFolder\library"
if ($NoCompile) { exit 0 }
$aCommands = foreach ($sPlatform in 'x86', 'x64') {
    $sTarget = $(if ($sPlatform -eq 'x64') { "$sRoot\bin\Runtime\stub-x64" } else { "$sOwn\Runtime\stub-x86" })
    $sOptions = $(if ($sPlatform -eq 'x64') { ' --x64' })
    "build `"$sFolder\program\mdStub.veb`" -o `"$sTarget.exe`"$sOptions"
    "build `"$sFolder\library\mdStubLibrary.veb`" --dll -o `"$sTarget.dll`"$sOptions"
}
$aErrors = @($aCommands | ForEach-Object -ThrottleLimit 4 -Parallel {
    . (Join-Path $using:PSScriptRoot 'run-program.ps1')
    $sVeb = Join-Path $using:sRoot 'bin\veb.exe'
    $oResult = Invoke-Program $sVeb "$_ --runtime --cc `"$using:Compiler`"" $using:sRoot -Timeout 280
    if ($oResult.Error -like '*cannot find the C compiler*') {
        Write-Host "  $using:Compiler is not installed"
        $oResult = Invoke-Program $sVeb "$_ --runtime --cc tcc" $using:sRoot -Timeout 280
    }
    if ($oResult.Exit -ne '0') { "$_`n$($oResult.Error)" }
})
if ($aErrors.Count) { throw "Compile failed: $($aErrors -join "`n")" }
foreach ($sFile in 'veb.exe', 'Runtime\veb-tcc-x86.dll', 'Runtime\veb-tcc-x64.dll', 'Runtime\stub-x64.exe', 'Runtime\stub-x64.dll') { Copy-Item (Join-Path $sRoot "bin\$sFile") (Join-Path $sOwn $sFile) -Force }
exit 0