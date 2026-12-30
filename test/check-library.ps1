# Builds test\library\shop.veb as a DLL and compares the output of a VB6 program that uses it with client.txt
#
# The DLL is registered only for the current user and only while VB6 compiles the program, which then finds the classes
# through a manifest. Other programs on the computer are not affected
#
# With -Compiler, a name or a path for veb build --cc, the DLL has machine code. With -Exe another veb.exe builds it, with
# the stub in its folder. With -X64 the DLL and its client are for x64. VB6 cannot make that client, veb builds it from the
# same source, and cscript.exe runs client.vbs. With -Direct the programs have no VM
param(
    [string]$Compiler,
    [string]$Vb6 = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE",
    [string]$Exe,
    [int]$Timeout = 60,
    [switch]$X64,
    [switch]$Direct,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sVeb = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot 'bin\veb.exe' })
$sSource = Join-Path $PSScriptRoot 'library'
$sTypes = Join-Path $PSScriptRoot 'lang\TestTypes.tlb'
$sFolder = Join-Path $sRoot "bin\library$(if ($Exe) { '-' + (Split-Path (Split-Path $sVeb) -Leaf) })$(if ($Compiler) { '-' + [IO.Path]::GetFileNameWithoutExtension($Compiler) })$(if ($X64) { '-x64' })$(if ($Direct) { '-direct' })"
$sNative = -join @($(if ($Compiler) { " --cc `"$Compiler`"" }), $(if ($X64) { ' --x64' }), $(if ($Direct) { ' --direct' }))
$sRegister = Join-Path $env:windir 'SysWOW64\regsvr32.exe'
if ($X64 -or -not (Test-Path $sRegister)) { $sRegister = Join-Path $env:windir 'System32\regsvr32.exe' }
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder -File | Remove-Item

function Get-UserKey([string]$Path) {
    $oBase = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $(if ($X64) { 'Registry64' } else { 'Registry32' }))
    $oKey = $oBase.OpenSubKey("Software\Classes\$Path")
    if ($null -ne $oKey) { $oKey.GetValue('') }
}

function Assert-Result($Result, [string]$What) {
    if ($Result.Exit -ne '0') { throw "$What failed: $($Result.Exit) $($Result.Output)$($Result.Error)" }
}

#--- one check at a time uses the names of the classes in the registry. Windows frees the mutex with the process
$oMutex = New-Object Threading.Mutex $false, 'VeryBasicCheckLibrary'
try { [void]$oMutex.WaitOne() } catch [Threading.AbandonedMutexException] { }
foreach ($sName in 'shop', 'depot') {
    Assert-Result (Invoke-Program $sVeb "build shop.veb$sNative -o `"$sFolder\$sName.dll`"" $sSource -Timeout $Timeout) "Build of $sName"
}
$sManifest = ''
$aClasses = @()
foreach ($sName in 'depot', 'shop') {
    try {
        Assert-Result (Invoke-Program $sRegister "/s /n /i:user `"$sFolder\$sName.dll`"" $sFolder -Timeout $Timeout) "Registration of $sName"
        $sClass = Get-UserKey "$sName.cBasket\Clsid"
        $sLibrary = Get-UserKey "CLSID\$sClass\TypeLib"
        if ((Get-UserKey "CLSID\$sClass\InprocServer32") -ne "$sFolder\$sName.dll") { throw "Wrong path of $sName in the registry" }
        if ($null -ne (Get-UserKey "$sName.cItem\Clsid")) { throw 'cItem is not creatable' }
        $aClasses += "$sName.cBasket", "CLSID\$sClass", "TypeLib\$sLibrary\1.0"
        $sManifest += "<file name=`"$sName.dll`"><comClass clsid=`"$sClass`" progid=`"$sName.cBasket`"/></file>"
        if ($sName -eq 'shop' -and $X64) {
            $sText = [IO.File]::ReadAllText("$sSource\client.bas").Replace("`r`n", "`n").Replace("Attribute VB_Name = `"mdClient`"`n", "Import Library `"shop.dll`"`nImport Library `"$sTypes`"`n")
            $sText = [regex]::Replace($sText, '(?s)(Private Sub pvPrint\(sText As String\)\n).*?(?=End Sub)', "`$1    Console.WriteLine sText`n")
            [IO.File]::WriteAllText("$sFolder\client.veb", $sText)
            Assert-Result (Invoke-Program $sVeb "build client.veb$sNative" $sFolder -Timeout $Timeout) 'Build of the client'
        } elseif ($sName -eq 'shop') {
            $sProject = Join-Path $sFolder 'client.vbp'
            [IO.File]::WriteAllText($sProject, [IO.File]::ReadAllText("$sSource\client.vbp").Replace('@LIBRARY@', $sLibrary).Replace('@TYPES@', $sTypes), [Text.Encoding]::ASCII)
            $oResult = Invoke-Program $Vb6 "/make `"$sProject`" /out `"$sFolder\client.log`" /outdir `"$sFolder`"" $sFolder -Timeout $Timeout
            if (-not (Test-Path "$sFolder\client.exe")) { throw "Compile failed: $(Get-Content "$sFolder\client.log" -Raw)" }
        }
    } finally {
        Assert-Result (Invoke-Program $sRegister "/s /u /n /i:user `"$sFolder\$sName.dll`"" $sFolder -Timeout $Timeout) "Removal of $sName"
    }
}
foreach ($sClass in $aClasses) {
    if ($null -ne (Get-UserKey $sClass)) { throw "$sClass is still in the registry" }
}
[IO.File]::WriteAllText("$sFolder\client.exe.manifest", "<assembly xmlns=`"urn:schemas-microsoft-com:asm.v1`" manifestVersion=`"1.0`"><assemblyIdentity type=`"win32`" name=`"client`" version=`"1.0.0.0`"/>$sManifest</assembly>")
if ($X64) {
    $oResult = Invoke-Program (Join-Path $env:windir 'System32\cscript.exe') "//nologo `"$sSource\client.vbs`" `"$sFolder\client.exe.manifest`"" $sFolder -Timeout $Timeout
    $sText = "exit $($oResult.Exit)`n$($oResult.Output)$($oResult.Error)"
    if ($Update) { [IO.File]::WriteAllText("$sSource\script.txt", $sText.Replace("`n", "`r`n")) }
    if ($sText -cne [IO.File]::ReadAllText("$sSource\script.txt").Replace("`r", '')) { throw "Another output of client.vbs: $sText" }
}
$oResult = Invoke-Program "$sFolder\client.exe" '' $sFolder -Timeout $Timeout
$sActual = "exit $($oResult.Exit)`n$($oResult.Output)$($oResult.Error)"
if ($Update) { [IO.File]::WriteAllText("$sSource\client.txt", $sActual.Replace("`n", "`r`n")) }
if ($sActual -cne [IO.File]::ReadAllText("$sSource\client.txt").Replace("`r", '')) {
    '  FAILED, the output of the client:'
    $sActual
    $oMutex.ReleaseMutex()
    exit 1
}
$oMutex.ReleaseMutex()
'  1 passed, 0 failed'
exit 0
