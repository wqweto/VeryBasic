# Builds test\library\shop.veb as a DLL and compares the output of a VB6 program that uses it with client.txt
#
# The DLL is registered only for the current user and only while VB6 compiles the program, which then finds the classes
# through a manifest. Other programs on the computer are not affected
#
# With -Compiler, a name or a path for veb build --cc, the DLL has machine code. With -Exe another veb.exe builds it, with
# the stub in its folder
param(
    [string]$Compiler,
    [string]$Vb6 = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE",
    [string]$Exe,
    [int]$Timeout = 60,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sVeb = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot 'bin\veb.exe' })
$sSource = Join-Path $PSScriptRoot 'library'
$sFolder = Join-Path $sRoot "bin\library$(if ($Exe) { '-' + (Split-Path (Split-Path $sVeb) -Leaf) })$(if ($Compiler) { '-' + [IO.Path]::GetFileNameWithoutExtension($Compiler) })"
$sNative = $(if ($Compiler) { " --cc `"$Compiler`"" })
$sRegister = Join-Path $env:windir 'SysWOW64\regsvr32.exe'
if (-not (Test-Path $sRegister)) { $sRegister = Join-Path $env:windir 'System32\regsvr32.exe' }
New-Item -ItemType Directory -Force $sFolder | Out-Null
Get-ChildItem $sFolder -File | Remove-Item

function Get-UserKey([string]$Path) {
    $oBase = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', 'Registry32')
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
        if ($sName -eq 'shop') {
            $sProject = Join-Path $sFolder 'client.vbp'
            [IO.File]::WriteAllText($sProject, [IO.File]::ReadAllText("$sSource\client.vbp").Replace('@LIBRARY@', $sLibrary), [Text.Encoding]::ASCII)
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
