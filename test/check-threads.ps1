# Uses a DLL from several threads at the same time, through COM and a manifest, so nothing is registered. The program is
# test\library\threads.veb with threads.c, which the compiler that comes with veb turns into an object file. The DLL is
# counter.veb, once with an apartment for each thread and once as Single, where all objects are on the first thread
# apartments.veb is an EXE that starts its own threads and uses the objects that they have made. worker.veb has their class.
# windows.veb has a form on each of its threads
# With -Compiler another C compiler makes the DLL. With -X64 all of it is for x64
param([string]$Compiler = 'tcc', [string]$Exe, [int]$Timeout = 60, [switch]$X64, [switch]$Update)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sVeb = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot 'bin\veb.exe' })
$sSource = Join-Path $PSScriptRoot 'library'
$sPlatform = $(if ($X64) { '-x64' })
$sFolder = Join-Path $sRoot "bin\threads-$([IO.Path]::GetFileNameWithoutExtension($Compiler))$sPlatform"
$sOptions = "--cc `"$Compiler`"$(if ($X64) { ' --x64' })"
#--- made from the names of the DLL and the class
$sClass = '{9A5EE09C-1FD4-3A45-9576-A5E42E568BED}'

function Invoke-Veb([string]$Arguments) {
    $oResult = Invoke-Program $sVeb $Arguments $sFolder -Timeout $Timeout
    if ($oResult.Exit -ne '0') { throw "veb $Arguments failed: $($oResult.Output)$($oResult.Error)" }
}

function Compare-Output([string]$Name, [string]$Actual) {
    $sFile = Join-Path $sSource "$Name.txt"
    if ($Update) { [IO.File]::WriteAllText($sFile, $Actual.Replace("`n", "`r`n")) }
    if ($Actual -cne [IO.File]::ReadAllText($sFile).Replace("`r", '')) {
        "  FAILED $Name"
        $Actual
        $script:lFailed++
    }
}

New-Item -ItemType Directory -Force $sFolder | Out-Null
[IO.File]::WriteAllText("$sFolder\compile.veb", @"
Private Declare Function Compile Lib "$(Split-Path $sVeb)\Runtime\veb-tcc-$(if ($X64) { 'x64' } else { 'x86' }).dll" Alias "_veb_tcc_compile@16" (ByVal Code As LongPtr, ByVal Object As LongPtr, ByVal Text As LongPtr, ByVal Size As Long) As Long

Function Main() As Long
    Dim baCode()        As Byte
    Dim baText(0 To 999) As Byte
    Dim lSize           As Long

    lSize = FileLen("$sSource\threads.c")
    ReDim baCode(0 To lSize) As Byte
    Open "$sSource\threads.c" For Binary Access Read As #1
    Get #1, , baCode
    Close #1
    baCode(lSize) = 0
    Main = Compile(VarPtr(baCode(0)), StrPtr("threads$sPlatform.obj"), VarPtr(baText(0)), 1000)
    Console.WriteLine Split(StrConv(baText, vbUnicode), vbNullChar)(0)
End Function
"@)
Invoke-Veb 'run compile.veb'
Copy-Item "$sSource\threads.veb", "$sSource\counter.veb" $sFolder -Force
Invoke-Veb "build threads.veb $sOptions"
$lFailed = 0
foreach ($sModel in 'Apartment', 'Single') {
    $sTarget = Join-Path $sFolder $sModel
    New-Item -ItemType Directory -Force $sTarget | Out-Null
    $sType = 'Attribute App.Type = "DLL"'
    $sText = [IO.File]::ReadAllText("$sSource\counter.veb")
    if ($sModel -eq 'Single') { $sText = $sText.Replace($sType, "$sType`r`nAttribute App.ThreadingModel = `"Single`"") }
    [IO.File]::WriteAllText("$sFolder\counter.veb", $sText)
    Invoke-Veb "build counter.veb $sOptions -o `"$sTarget\counter.dll`""
    Copy-Item "$sFolder\threads.exe" $sTarget -Force
    $sThreading = $(if ($sModel -eq 'Apartment') { ' threadingModel="Apartment"' })
    [IO.File]::WriteAllText("$sTarget\threads.exe.manifest", "<assembly xmlns=`"urn:schemas-microsoft-com:asm.v1`" manifestVersion=`"1.0`"><assemblyIdentity type=`"win32`" name=`"threads`" version=`"1.0.0.0`"/><file name=`"counter.dll`"><comClass clsid=`"$sClass`"$sThreading/></file></assembly>")
    $oResult = Invoke-Program "$sTarget\threads.exe" "$sClass $sModel" $sTarget -Timeout $Timeout
    $sActual = "exit $($oResult.Exit)`n$($oResult.Output)$($oResult.Error)".Replace("`r", '')
    Compare-Output "threads-$($sModel.ToLower())" $sActual
}
Copy-Item "$sSource\apartments.veb", "$sSource\windows.veb", "$sSource\worker.veb" $sFolder -Force
foreach ($sName in 'apartments', 'windows') {
    Invoke-Veb "build $sName.veb --native $sOptions"
    $oResult = Invoke-Program "$sFolder\$sName.exe" '' $sFolder -Timeout $Timeout
    Compare-Output $sName "exit $($oResult.Exit)`n$($oResult.Output)$($oResult.Error)".Replace("`r", '')
}
"  $(4 - $script:lFailed) passed, $script:lFailed failed"
exit [int]($script:lFailed -ne 0)