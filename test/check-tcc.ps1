# Builds with --native on a computer without a C compiler: a copy of veb.exe with only its own files, an empty PATH and
# names that are not in the code page of Windows. Then without the DLL of the compiler, and with wrong C code
param([int]$Timeout = 60)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sFolder = Join-Path $sRoot "bin\bare\$([char]0x0416)$([char]0x03A9)$([char]0x5B57)"
$sTemp = Join-Path $sFolder 'temp'
$sVeb = Join-Path $sFolder 'veb.exe'
$sLibrary = Join-Path $sFolder 'Runtime\veb-tcc-x86.dll'
if (Test-Path $sFolder) { Get-ChildItem $sFolder | Remove-Item -Recurse }
New-Item -ItemType Directory -Force $sTemp, (Join-Path $sFolder 'Runtime') | Out-Null
foreach ($sFile in 'veb.exe', 'Runtime\stub-x86.exe', 'Runtime\veb-tcc-x86.dll') { Copy-Item (Join-Path $sRoot "bin\$sFile") (Join-Path $sFolder $sFile) }
$env:PATH = Join-Path $env:windir 'System32'
$env:TEMP = $sTemp
$env:TMP = $sTemp
$script:lFailed = 0

function Compare-Result([string]$What, $Result, [string]$Exit, [string]$Output, [string]$ErrorText = '') {
    if ($Result.Exit -ne $Exit -or $Result.Output.TrimEnd() -cne $Output -or $Result.Error.TrimEnd() -cne $ErrorText) {
        Write-Host "  FAILED $What, exit $($Result.Exit)`n$($Result.Output)$($Result.Error)"
        $script:lFailed++
    }
}

[IO.File]::WriteAllText((Join-Path $sFolder 'hello.veb'), "Sub Main()`n    Console.WriteLine 6 * 7`nEnd Sub`n")
$oBuild = Invoke-Program $sVeb 'build hello.veb --native' $sFolder -Timeout $Timeout
if ($oBuild.Exit -ne '0') { throw "Build failed: $($oBuild.Error)" }
Compare-Result 'the built program' (Invoke-Program (Join-Path $sFolder 'hello.exe') '' $sFolder -Timeout $Timeout) '0' '42'
if (Get-ChildItem $sTemp -Recurse -File) {
    Write-Host '  FAILED, a temporary file is left'
    $script:lFailed++
}

#--- two calls after each other, the first one with an error
[IO.File]::WriteAllText((Join-Path $sFolder 'wrong.veb'), @"
Private Declare Function veb_tcc_compile Lib "Runtime\veb-tcc-x86.dll" Alias "_veb_tcc_compile@16" (ByVal Code As LongPtr, ByVal Object As LongPtr, ByVal Text As LongPtr, ByVal Size As Long) As Long

Sub Main()
    Compile "int f(void) { return x; }"
    Compile "int f(void) { return 1; }"
End Sub

Sub Compile(Code As String)
    Dim baCode()        As Byte
    Dim baText(0 To 255) As Byte

    baCode = StrConv(Code & vbNullChar, vbFromUnicode)
    Console.WriteLine veb_tcc_compile(VarPtr(baCode(0)), StrPtr("code.obj"), VarPtr(baText(0)), 256)
    Console.WriteLine Split(StrConv(baText, vbUnicode), vbCrLf)(0) Like "*undeclared"
End Sub
"@)
Compare-Result 'errors in C code' (Invoke-Program $sVeb 'run wrong.veb' $sFolder -Timeout $Timeout) '0' "-1`nTrue`n0`nFalse"
if (-not (Test-Path (Join-Path $sFolder 'code.obj'))) {
    Write-Host '  FAILED, no object file'
    $script:lFailed++
}

Remove-Item $sLibrary
Compare-Result 'build without the DLL' (Invoke-Program $sVeb 'build hello.veb --native' $sFolder -Timeout $Timeout) '1' '' "error: cannot load 'veb-tcc-x86.dll', it has to be in the folder Runtime beside veb.exe"
if ($script:lFailed -ne 0) { exit 1 }
'  4 passed, 0 failed'
exit 0