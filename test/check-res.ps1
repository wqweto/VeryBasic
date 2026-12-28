# Makes a resource file with veb res and reads it with veb run, with an EXE and with an EXE of VB6. Each has to find the same
param(
    [string]$Vb6 = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\VB98\VB6.EXE",
    [string]$Exe,
    [int]$Timeout = 60
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
if (-not $Exe) { $Exe = Join-Path $sRoot 'bin\veb.exe' }
$Exe = (Resolve-Path $Exe).Path
$sFolder = Join-Path $sRoot "bin\res-$(Split-Path (Split-Path $Exe) -Leaf)"
New-Item -ItemType Directory -Force $sFolder | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'res\*.veb') $sFolder -Force

function Join-Values([object[]]$Values) {
    [byte[]]($Values | ForEach-Object { if ($_ -is [byte]) { $_ } else { [BitConverter]::GetBytes($_) } })
}

#--- a DIB with 1 bit for a pixel, that of an icon has a mask below the picture
function Get-Picture([int]$Size, [int]$Parts) {
    $lBytes = [int][Math]::Ceiling($Size / 32) * 4 * $Size * $Parts
    Join-Values (@(40, $Size, ($Size * $Parts), [uint16]1, [uint16]1, 0, 0, 0, 0, 0, 0, 0, 0xFFFFFF) + [byte[]]::new($lBytes))
}

#--- two sizes. The last numbers of an entry are planes and bits, or the point of a cursor
function Write-Pictures([string]$Name, [int]$Kind, [int]$First, [int]$Second) {
    $baSmall = Get-Picture 16 2
    $baLarge = Get-Picture 32 2
    $aEntries = @([byte]16, [byte]16, [byte]2, [byte]0, [uint16]$First, [uint16]$Second, $baSmall.Length, 38, [byte]32, [byte]32, [byte]2, [byte]0, [uint16]$First, [uint16]$Second, $baLarge.Length, (38 + $baSmall.Length))
    [IO.File]::WriteAllBytes((Join-Path $sFolder $Name), (Join-Values (@([uint16]0, [uint16]$Kind, [uint16]2) + $aEntries + $baSmall + $baLarge)))
}

function Invoke-Checked([string]$Path, [string]$Arguments) {
    $oResult = Invoke-Program $Path $Arguments $sFolder -Timeout $Timeout
    if ($oResult.Exit -ne '0') { throw "$Path $Arguments, exit code $($oResult.Exit): $($oResult.Output)$($oResult.Error)" }
    $oResult.Output
}

Write-Pictures 'sample.ico' 1 1 1
Write-Pictures 'sample.cur' 2 3 5
$baBitmap = Get-Picture 8 1
[IO.File]::WriteAllBytes((Join-Path $sFolder 'sample.bmp'), (Join-Values (@([byte]0x42, [byte]0x4D, (14 + $baBitmap.Length), 0, 62) + $baBitmap)))
[IO.File]::WriteAllText((Join-Path $sFolder 'readme.txt'), 'Read me')
[IO.File]::WriteAllText((Join-Path $sFolder 'empty.txt'), '')
[void](Invoke-Checked $Exe 'res sample.veb')
$sExpected = "1: First`r`n15: Two|lines`r`n65535: Last`r`n16: 937 mega`r`nicon 3 1 1, 3 1 1`r`ncursor True`r`nbitmap 1 1 1`r`nRead me`r`nRead me`r`n".Replace("`r", '')
[void](Invoke-Checked $Exe 'build main.veb -o main.exe')
$aResults = [ordered]@{ 'veb run' = Invoke-Checked $Exe 'run main.veb'; 'main.exe' = Invoke-Checked (Join-Path $sFolder 'main.exe') '' }
if (Test-Path $Vb6) {
    #--- it writes to a file, and reads strings as ANSI text
    $sText = [IO.File]::ReadAllText((Join-Path $sFolder 'main.veb')).Replace('Attribute App.ResFile = "sample.res"', 'Attribute VB_Name = "mdMain"').Replace('Console.WriteLine "16: "', 'If False Then Print #1, "16: "').Replace('Console.WriteLine', 'Print #1,').Replace("As Variant`r`n", "As Variant`r`n    Open App.Path & `"\vb6.txt`" For Output As #1`r`n")
    [IO.File]::WriteAllText((Join-Path $sFolder 'main.bas'), $sText)
    [IO.File]::WriteAllText((Join-Path $sFolder 'main.vbp'), "Type=Exe`r`nReference=*\G{00020430-0000-0000-C000-000000000046}#2.0#0#stdole2.tlb#OLE Automation`r`nModule=mdMain; main.bas`r`nStartup=`"Sub Main`"`r`nResFile32=`"sample.res`"`r`nExeName32=`"vb6.exe`"`r`nName=`"Sample`"`r`nCompilationType=-1`r`n")
    [void](Invoke-Checked $Vb6 "/make `"$sFolder\main.vbp`" /out `"$sFolder\vb6.log`" /outdir `"$sFolder`"")
    [void](Invoke-Checked (Join-Path $sFolder 'vb6.exe') '')
    $aResults['VB6'] = [IO.File]::ReadAllText((Join-Path $sFolder 'vb6.txt')).Replace("65535: Last`r`n", "65535: Last`r`n16: 937 mega`r`n").Replace("`0", '').Replace("`r", '')
}
$lFailed = 0
foreach ($sName in $aResults.Keys) {
    if ($aResults[$sName] -cne $sExpected) {
        Write-Host "  FAILED $sName, expected:`r`n$sExpected`r`nactual:`r`n$($aResults[$sName])"
        $lFailed++
    }
}
Write-Host "  $($aResults.Count) programs, $lFailed failed"
exit [int]($lFailed -ne 0)
