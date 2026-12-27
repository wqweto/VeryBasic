# Functions for scripts that compare veb with VB6
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

$g_sRoot = Split-Path (Split-Path $PSScriptRoot)
. (Join-Path $g_sRoot 'build\run-program.ps1')
$g_sVeb = Join-Path $g_sRoot 'bin\veb.exe'
$g_sTemp = Join-Path $g_sRoot 'bin\vb6'

function Get-Vb6 {
    foreach ($sFolder in ${env:ProgramFiles(x86)}, $env:ProgramFiles) {
        $sPath = Join-Path $sFolder 'Microsoft Visual Studio\VB98\VB6.EXE'
        if (Test-Path $sPath) { return $sPath }
    }
    throw 'VB6.EXE not found'
}

# Compiles the text of a standard module that has Public Function RunTest() As Long
function Build-Vb6([string]$Name, [string]$Code, [switch]$PCode) {
    $sFolder = Join-Path $g_sTemp $Name
    New-Item -ItemType Directory -Force $sFolder | Out-Null
    $sExe = Join-Path $sFolder "$Name.exe"
    if (Test-Path $sExe) { Remove-Item $sExe }
    $sCore = Join-Path $g_sRoot 'src\Core'
    $aProject = @('Type=Exe')
    foreach ($sModule in 'mdGlobals', 'mdConsole', 'mdFiles') { $aProject += "Module=$sModule; $sCore\$sModule.bas" }
    $aProject += "Module=mdReference; $PSScriptRoot\mdReference.bas", "Class=Console; $PSScriptRoot\Console.cls", 'Module=mdTest; mdTest.bas'
    $aProject += 'Startup="Sub Main"', "ExeName32=`"$Name.exe`"", 'Name="Reference"', 'HelpContextID="0"', "CompilationType=$(if ($PCode) { -1 } else { 0 })"
    $aProject += 'OptimizationType=0', 'BoundsCheck=0', 'OverflowCheck=0', 'FlPointCheck=0', '', '[VBCompiler]', 'LinkSwitches=/SUBSYSTEM:CONSOLE'
    $oAnsi = [Text.Encoding]::ASCII
    [IO.File]::WriteAllText("$sFolder\$Name.vbp", ($aProject -join "`r`n") + "`r`n", $oAnsi)
    [IO.File]::WriteAllText("$sFolder\mdTest.bas", ("Attribute VB_Name = `"mdTest`"`n" + $Code).Replace("`r", '').Replace("`n", "`r`n"), $oAnsi)
    $sLog = "$sFolder\build.log"
    if (Test-Path $sLog) { Remove-Item $sLog }
    $oResult = Invoke-Program (Get-Vb6) "/make `"$sFolder\$Name.vbp`" /out `"$sLog`" /outdir `"$sFolder`"" $sFolder -Timeout 60
    if ($oResult.Exit -eq 'timeout') { throw "VB6 did not finish: $sFolder\$Name.vbp $($oResult.Error)" }
    if (-not (Test-Path $sExe)) { throw "VB6 failed: $([IO.File]::ReadAllText($sLog))" }
    $sExe
}

# Changes a VeryBasic program so that it can be a VB6 module
function Convert-ToVb6([string]$Code) {
    $sCode = [regex]::Replace($Code, '(?i)\bConsole\.Write\b', 'Console.WriteText')
    $sCode = [regex]::Replace($sCode, '(?im)^Option Explicit[ \t]*\r?\n', '')
    $sRun = "`n`nPublic Function RunTest() As Long`n    VebMain`nEnd Function`n"
    if ($sCode -match '(?im)^\s*(Public |Private )?Function Main\b') { $sRun = $sRun.Replace('    VebMain', '    RunTest = VebMain') }
    "Option Explicit`n" + [regex]::Replace($sCode, '(?i)\bMain\b', 'VebMain') + $sRun
}
