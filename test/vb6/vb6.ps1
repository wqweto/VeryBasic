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

# The reference of a project for a type library with this GUID or this description, or for a .tlb file with its .odl file in Folder
function Get-Reference([string]$Source, [string]$Folder) {
    if ($Source -like '*.tlb') {
        $sPath = Join-Path $Folder $Source
        $sId = [regex]::Match([IO.File]::ReadAllText([IO.Path]::ChangeExtension($sPath, '.odl')), 'uuid\(([^)]+)\)').Groups[1].Value
        return "Reference=*\G{$sId}#1.0#0#$sPath#$Source"
    }
    $oRoot = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey('TypeLib')
    foreach ($sId in $(if ($Source[0] -eq '{') { $Source } else { $oRoot.GetSubKeyNames() })) {
        $oKey = $oRoot.OpenSubKey($sId)
        if (-not $oKey) { continue }
        $aVersions = $oKey.GetSubKeyNames() | Where-Object { $_ -match '^[0-9a-f]+\.[0-9a-f]+$' }
        foreach ($sVersion in $aVersions | Sort-Object { [Convert]::ToInt32($_.Split('.')[0], 16) * 65536 + [Convert]::ToInt32($_.Split('.')[1], 16) } -Descending) {
            $sTitle = $oKey.OpenSubKey($sVersion).GetValue('')
            if ($Source[0] -ne '{' -and $sTitle -ne $Source) { continue }
            $sFile = $oKey.OpenSubKey("$sVersion\0\win32").GetValue('')
            return "Reference=*\G$sId#$sVersion#0#$sFile#$sTitle"
        }
    }
    throw "No type library: $Source"
}

# Compiles the text of a standard module that has Public Function RunTest() As Long. Each Class ... End Class in it
# becomes a class module with the options of the file. Folder is where the path in Attribute App.ResFile starts
function Build-Vb6([string]$Name, [string]$Code, [switch]$PCode, [string]$Folder) {
    $sFolder = Join-Path $g_sTemp $Name
    New-Item -ItemType Directory -Force $sFolder | Out-Null
    $sExe = Join-Path $sFolder "$Name.exe"
    if (Test-Path $sExe) { Remove-Item $sExe }
    $oAnsi = [Text.Encoding]::ASCII
    $sCode = $Code.Replace("`r", '')
    if ($sCode -notmatch '\bEnum LongPtr\b') { $sCode = $sCode -replace '\bLongPtr\b', 'Long' -replace '\bCLngPtr\b', 'CLng' }
    $oClass = [regex]'(?ims)^[ \t]*(Public |Private )?Class (\w+)[ \t]*(''[^\n]*)?\n(.*?)^[ \t]*End Class[ \t]*(\n|\z)'
    $sOptions = @([regex]::Matches($sCode, '(?im)^Option (Explicit|Base|Compare)[^\n]*') | ForEach-Object Value) -join "`n"
    $oImport = [regex]'(?im)^Import Library "([^"]+)"[ \t]*\n'
    $aReferences = @($oImport.Matches($sCode) | ForEach-Object { Get-Reference $_.Groups[1].Value $Folder })
    $sCode = $oImport.Replace($sCode, '')
    $oResources = [regex]'(?im)^Attribute App\.ResFile = "([^"]+)"[ \t]*\n'
    $aResources = @($oResources.Matches($sCode) | ForEach-Object { "ResFile32=`"$([IO.Path]::GetFullPath((Join-Path $Folder $_.Groups[1].Value)))`"" })
    $sCode = $oResources.Replace($sCode, '')
    $aClasses = @()
    foreach ($oMatch in $oClass.Matches($sCode)) {
        $sClass = $oMatch.Groups[2].Value
        $aClasses += "Class=$sClass; $sClass.cls"
        $sHead = "VERSION 1.0 CLASS`nBEGIN`n  MultiUse = -1`nEND`nAttribute VB_Name = `"$sClass`"`nAttribute VB_GlobalNameSpace = False`nAttribute VB_Creatable = True`nAttribute VB_PredeclaredId = False`nAttribute VB_Exposed = False`n"
        [IO.File]::WriteAllText("$sFolder\$sClass.cls", "$sHead$sOptions`n$($oMatch.Groups[4].Value)".Replace("`n", "`r`n"), $oAnsi)
    }
    if ($aClasses.Count) { $sCode = $oClass.Replace($sCode, '') -replace '(?im)^Private (?=Const|Enum|Type|Sub|Function|g_|m_)', 'Public ' }
    $sCore = Join-Path $g_sRoot 'src\Core'
    $aProject = @('Type=Exe', 'Reference=*\G{00020430-0000-0000-C000-000000000046}#2.0#0#stdole2.tlb#OLE Automation') + $aReferences
    foreach ($sModule in 'mdGlobals', 'mdConsole', 'mdFiles') { $aProject += "Module=$sModule; $sCore\$sModule.bas" }
    $aProject += "Module=mdReference; $PSScriptRoot\mdReference.bas", "Class=Console; $PSScriptRoot\Console.cls", 'Module=mdTest; mdTest.bas'
    $aProject += $aClasses + $aResources
    $aProject += 'Startup="Sub Main"', "ExeName32=`"$Name.exe`"", 'Name="Reference"', 'HelpContextID="0"', "CompilationType=$(if ($PCode) { -1 } else { 0 })"
    $aProject += 'OptimizationType=0', 'BoundsCheck=0', 'OverflowCheck=0', 'FlPointCheck=0', '', '[VBCompiler]', 'LinkSwitches=/SUBSYSTEM:CONSOLE'
    [IO.File]::WriteAllText("$sFolder\$Name.vbp", ($aProject -join "`r`n") + "`r`n", $oAnsi)
    [IO.File]::WriteAllText("$sFolder\mdTest.bas", ("Attribute VB_Name = `"mdTest`"`n" + $sCode).Replace("`n", "`r`n"), $oAnsi)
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
