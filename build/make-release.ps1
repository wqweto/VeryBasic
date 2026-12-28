# Makes the files of a release in bin\release: a ZIP with the programs and a text with its hash
#
# It compiles everything, runs all tests, puts the files together, and tries the ones in the ZIP in another folder. The version
# is the one of build\set-version.ps1. Nothing is published, the last lines show the commands for it
#   -Suffix rc1     the version is 1.0.0-rc1, the programs show it without the suffix
#   -Sign           a command that signs the file after its name, also as the variable VEB_SIGN. The stubs in Runtime stay as
#                   they are, because veb build changes them
#   -NoBuild        takes the programs in bin, with -NoTest they are compiled without tests. Neither is for a real release
param(
    [ValidatePattern('^[a-z0-9.]*$')][string]$Suffix = '',
    [string]$Sign = $env:VEB_SIGN,
    [switch]$NoBuild,
    [switch]$NoTest
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'run-program.ps1')
$sRoot = Split-Path $PSScriptRoot
$sBin = Join-Path $sRoot 'bin'
$aFiles = 'veb.exe', 'veb-ide.exe', 'veb-x64.exe', 'Runtime\stub-x86.exe', 'Runtime\stub-x86.dll', 'Runtime\stub-x64.exe', 'Runtime\stub-x64.dll',
    'Runtime\veb-tcc-x86.dll', 'Runtime\veb-tcc-x64.dll', 'Runtime\veb-tcc-license.txt'
$aSigned = 'veb.exe', 'veb-ide.exe', 'veb-x64.exe', 'Runtime\veb-tcc-x86.dll', 'Runtime\veb-tcc-x64.dll'

#--- the version

$sProject = [IO.File]::ReadAllText((Join-Path $sRoot 'src\Cli\veb.vbp'))
$sNumber = ('Major', 'Minor', 'Revision' | ForEach-Object { [regex]::Match($sProject, "(?m)^${_}Ver=(\d+)").Groups[1].Value }) -join '.'
$sVersion = $sNumber + $(if ($Suffix) { "-$Suffix" })
$sName = "VeryBasic-$sVersion"
Write-Host "Release $sVersion"
$aChanged = @(& git -C $sRoot status --porcelain)
if ($aChanged.Count -gt 0) {
    if (-not ($NoBuild -or $NoTest)) { throw 'There are changes that are not committed' }
    Write-Host '  with changes that are not committed'
}

#--- programs and tests

if (-not $NoBuild) {
    $oStart = New-Object Diagnostics.ProcessStartInfo (Get-Process -Id $PID).Path, "-NoProfile -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'build.ps1')`" $(if ($NoTest) { '-NoTest' } else { '-AllTests' })"
    $oStart.UseShellExecute = $false
    $oStart.WorkingDirectory = $sRoot
    $oBuild = [Diagnostics.Process]::Start($oStart)
    $oBuild.WaitForExit()
    if ($oBuild.ExitCode -ne 0) { throw 'The build has failed' }
}

#--- one folder for everything

$sRelease = Join-Path $sBin 'release'
$sFolder = Join-Path $sRelease $sName
$sZip = "$sFolder.zip"
foreach ($sOld in $sFolder, $sZip, "$sZip.sha256") { if (Test-Path $sOld) { Remove-Item -Recurse $sOld } }
New-Item -ItemType Directory -Force (Join-Path $sFolder 'Runtime') | Out-Null
foreach ($sFile in $aFiles) { Copy-Item (Join-Path $sBin $sFile) (Join-Path $sFolder $sFile) }
Copy-Item (Join-Path $sRoot 'LICENSE') (Join-Path $sFolder 'LICENSE.txt')
[IO.File]::WriteAllText((Join-Path $sFolder 'README.txt'), [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'release-readme.txt')).Replace('@Version@', $sVersion))
foreach ($sFile in 'veb.exe', 'veb-ide.exe', 'veb-x64.exe') {
    $sActual = (Get-Item (Join-Path $sFolder $sFile)).VersionInfo.FileVersionRaw.ToString()
    if ($sActual -notlike "$sNumber*" -and $sActual -ne "$($sNumber.Substring(0, $sNumber.LastIndexOf('.'))).0.$($sNumber.Split('.')[2])") { throw "$sFile has the version $sActual" }
}
if ($Sign) {
    Write-Host 'Sign'
    foreach ($sFile in $aSigned) {
        $sPath = Join-Path $sFolder $sFile
        & $env:ComSpec /d /s /c "`"$Sign `"$sPath`"`"" | Write-Host
        #--- the command may fail without telling it
        $oSignature = Get-AuthenticodeSignature $sPath
        if ($oSignature.Status -ne 'Valid') { throw "$sFile is not signed: $($oSignature.StatusMessage)" }
        Write-Host "  $sFile"
    }
} else {
    Write-Host '  without signatures, use -Sign'
}
Compress-Archive $sFolder $sZip -CompressionLevel Optimal

#--- the files in the ZIP work in a folder with a space, without anything else from here

Write-Host 'Try the ZIP'
$sTry = Join-Path ([IO.Path]::GetTempPath()) "veb release $PID"
Expand-Archive $sZip $sTry
$sHome = Join-Path $sTry $sName
$sWork = Join-Path $sTry 'my programs'
New-Item -ItemType Directory $sWork | Out-Null
$sPath = $env:PATH
$env:PATH = "$env:windir\System32;$env:windir"
[IO.File]::WriteAllText((Join-Path $sWork 'try.veb'), "Sub Main()`r`n    Dim aItems() As Long, lpPointer As LongPtr`r`n    ReDim aItems(0 To 2) As Long`r`n    aItems(1) = 42`r`n    Console.WriteLine `"value `" & aItems(1) & `" `" & LenB(lpPointer) & `" `" & Command`$`r`nEnd Sub`r`n")
[IO.File]::WriteAllText((Join-Path $sWork 'form.veb'), @"
Import "std\Forms.veb"
Class fTry
    Private WithEvents Form As Form
    Attribute VB_Base = "Form"

    Private Sub Class_Initialize()
        Set Form = New Form
        Form.Attach Me
    End Sub

    Private Sub Class_Terminate()
        Form.Detach
    End Sub

    Private Sub Form_CreateControls()
        Caption = "Try"
    End Sub
End Class
Sub Main()
    Dim oForm As New fTry
    oForm.Show
    Console.WriteLine oForm.Caption & " " & oForm.Visible
    Unload oForm
End Sub
"@)
[IO.File]::WriteAllText((Join-Path $sWork 'try.steps'), "> open try.veb`r`n> start run`r`n> wait`r`n")
$aFailed = @()

function Test-Step([string]$Exe, [string]$Arguments, [string]$Expected) {
    $oResult = Invoke-Program $Exe $Arguments $sWork -Timeout 60
    $bPassed = $oResult.Exit -eq '0' -and $oResult.Output -like $Expected
    Write-Host "  $(if ($bPassed) { 'ok    ' } else { 'FAILED' }) $(Split-Path $Exe -Leaf) $Arguments"
    if (-not $bPassed) {
        Write-Host "    exit $($oResult.Exit) $($oResult.Output) $($oResult.Error)"
        $script:aFailed += $Arguments
    }
}

try {
    $sVeb = Join-Path $sHome 'veb.exe'
    $sVeb64 = Join-Path $sHome 'veb-x64.exe'
    Test-Step $sVeb 'version' "veb $sNumber, x86*"
    Test-Step $sVeb64 'version' "veb $sNumber, x64*"
    Test-Step $sVeb 'run try.veb a' 'value 42 4 a*'
    Test-Step $sVeb 'run --x64 try.veb a' 'value 42 8 a*'
    Test-Step $sVeb 'run form.veb' 'Try True*'
    Test-Step $sVeb 'new hello' '*'
    foreach ($aBuild in @($sVeb, '', 4), @($sVeb, '--native', 4), @($sVeb, '--x64', 8), @($sVeb, '--x64 --native', 8), @($sVeb64, '', 8), @($sVeb64, '--native', 8)) {
        $sBuilt = Join-Path $sWork 'built.exe'
        if (Test-Path $sBuilt) { Remove-Item $sBuilt }
        Test-Step $aBuild[0] ("build try.veb $($aBuild[1]) -o built.exe" -replace '  ', ' ') '*built.exe*'
        if (Test-Path $sBuilt) { Test-Step $sBuilt 'b' "value 42 $($aBuild[2]) b*" }
    }
    Test-Step (Join-Path $sHome 'veb-ide.exe') '--steps try.steps' '*'
} finally {
    $env:PATH = $sPath
    Remove-Item -Recurse $sTry
}
if ($aFailed.Count -gt 0) { throw "$($aFailed.Count) steps have failed, the ZIP is not good" }

$sHash = (Get-FileHash $sZip).Hash.ToLower()
[IO.File]::WriteAllText("$sZip.sha256", "$sHash  $sName.zip`n")
Write-Host "$sZip, $((Get-Item $sZip).Length) bytes, SHA-256 $sHash"
Write-Host 'To publish it as a draft:'
Write-Host "  git tag v$sVersion"
Write-Host "  git push origin v$sVersion"
Write-Host "  gh release create v$sVersion --draft$(if ($Suffix) { ' --prerelease' }) --title `"VeryBasic $sVersion`" --notes-file <file> `"$sZip`" `"$sZip.sha256`""
