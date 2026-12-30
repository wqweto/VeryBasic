# Builds the programs of the tests in test\lang and compares the output and the exit code of the built files
#
# The .built files in test\build are tests with the same format that are only for built files. More lines there:
#   build: options for veb build
#   timeout: seconds, for a program that stays open. Its exit code is timeout, and --- error has the text of its windows
#   version: what Windows shows as file version, product version and description
# With -Compiler, a name or a path for veb build --cc, the programs become machine code
# With -X64 they are programs for x64, with the stubs of build\make-runtime.ps1. x64: no is for the other tests
# With -Exe bin\veb-x64.exe -X64 -Compiler tcc it checks that veb-x64.exe leaves the native code to veb.exe
# With -Extra only the .built files
# With -Direct the programs have no VM. The tests in direct-missing.txt do not pass yet, with -Update the list is made again
# With -Exe another veb.exe builds them, with the stub in its folder
param(
    [string]$Filter = '*',
    [int]$Timeout = 20,
    [int]$Parallel = 8,
    [string]$Compiler,
    [string]$Exe,
    [switch]$X64,
    [switch]$Extra,
    [switch]$Direct,
    [switch]$Update
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$sLibrary = Join-Path $sRoot 'build\run-program.ps1'
$sVeb = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot 'bin\veb.exe' })
$sBuilt = Join-Path (Split-Path $sVeb) "built$(if ($Compiler) { '-' + [IO.Path]::GetFileNameWithoutExtension($Compiler) })$(if ($X64) { '-x64' })$(if ($Direct) { '-direct' })$(if ($sVeb -like '*-x64.exe') { '-self' })"
$sNative = (@($(if ($Compiler) { "--cc `"$Compiler`"" }), $(if ($X64) { '--x64' }), $(if ($Direct) { '--direct' })) -join ' ').Trim()
New-Item -ItemType Directory -Force $sBuilt | Out-Null
if ($Compiler) {
    #--- a computer without the compiler can still build VeryBasic
    . $sLibrary
    $oBuild = Invoke-Program $sVeb "build bench\loop.veb $sNative -o `"$(Join-Path $sBuilt 'loop.exe')`"" $PSScriptRoot -Timeout 60
    if ($oBuild.Error -like '*cannot find the C compiler*') {
        "  $Compiler is not installed"
        exit 0
    }
}

function Read-Section([string]$Text, [string]$Name) {
    if ($Text -match "(?ms)^--- $Name`n(.*?)(?=^--- (?:output|error|input)`n|\z)") { $Matches[1].TrimEnd("`n") } else { '' }
}

$aFiles = @($(if (-not $Extra) { Get-ChildItem (Join-Path $PSScriptRoot 'lang\*.test') })) + @(Get-ChildItem (Join-Path $PSScriptRoot 'build\*.built'))
$aTests = @(foreach ($oFile in $aFiles | Where-Object { $_.BaseName -like $Filter }) {
    $sText = [IO.File]::ReadAllText($oFile.FullName).Replace("`r", '')
    #--- only programs that run
    if ($sText -notmatch '(?m)^args: run (\S+\.veb)(.*)$') { continue }
    $sFile = $Matches[1]
    $sArguments = $Matches[2]
    if ($X64 -and $sText -match '(?m)^x64: no$') { continue }
    if (($sVeb -like '*\own\veb.exe' -or $Direct) -and $sText -match '(?m)^own: no$') { continue }
    if ($Direct -and $sText -match '(?m)^native: no$') { continue }
    $sExit = $(if ($sText -match '(?m)^exit: (\w+)$') { $Matches[1] } else { '0' })
    $sOptions = $(if ($sText -match '(?m)^build: (.+)$') { $Matches[1] } else { '' })
    $sVersion = $(if ($sText -match '(?m)^version: (.+)$') { $Matches[1] } else { '' })
    $lTimeout = $(if ($sText -match '(?m)^timeout: (\d+)$') { [int]$Matches[1] } else { $Timeout })
    $sInput = $(if ($sText -match '(?m)^input: (.*)$') { $Matches[1].Replace('\n', "`r`n") } else { (Read-Section $sText 'input').Replace("`n", "`r`n") })
    [pscustomobject]@{ Name = $oFile.BaseName; Folder = $oFile.DirectoryName; File = $sFile; Arguments = $sArguments; Exit = $sExit; Input = $sInput; Options = $sOptions; Version = $sVersion; Timeout = $lTimeout
        Output = Read-Section $sText 'output'; Error = Read-Section $sText 'error'; Built = Join-Path $sBuilt "$($oFile.BaseName).exe" }
})
$aRuns = @($aTests | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    . $using:sLibrary
    if (Test-Path $_.Built) { Remove-Item $_.Built }
    $oBuild = Invoke-Program $using:sVeb "build $($_.File) $($_.Options) $using:sNative -o `"$($_.Built)`"" $_.Folder -Timeout ($using:Timeout * $(if ($using:Compiler) { 6 } else { 1 }))
    $oResult = $null
    if ($oBuild.Exit -eq '0') {
        $oResult = Invoke-Program $env:ComSpec "/d /s /c `"chcp 65001>nul & `"$($_.Built)`"$($_.Arguments)`"" $_.Folder -InputText $_.Input -Timeout $_.Timeout
    }
    [pscustomobject]@{ Test = $_; Build = $oBuild; Result = $oResult }
} | Sort-Object { $_.Test.Name })
$lPassed = 0
$lFailed = 0
$sMissing = Join-Path $PSScriptRoot 'direct-missing.txt'
$aMissing = @(if ($Direct -and -not $Update -and (Test-Path $sMissing)) { [IO.File]::ReadAllLines($sMissing) })
$aFailed = @()
foreach ($oRun in $aRuns) {
    $aProblems = @()
    if ($null -eq $oRun.Result) {
        #--- a program with compile errors gives the same ones when it is built
        if ($oRun.Test.Exit -eq '0' -or $oRun.Build.Error.Replace("`r", '').TrimEnd("`n") -cne $oRun.Test.Error) { $aProblems += "    build: $($oRun.Build.Exit) $($oRun.Build.Error)" }
    } else {
        foreach ($sPart in 'Exit', 'Output', 'Error') {
            $sActual = ([string]$oRun.Result[$sPart]).Replace("`r", '').TrimEnd("`n")
            if ($sActual -cne $oRun.Test.$sPart) { $aProblems += "    $sPart expected:", $oRun.Test.$sPart, "    $sPart actual:", $sActual }
        }
    }
    if ($oRun.Test.Version -ne '' -and $null -ne $oRun.Result) {
        $oInfo = (Get-Item $oRun.Test.Built).VersionInfo
        $sActual = "$($oInfo.FileVersionRaw) $($oInfo.ProductVersionRaw) $($oInfo.FileDescription)"
        if ($sActual -cne $oRun.Test.Version) { $aProblems += "    version: $sActual" }
    }
    if ($aProblems.Count -ne 0) { $aFailed += $oRun.Test.Name }
    if ($aMissing -contains $oRun.Test.Name) {
        if ($aProblems.Count -eq 0) { "  $($oRun.Test.Name) passes now, take it out of direct-missing.txt" }
    } elseif ($aProblems.Count -eq 0) {
        $lPassed++
    } elseif ($Update) {
        $lFailed++
        "  $($oRun.Test.Name): $((($aProblems -join ' ') -replace '\s+', ' ').PadRight(160).Substring(0, 160).TrimEnd())"
    } else {
        $lFailed++
        "  FAILED $($oRun.Test.Name)"
        $aProblems
    }
}
"  $lPassed passed, $lFailed failed$(if ($aMissing.Count) { ", $($aMissing.Count) are missing" })"
if ($Direct -and $Update) { [IO.File]::WriteAllText($sMissing, (@($aFailed | Sort-Object) -join "`n") + "`n") }
exit [int]($lFailed -ne 0 -or $lPassed -eq 0)