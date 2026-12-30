# Runs the programs of test\lang many times in one process and reports the ones that leave memory behind. A form with a
# menu bar cannot be checked, SetMenu of Windows keeps a block for each window. With -X64 as programs of 64 bits, with -Direct
# as native programs without a VM, which are built with -Compiler
param([string]$Filter = '*', [int]$Timeout = 30, [int]$Parallel = 8, [string]$Compiler = 'tcc', [string]$Exe, [switch]$X64, [switch]$Direct)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$sExe = $(if ($Exe) { (Resolve-Path $Exe).Path } else { Join-Path $sRoot $(if ($X64 -and -not $Direct) { 'bin\veb-x64.exe' } else { 'bin\veb.exe' }) })
$sFolder = Join-Path $sRoot "bin\leaks$(if ($X64) { '-x64' })"
$sOptions = "--direct --leaks --cc `"$Compiler`"$(if ($X64) { ' --x64' })"
if ($Direct) { New-Item -ItemType Directory -Force $sFolder | Out-Null }
$sLibrary = Join-Path $sRoot 'build\run-program.ps1'
#--- without the strings that OLE keeps for the next use
$env:OANOCACHE = '1'
$aFiles = @(Get-ChildItem (Join-Path $PSScriptRoot 'lang') -Filter "$Filter.veb" | Where-Object {
    $sTest = [IO.Path]::ChangeExtension($_.FullName, '.test')
    (Test-Path $sTest) -and [IO.File]::ReadAllText($sTest) -notmatch "(?m)^(input:|leaks: no|$(if ($X64) { 'x64: no|' })--- input)|args: (?!run )|^--- error\r?\n\S+: error 1\d\d\d:"
})
. $sLibrary
if ($Direct) {
    #--- their forms are still open at the end, where some controls of Windows keep memory
    $aFiles = @($aFiles | Where-Object { $_.BaseName -notin 'control-array-object', 'listview', 'toolbar' } | Where-Object { [IO.File]::ReadAllText([IO.Path]::ChangeExtension($_.FullName, '.test')) -notmatch '(?m)^(own|native): no|^exit: [^0]|^--- error\r?\n\S' })
    $aFiles | ForEach-Object -ThrottleLimit $Parallel -Parallel {
        . $using:sLibrary
        $oResult = Invoke-Program $using:sExe "build $($_.Name) $using:sOptions -o `"$using:sFolder\$($_.BaseName).exe`"" $_.DirectoryName -Timeout 60
        if ($oResult.Exit -ne '0') { Write-Host "  $($_.Name): $($oResult.Error)" }
    }
    $aResults = $aFiles | ForEach-Object -ThrottleLimit $Parallel -Parallel {
        . $using:sLibrary
        $oResult = Invoke-Program "$using:sFolder\$($_.BaseName).exe" "" $_.DirectoryName -Timeout $using:Timeout
        [pscustomobject]@{ Name = $_.Name; Exit = $oResult.Exit; Error = $oResult.Error.Trim() }
    }
} elseif ($PSVersionTable.PSVersion.Major -ge 7) {
    $aResults = $aFiles | ForEach-Object -ThrottleLimit $Parallel -Parallel {
        . $using:sLibrary
        $oResult = Invoke-Program $using:sExe "leaks $($_.Name)" $_.DirectoryName -Timeout $using:Timeout
        [pscustomobject]@{ Name = $_.Name; Exit = $oResult.Exit; Error = $oResult.Error.Trim() }
    }
} else {
    $aResults = foreach ($oFile in $aFiles) {
        $oResult = Invoke-Program $sExe "leaks $($oFile.Name)" $oFile.DirectoryName -Timeout $Timeout
        [pscustomobject]@{ Name = $oFile.Name; Exit = $oResult.Exit; Error = $oResult.Error.Trim() }
    }
}
#--- a real leak is there each time, while Windows keeps memory of its own when the computer is busy
$aFailed = @($aResults | Where-Object { $_.Exit -ne '0' } | Sort-Object Name | ForEach-Object {
    $oResult = $(if ($Direct) { Invoke-Program "$sFolder\$([IO.Path]::GetFileNameWithoutExtension($_.Name)).exe" "" (Join-Path $PSScriptRoot 'lang') -Timeout $Timeout } else { Invoke-Program $sExe "leaks $($_.Name)" (Join-Path $PSScriptRoot 'lang') -Timeout $Timeout })
    if ($oResult.Exit -ne '0') { [pscustomobject]@{ Name = $_.Name; Exit = $oResult.Exit; Error = $oResult.Error.Trim() } }
})
$aFailed | ForEach-Object { Write-Host "  LEAK $($_.Name): $($_.Error) exit $($_.Exit)" }
Write-Host "  $($aFiles.Count) programs, $($aFailed.Count) failed"
if ($aFailed.Count -ne 0) { exit 1 }
exit 0
