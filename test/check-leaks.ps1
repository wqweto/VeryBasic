# Runs the programs of test\lang many times in one process and reports the ones that leave memory behind. A form with a
# menu bar cannot be checked, SetMenu of Windows keeps a block for each window. With -X64 as programs of 64 bits
param([string]$Filter = '*', [int]$Timeout = 30, [int]$Parallel = 8, [switch]$X64)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$sExe = Join-Path $sRoot $(if ($X64) { 'bin\veb-x64.exe' } else { 'bin\veb.exe' })
$sLibrary = Join-Path $sRoot 'build\run-program.ps1'
#--- without the strings that OLE keeps for the next use
$env:OANOCACHE = '1'
$aFiles = @(Get-ChildItem (Join-Path $PSScriptRoot 'lang') -Filter "$Filter.veb" | Where-Object {
    $sTest = [IO.Path]::ChangeExtension($_.FullName, '.test')
    (Test-Path $sTest) -and [IO.File]::ReadAllText($sTest) -notmatch "(?m)^(input:|leaks: no|$(if ($X64) { 'x64: no|' })--- input)|args: (?!run )|^--- error\r?\n\S+: error 1\d\d\d:"
})
. $sLibrary
if ($PSVersionTable.PSVersion.Major -ge 7) {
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
    $oResult = Invoke-Program $sExe "leaks $($_.Name)" (Join-Path $PSScriptRoot 'lang') -Timeout $Timeout
    if ($oResult.Exit -ne '0') { [pscustomobject]@{ Name = $_.Name; Exit = $oResult.Exit; Error = $oResult.Error.Trim() } }
})
$aFailed | ForEach-Object { Write-Host "  LEAK $($_.Name): $($_.Error) exit $($_.Exit)" }
Write-Host "  $($aFiles.Count) programs, $($aFailed.Count) failed"
if ($aFailed.Count -ne 0) { exit 1 }
exit 0
