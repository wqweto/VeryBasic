# Compiles the test programs with VB6 and compares the expected output of the tests with it
#
# Only the number of an error is compared, because VB6 does not know its place.
# With -Update the output and the exit code from VB6 are written in the tests
param(
    [string]$Filter = '*',
    [switch]$Update
)
$sHelper = Join-Path $PSScriptRoot 'vb6\vb6.ps1'
. $sHelper

$aResults = Get-ChildItem $PSScriptRoot -Recurse -Filter '*.test' | Where-Object { $_.BaseName -like $Filter } | Sort-Object FullName | ForEach-Object -ThrottleLimit 2 -Parallel {
    . $using:sHelper
    $oFile = $_
    $sTest = [IO.File]::ReadAllText($oFile.FullName).Replace("`r", '')
    if ($sTest -notmatch '(?m)^args: run (\S+\.veb)$' -or $sTest -match '(?m)^vb6: no$') { return }
    $sSource = Join-Path $oFile.DirectoryName $Matches[1]
    $sInput = if ($sTest -match '(?m)^input: (.*)$') { $Matches[1].Replace('\n', "`r`n") } else { '' }
    $sText = ''
    try {
        $sExe = Build-Vb6 $oFile.BaseName (Convert-ToVb6 ([IO.File]::ReadAllText($sSource))) -PCode -Folder $oFile.DirectoryName
        $oResult = Invoke-Program $sExe '' $oFile.DirectoryName $sInput
    } catch {
        return [pscustomobject]@{ Name = $oFile.BaseName; Text = "$($_.Exception.Message)`n" }
    }
    $sHead = ($sTest -split '(?m)^--- ')[0]
    $sOutput = if ($sTest -match '(?ms)^--- output\n(.*?)(^--- error\n|\z)') { $Matches[1] } else { '' }
    $sError = if ($sTest -match '(?ms)^--- error\n(.*)\z') { $Matches[1] } else { '' }
    if ($using:Update) {
        $sHead = $sHead -replace '(?m)^exit: .*\n', ''
        if ($oResult.Exit -ne '0') { $sHead += "exit: $($oResult.Exit)`n" }
        $sNew = "$sHead--- output`n$($oResult.Output)"
        if (-not $sNew.EndsWith("`n")) { $sNew += "`n" }
        if ($oResult.Error) { $sNew += "--- error`n" + $(if ($sError) { $sError } else { $oResult.Error }) }
        [IO.File]::WriteAllText($oFile.FullName, $sNew.Replace("`n", "`r`n"))
        return [pscustomobject]@{ Name = $oFile.BaseName; Text = '' }
    }
    $sExit = if ($sHead -match '(?m)^exit: (\d+)$') { $Matches[1] } else { '0' }
    $sNumber = if ($sError -match '\berror (\d+)') { $Matches[1] } else { '' }
    $sVb6Number = if ($oResult.Error -match '\berror (\d+)') { $Matches[1] } else { '' }
    if ($sOutput.TrimEnd("`n") -cne $oResult.Output.TrimEnd("`n")) { $sText += "    VB6 output:`n$($oResult.Output)" }
    if ($sExit -ne "$($oResult.Exit)") { $sText += "    VB6 exit code: $($oResult.Exit)`n" }
    if ($sNumber -ne $sVb6Number) { $sText += "    VB6 error: $sVb6Number`n" }
    [pscustomobject]@{ Name = $oFile.BaseName; Text = $sText }
}
$lFailed = 0
foreach ($oItem in $aResults | Sort-Object Name) {
    if ($oItem.Text -ne '') {
        $lFailed++
        Write-Host "  DIFFERENT $($oItem.Name)`n$($oItem.Text)"
    }
}
Write-Host "  $(@($aResults).Count - $lFailed) equal, $lFailed different"
if ($lFailed -ne 0) { exit 1 }
exit 0
