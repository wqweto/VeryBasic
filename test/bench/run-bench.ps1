# Times the programs in this folder with veb and with VB6, as P-code and as native code
#
# The time of a program that does nothing is subtracted. Every time is the best of several runs
param(
    [string]$Filter = '*',
    [int]$Runs = 3
)
. (Join-Path (Split-Path $PSScriptRoot) 'vb6\vb6.ps1')

function Measure-Program([string]$Exe, [string]$Arguments) {
    $dblBest = [double]::MaxValue
    for ($lIdx = 0; $lIdx -lt $Runs; $lIdx++) {
        $oWatch = [Diagnostics.Stopwatch]::StartNew()
        $oResult = Invoke-Program $Exe $Arguments $g_sTemp -Timeout 30
        $dblBest = [Math]::Min($dblBest, $oWatch.Elapsed.TotalMilliseconds)
        if ($oResult.Exit -ne '0') { throw "$Exe $Arguments failed: $($oResult.Error)" }
    }
    @{ Time = $dblBest; Output = $oResult.Output }
}

New-Item -ItemType Directory -Force $g_sTemp | Out-Null
$sEmpty = Join-Path $g_sTemp 'empty.veb'
[IO.File]::WriteAllText($sEmpty, "Sub Main()`nEnd Sub`n")
$dblVeb = (Measure-Program $g_sVeb "run `"$sEmpty`"").Time
$dblVb6 = (Measure-Program (Build-Vb6 'bench-empty' (Convert-ToVb6 ([IO.File]::ReadAllText($sEmpty)))) '').Time
Write-Host ('{0,-10}{1,10}{2,10}{3,10}{4,14}' -f 'ms', 'veb', 'P-code', 'native', 'veb/P-code')
foreach ($oFile in Get-ChildItem $PSScriptRoot -Filter "$Filter.veb" | Sort-Object Name) {
    $sCode = Convert-ToVb6 ([IO.File]::ReadAllText($oFile.FullName))
    $oVeb = Measure-Program $g_sVeb "run `"$($oFile.FullName)`""
    $oPCode = Measure-Program (Build-Vb6 "bench-$($oFile.BaseName)" $sCode -PCode) ''
    $oNative = Measure-Program (Build-Vb6 "bench-$($oFile.BaseName)-native" $sCode) ''
    if ($oVeb.Output -ne $oPCode.Output) { throw "$($oFile.Name): veb $($oVeb.Output) VB6 $($oPCode.Output)" }
    $dblTime = $oVeb.Time - $dblVeb
    $dblPCode = $oPCode.Time - $dblVb6
    Write-Host ('{0,-10}{1,10:0}{2,10:0}{3,10:0}{4,14:0.0}' -f $oFile.BaseName, $dblTime, $dblPCode, ($oNative.Time - $dblVb6), ($dblTime / $dblPCode))
}
