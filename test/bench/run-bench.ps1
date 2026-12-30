# Times the programs in this folder with veb and with VB6, as bytecode or P-code and as native code
#
# Native code is made with the compiler that comes with veb and with another one, -Compiler, by default the one that
# --optimize uses. The time of a program that does nothing is subtracted. Every time is the best of several runs
param(
    [string]$Filter = '*',
    [int]$Runs = 3,
    [string]$Compiler = 'clang'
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

function Build-Native([string]$File, [string]$Compiler) {
    $sBuilt = Join-Path $g_sTemp "veb-$([IO.Path]::GetFileNameWithoutExtension($File))-$([IO.Path]::GetFileNameWithoutExtension($Compiler)).exe"
    $oResult = Invoke-Program $g_sVeb "build `"$File`" --cc `"$Compiler`" -o `"$sBuilt`"" $g_sTemp -Timeout 60
    if ($oResult.Exit -ne '0') { throw $oResult.Error }
    $sBuilt
}

New-Item -ItemType Directory -Force $g_sTemp | Out-Null
$sEmpty = Join-Path $g_sTemp 'empty.veb'
[IO.File]::WriteAllText($sEmpty, "Sub Main()`nEnd Sub`n")
$dblVeb = (Measure-Program $g_sVeb "run `"$sEmpty`"").Time
$dblBuilt = (Measure-Program (Build-Native $sEmpty 'tcc') '').Time
$dblVb6 = (Measure-Program (Build-Vb6 'bench-empty' (Convert-ToVb6 ([IO.File]::ReadAllText($sEmpty)))) '').Time
Write-Host ('{0,-12}{1,8}{2,12}{3,12}{4,12}{5,12}{6,14}{7,15}' -f 'ms', 'veb', 'native', "native $([IO.Path]::GetFileNameWithoutExtension($Compiler))", 'P-code', 'VB6 native', 'veb/P-code', 'native/P-code')
foreach ($oFile in Get-ChildItem $PSScriptRoot -Filter "$Filter.veb" | Sort-Object Name) {
    $sCode = Convert-ToVb6 ([IO.File]::ReadAllText($oFile.FullName))
    $oVeb = Measure-Program $g_sVeb "run `"$($oFile.FullName)`""
    $oBuilt = Measure-Program (Build-Native $oFile.FullName 'tcc') ''
    $oOther = Measure-Program (Build-Native $oFile.FullName $Compiler) ''
    $oPCode = Measure-Program (Build-Vb6 "bench-$($oFile.BaseName)" $sCode -PCode) ''
    $oNative = Measure-Program (Build-Vb6 "bench-$($oFile.BaseName)-native" $sCode) ''
    if ($oVeb.Output -ne $oPCode.Output) { throw "$($oFile.Name): veb $($oVeb.Output) VB6 $($oPCode.Output)" }
    if ($oVeb.Output -ne $oBuilt.Output) { throw "$($oFile.Name): veb $($oVeb.Output) native $($oBuilt.Output)" }
    if ($oVeb.Output -ne $oOther.Output) { throw "$($oFile.Name): veb $($oVeb.Output) $Compiler $($oOther.Output)" }
    $dblTime = [Math]::Max(0, $oVeb.Time - $dblVeb)
    $dblPCode = [Math]::Max(1, $oPCode.Time - $dblVb6)
    $dblFast = [Math]::Max(0, $oBuilt.Time - $dblBuilt)
    Write-Host ('{0,-12}{1,8:0}{2,12:0}{3,12:0}{4,12:0}{5,12:0}{6,14:0.0}{7,15:0.00}' -f $oFile.BaseName, $dblTime, $dblFast, ([Math]::Max(0, $oOther.Time - $dblBuilt)), $dblPCode, ([Math]::Max(0, $oNative.Time - $dblVb6)), ($dblTime / $dblPCode), ($dblFast / $dblPCode))
}
