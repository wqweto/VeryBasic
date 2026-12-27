# Calculates every operator and conversion for all pairs of types with veb and with VB6
#
# A case that fails ends the VeryBasic program, which then starts again from the next case.
# The cases are split in small programs that run at the same time.
# VB6 uses P-code like its IDE, because its native code calculates some Byte operators wrong
param(
    [int]$ShowMax = 40,
    [switch]$Native,
    [int]$CasesPerFile = 200
)
. (Join-Path $PSScriptRoot 'vb6\vb6.ps1')

$oTypes = [ordered]@{
    Boolean  = 'True', 'False'
    Byte     = '200', '7', '255'
    Integer  = '32767', '-5', '2'
    Long     = '2147483647', '-3', '70000'
    Single   = '2.5', '-7', '1E+30'
    Double   = '2.5', '-0.5', '1E+200'
    Currency = '12.3456', '-900000000000', '2'
    Date     = '#2/3/2001#', '#12:00:00 PM#'
    String   = '"12"', '"abc"', '"-1"'
}
$aOperators = '+', '-', '*', '/', '\', 'Mod', '^', '&', '=', '<>', '<', '<=', '>', '>=', 'And', 'Or', 'Xor', 'Eqv', 'Imp'
$aStrings = '""', '" 5 "', '"1E3"', '"&H10"', '"True"', '"#TRUE#"', '"40000"', '"-0"', '"99999999999"', '"2001-02-03"', '"12:30"', '"1e400"', '"x"', '"(5)"'
$oNumbers = @{
    Single = '0.5', '1.5', '-0.5', '0.1', '16777217', '32767.5', '255.5', '3E+9'
    Double = '0.5', '1.5', '2.5', '-0.5', '0.1', '255.5', '32767.5', '-32768.5', '2147483647.5', '-2147483648.5', '3E+38', '4E+38', '1E-50', '922337203685477.5', '3E+6', '-657434.5'
    Currency = '0.5', '2.5', '0.00005', '32767.5', '900000000000000', '-657435'
}
#--- these values fail with most operators, a few of them are enough
$aFewOperators = '+', '&', '=', 'And'
$oFewCases = @{ String2 = $aFewOperators; Single3 = $aFewOperators + '*', '/', '<'; Double3 = $aFewOperators + '*', '/', '<' }

#--- known differences: VB6 converts the String to Boolean, divides with more precision, reports error 5
$aKnown = @(
    '^m_Boolean\d (\\|Mod) m_String\d$'
    '^m_\w+ / m_Currency\d$'
    '^m_(Long|Single|Double|Currency)\d [+-] m_Date\d: VB6 error 5, veb error 6$'
)
$aCases = New-Object Collections.Generic.List[string]
$aVars = New-Object Collections.Generic.List[string]
$aInit = New-Object Collections.Generic.List[string]
foreach ($sType in $oTypes.Keys) {
    $lIdx = 0
    foreach ($sValue in $oTypes[$sType]) {
        $lIdx++
        $aVars.Add("Private m_$sType$lIdx As $sType")
        $aInit.Add("    m_$sType$lIdx = $sValue")
    }
}
foreach ($sLeft in $oTypes.Keys) {
    for ($lIdx = 1; $lIdx -le $oTypes[$sLeft].Count; $lIdx++) {
        $aCases.Add("-m_$sLeft$lIdx")
        $aCases.Add("Not m_$sLeft$lIdx")
    }
    foreach ($sRight in $oTypes.Keys) {
        foreach ($sOperator in $aOperators) {
            for ($lIdx = 1; $lIdx -le $oTypes[$sLeft].Count; $lIdx++) {
                for ($lJdx = 1; $lJdx -le $oTypes[$sRight].Count; $lJdx++) {
                    $bSkip = $false
                    foreach ($sName in "$sLeft$lIdx", "$sRight$lJdx") {
                        if ($sLeft -ne $sRight -and $oFewCases.ContainsKey($sName) -and $oFewCases[$sName] -notcontains $sOperator) { $bSkip = $true }
                    }
                    if (-not $bSkip) { $aCases.Add("m_$sLeft$lIdx $sOperator m_$sRight$lJdx") }
                }
            }
        }
    }
}
$oFunctions = [ordered]@{ CBool = 'Boolean'; CByte = 'Byte'; CInt = 'Integer'; CLng = 'Long'; CSng = 'Single'; CDbl = 'Double'; CCur = 'Currency'; CDate = 'Date'; CStr = 'String' }
$lExtra = 0
$aSources = @()
foreach ($sType in $oTypes.Keys) { for ($lIdx = 1; $lIdx -le $oTypes[$sType].Count; $lIdx++) { $aSources += "m_$sType$lIdx" } }
$oNumbers['String'] = $aStrings
foreach ($sType in 'Single', 'Double', 'Currency', 'String') {
    foreach ($sValue in $oNumbers[$sType]) {
        $lExtra++
        $aVars.Add("Private m_Extra$lExtra As $sType")
        $aInit.Add("    m_Extra$lExtra = $sValue")
        $aSources += "m_Extra$lExtra"
    }
}
foreach ($sFunction in $oFunctions.Keys) { foreach ($sSource in $aSources) { $aCases.Add("$sFunction($sSource)") } }

#--- one VB6 program for all cases, in procedures of 100
$sHead = ($aVars -join "`n") + "`n"
$oVb6 = New-Object Text.StringBuilder
$aCalls = @()
[void]$oVb6.Append("Option Explicit`n" + $sHead + "Private m_sText As String`n")
for ($lIdx = 0; $lIdx -lt $aCases.Count; $lIdx++) {
    if ($lIdx % 100 -eq 0) {
        if ($lIdx -gt 0) { [void]$oVb6.Append("End Sub`n") }
        [void]$oVb6.Append("Private Sub Test$($aCalls.Count)()`n    On Error Resume Next`n")
        $aCalls += "    Test$($aCalls.Count)"
    }
    [void]$oVb6.Append("    Err.Clear`n    m_sText = CStr($($aCases[$lIdx]))`n    Report $($lIdx + 1), Err.Number`n")
}
[void]$oVb6.Append("End Sub`n`nPrivate Sub Report(ByVal lCase As Long, ByVal lError As Long)`n    If lError <> 0 Then`n        Console.WriteLine lCase & `" error `" & lError`n    Else`n        Console.WriteLine lCase & `" `" & m_sText`n    End If`nEnd Sub`n`nPublic Function RunTest() As Long`n" + ($aInit -join "`n") + "`n" + ($aCalls -join "`n") + "`nEnd Function`n")

Write-Host "$($aCases.Count) cases"
$sExe = Build-Vb6 "operators$(if ($Native) { '-native' })" $oVb6.ToString() -PCode:(-not $Native)
$oResult = Invoke-Program $sExe '' $g_sTemp
if ($oResult.Exit -ne '0') { throw "The VB6 program failed: $($oResult.Error)" }
$oExpected = @{}
foreach ($sLine in $oResult.Output.TrimEnd("`n").Split("`n")) {
    $lPos = $sLine.IndexOf(' ')
    $oExpected[[int]$sLine.Substring(0, $lPos)] = $sLine.Substring($lPos + 1)
}
if ($oExpected.Count -ne $aCases.Count) { throw "VB6 calculated $($oExpected.Count) cases" }

$sFolder = Join-Path $g_sTemp "operators$(if ($Native) { '-native' })"
$aParts = for ($lFirst = 1; $lFirst -le $aCases.Count; $lFirst += $CasesPerFile) {
    $lLast = [Math]::Min($lFirst + $CasesPerFile - 1, $aCases.Count)
    $aLines = for ($lIdx = $lFirst; $lIdx -le $lLast; $lIdx++) { "    If m_lStart <= $lIdx Then Console.WriteLine `"$lIdx `" & CStr($($aCases[$lIdx - 1]))" }
    $sFile = Join-Path $sFolder "part$lFirst.veb"
    [IO.File]::WriteAllText($sFile, $sHead + "Private m_lStart As Long`n`nSub Main()`n" + ($aInit -join "`n") + "`n    m_lStart = CLng(Console.ReadLine)`n" + ($aLines -join "`n") + "`nEnd Sub`n")
    @{ File = $sFile; First = $lFirst; Last = $lLast }
}
$sHelper = Join-Path $PSScriptRoot 'vb6\vb6.ps1'
$aResults = $aParts | ForEach-Object -ThrottleLimit ([Math]::Min(8, [Math]::Max(1, [Environment]::ProcessorCount / 2))) -Parallel {
    . $using:sHelper
    $lStart = $_.First
    while ($lStart -le $_.Last) {
        $oResult = Invoke-Program $g_sVeb "run `"$($_.File)`"" $g_sTemp "$lStart`r`n"
        foreach ($sLine in $oResult.Output.TrimEnd("`n").Split("`n")) {
            if ($sLine -ne '') {
                $lPos = $sLine.IndexOf(' ')
                $lStart = [int]$sLine.Substring(0, $lPos)
                [pscustomobject]@{ Case = $lStart; Text = $sLine.Substring($lPos + 1) }
                $lStart++
            }
        }
        if ($oResult.Exit -ne '0') {
            if ($oResult.Error -notmatch '\(\d+,\d+\): error (\d+): ' -or [int]$Matches[1] -ge 1000) { throw "veb failed: $($oResult.Error)" }
            [pscustomobject]@{ Case = $lStart; Text = "error $($Matches[1])" }
            $lStart++
        } elseif ($lStart -le $_.Last) {
            throw "veb stopped before case $lStart of $($_.File)"
        }
    }
}
$oActual = @{}
foreach ($oItem in $aResults) { $oActual[$oItem.Case] = $oItem.Text }
$lFailed = 0
$lKnown = 0
for ($lIdx = 1; $lIdx -le $aCases.Count; $lIdx++) {
    if ($oActual[$lIdx] -cne $oExpected[$lIdx]) {
        $sText = "$($aCases[$lIdx - 1]): VB6 $($oExpected[$lIdx]), veb $($oActual[$lIdx])"
        if ($aKnown | Where-Object { $sText -match $_ -or $aCases[$lIdx - 1] -match $_ }) {
            $lKnown++
        } else {
            $lFailed++
            if ($lFailed -le $ShowMax) { Write-Host "  $sText" }
        }
    }
}
Write-Host "  $($aCases.Count - $lFailed - $lKnown) equal, $lKnown known differences, $lFailed other differences"
if ($lFailed -ne 0) { exit 1 }
exit 0
