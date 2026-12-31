# Generates src/Core/mdBuiltins.bas and doc/LIBRARY.md from builtins.txt
param(
    [string]$Table,
    [string]$ModuleFile,
    [string]$DocFile
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
if (-not $Table) { $Table = Join-Path $PSScriptRoot 'builtins.txt' }
if (-not $ModuleFile) { $ModuleFile = Join-Path $sRoot 'src\Core\mdBuiltins.bas' }
if (-not $DocFile) { $DocFile = Join-Path $sRoot 'doc\LIBRARY.md' }

$oTypeText = @{ Bool = 'Boolean'; Byte = 'Byte'; Int = 'Integer'; Long = 'Long'; Sng = 'Single'; Dbl = 'Double'; Cur = 'Currency'
    Date = 'Date'; Str = 'String'; Obj = 'Object'; Var = 'Variant'; Ref = 'variable'; Arr = 'ParamArray'; Same = 'type of the argument'; StrArr = 'String()' }
$aFunctions = @()
$aConstants = @()
$aDoc = @('# Built-in functions and constants', '', 'Generated from `build/builtins.txt`, do not edit. They work as in VB6. Values in square brackets are used when an argument is left out.')
$sGroup = ''
$bFunctions = $true
$lLine = 0
foreach ($sText in [IO.File]::ReadAllLines($Table)) {
    $lLine++
    $sText = $sText.Trim()
    if ($sText -eq '' -or $sText.StartsWith('#')) { continue }
    if ($sText.StartsWith('group ')) { $sGroup = $sText.Substring(6); $aDoc += '', "## $sGroup", ''; $bHeader = $false; continue }
    if ($sText -match '^const (\w+) (.+)$') {
        $sName = $Matches[1]
        $sValue = $Matches[2]
        if (-not $bHeader) { $aDoc += '| Constant | Value |', '|---|---|'; $bHeader = $true }
        $aDoc += "| ``$sName`` | $($sValue.Replace('"', '``')) |".Replace('````', 'empty string').Replace('``', '`')
        if ($sValue.StartsWith('"')) {
            $sType = 'Str'
            $aParts = @([regex]::Matches($sValue.Trim('"'), '\\(.)') | ForEach-Object { 'Chr$({0})' -f @{ b = 8; r = 13; n = 10; f = 12; '0' = 0; t = 9; v = 11 }[$_.Groups[1].Value] })
            $sValue = if ($aParts.Count) { $aParts -join ' & ' } else { 'vbNullString' }
        } else {
            $sType = 'Long'
            $sValue = "$sValue&"
        }
        $aConstants += "    AddConstant `"$sName`", ucsTyp$sType, $sValue"
        continue
    }
    if ($sText -match '^names (\S+) (.+)$') {
        # for arguments with names; the types of the parameters are already known
        $oFunction = $aFunctions | Where-Object Name -ceq $Matches[1]
        $aNames = $Matches[2] -split '\s+'
        $aItems = $oFunction.Params.Split(',')
        if ($aNames.Count -ne $aItems.Count) { throw "$Table($lLine): Expected: $($aItems.Count) names" }
        $oFunction.Params = @(for ($lIdx = 0; $lIdx -lt $aItems.Count; $lIdx++) { "$($aNames[$lIdx]):$($aItems[$lIdx])" }) -join ','
        continue
    }
    $aParts = $sText -split '\s+', 3
    if ($aParts.Count -ne 3) { throw "$Table($lLine): Expected: name result parameters" }
    if (-not $bHeader) { $aDoc += '| Function | Result | Parameters |', '|---|---|---|'; $bHeader = $true }
    $aFunctions += [pscustomobject]@{ Name = $aParts[0]; Enum = $aParts[0].Replace('.', '').Replace(':', ''); Result = $aParts[1]; Params = $aParts[2] }
    if ($aParts[0] -notmatch '^Let:|^File:|Var$') {
        $sParams = ''
        if ($aParts[2] -ne '-') {
            $sParams = @($aParts[2].Split(',') | ForEach-Object {
                $aItem = $_.Replace('*', '') -split '=', 2
                $sItem = $oTypeText[$aItem[0]]
                if ($aItem.Count -eq 2) { $sItem += $(if ($aItem[1] -eq 'missing') { ' []' } else { " [$($aItem[1])]" }) }
                $sItem
            }) -join ', '
        }
        $aDoc += "| ``$($aParts[0])`` | $(if ($aParts[1] -ne '-') { $oTypeText[$aParts[1]] }) | $sParams |"
    }
}

function Write-Changed([string]$Path, [string]$Text) {
    if ((Test-Path $Path) -and [IO.File]::ReadAllText($Path) -ceq $Text) { return }
    [IO.File]::WriteAllText($Path, $Text, [Text.Encoding]::ASCII)
    Write-Host "  written $Path"
}

$sBar = "'========================================================================="
$aOut = @(
    'Attribute VB_Name = "mdBuiltins"'
    $sBar, "'", "' VeryBasic", "'", "' Built-in functions and constants. Generated from build/builtins.txt, do not edit", "'", $sBar
    'Option Explicit', 'DefObj A-Z', ''
    $sBar, "' Public enums", $sBar, ''
    'Public Enum UcsBuiltinEnum', '    ucsBltNone = 0'
)
$aFunctions | ForEach-Object { $aOut += "    ucsBlt$($_.Enum)" }
$aOut += '    ucsBltMax', 'End Enum', '', $sBar, "' Functions", $sBar, '', 'Public Sub LoadBuiltins()'
foreach ($oItem in $aFunctions) {
    $sResult = switch ($oItem.Result) { '-' { 'ucsTypNone' } 'Same' { 'LNG_TYPE_SAME' } 'StrArr' { 'LNG_TYPE_STRINGS' } default { "ucsTyp$_" } }
    $sParams = $oItem.Params.Replace('"', '').Replace('-,', ',')
    if ($sParams -eq '-') { $sParams = '' }
    $aOut += "    AddBuiltin `"$($oItem.Name)`", $sResult, `"$sParams`""
}
$aOut += 'End Sub', '', 'Public Sub LoadConstants()'
$aOut += $aConstants
$aOut += 'End Sub', ''
$aDoc += '', '## Library files', '', 'Written in VeryBasic, in `src/Std`. Their names need no `Import` and are used with the prefix, such as `Console.WriteLine`.', '', '| Name | Declaration |', '|---|---|'
foreach ($oFile in Get-ChildItem (Join-Path (Split-Path $PSScriptRoot) 'src\Std') -Filter *.veb | Sort-Object Name) {
    foreach ($sLine in [IO.File]::ReadAllLines($oFile.FullName)) {
        if ($sLine -match '^Public (?:Sub|Function|Property Get|Const) (\w+)(.*)$') {
            $aDoc += "| ``$($oFile.BaseName).$($Matches[1])`` | ``$($sLine.Substring(7) -replace '\s+As\b', ' As' -replace '\s*=.*$')`` |"
        }
    }
}
Write-Changed $ModuleFile ($aOut -join "`r`n")
Write-Changed $DocFile (($aDoc -join "`r`n") + "`r`n")
Write-Host "  $($aFunctions.Count) functions, $($aConstants.Count) constants"