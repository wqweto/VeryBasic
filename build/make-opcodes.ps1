# Generates src/Core/mdOpcodes.bas and doc/OPCODES.md from an opcode table
param(
    [string]$Table,
    [string]$ModuleFile,
    [string]$DocFile
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
if (-not $Table) { $Table = Join-Path $PSScriptRoot 'opcodes.txt' }
if (-not $ModuleFile) { $ModuleFile = Join-Path $sRoot 'src\Core\mdOpcodes.bas' }
if (-not $DocFile) { $DocFile = Join-Path $sRoot 'doc\OPCODES.md' }

$aOperands = 'value', 'const', 'slot', 'global', 'target', 'proc', 'builtin', 'type', 'field'
$lFormat = 0
$aTypes = @()
$oSets = @{}
$sGroup = ''
$oByCode = @{}
$oByName = @{}
$aFamilies = @()
$lLine = 0

function Stop-Table([string]$Text) {
    throw "$Table($lLine): $Text"
}

function Test-Stack([string]$Stack, [bool]$IsFamily, [string]$Operand) {
    if ($Stack -eq '-' -or $Stack -eq '*') { return }
    foreach ($sItem in $Stack.Split(',')) {
        if ($sItem -ceq 'T') {
            if (-not $IsFamily) { Stop-Table "T needs a family name such as Add{Num}" }
        } elseif ($sItem -ceq 'S') {
            if ($Operand -ne 'type') { Stop-Table "S needs the operand 'type'" }
        } elseif ($sItem -cne 'Ref' -and $aTypes -cnotcontains $sItem) {
            Stop-Table "Unknown type '$sItem'"
        }
    }
}

foreach ($sText in [IO.File]::ReadAllLines($Table)) {
    $lLine++
    $sText = $sText.Trim()
    if ($sText -eq '' -or $sText.StartsWith('#')) { continue }
    $aParts = $sText -split '\s+'
    switch -CaseSensitive ($aParts[0]) {
        'format' { $lFormat = [int]$aParts[1]; continue }
        'types' { $aTypes = @($aParts | Select-Object -Skip 1); continue }
        'group' { $sGroup = $sText.Substring(5).Trim(); continue }
        'set' {
            $aItems = @($aParts | Select-Object -Skip 2)
            foreach ($sItem in $aItems) {
                if ($aTypes -cnotcontains $sItem) { Stop-Table "Unknown type '$sItem'" }
            }
            $oSets[$aParts[1]] = $aItems
            continue
        }
        default {
            $aParts = $sText -split '\s+', 6
            if ($aParts.Count -ne 6) { Stop-Table 'Expected: code name operand pops pushes description' }
            if ($aParts[0] -notmatch '^[0-9A-Fa-f]{3}$') { Stop-Table "Invalid code '$($aParts[0])'" }
            if ($aParts[1] -notmatch '^([A-Z][A-Za-z]*)(\{(\w+)\})?$') { Stop-Table "Invalid name '$($aParts[1])'" }
            $lBase = [Convert]::ToInt32($aParts[0], 16)
            $sName = $Matches[1]
            $bFamily = $Matches.ContainsKey(3)
            $aMembers = @('')
            if ($bFamily) {
                if (-not $oSets.ContainsKey($Matches[3])) { Stop-Table "Unknown set '$($Matches[3])'" }
                $aMembers = $oSets[$Matches[3]]
            }
            if ($aParts[2] -ne '-' -and $aOperands -cnotcontains $aParts[2]) { Stop-Table "Unknown operand '$($aParts[2])'" }
            if ($sGroup -eq '') { Stop-Table 'Instruction before the first group' }
            Test-Stack $aParts[3] $bFamily $aParts[2]
            Test-Stack $aParts[4] $bFamily $aParts[2]
            foreach ($sMember in $aMembers) {
                $lCode = $lBase
                if ($bFamily) { $lCode += [Array]::IndexOf($aTypes, $sMember) }
                $sFull = $sName + $sMember
                if ($oByCode.ContainsKey($lCode)) { Stop-Table ('{0} has the same code {1:X3} as {2}' -f $sFull, $lCode, $oByCode[$lCode].Name) }
                if ($oByName.ContainsKey($sFull)) { Stop-Table "Duplicate name '$sFull'" }
                $lPops = 0
                if ($aParts[3] -eq "*") { $lPops = -1 } elseif ($aParts[3] -ne "-") { $lPops = $aParts[3].Split(",").Count }
                $sPush = $aParts[4]
                if ($sPush -ceq "T") { $sPush = $sMember } elseif ($sPush -ceq "Ref") { $sPush = "Ptr" } elseif ($sPush -ceq "*") { $sPush = "" }
                $oByCode[$lCode] = [pscustomobject]@{ Code = $lCode; Name = $sFull; Operand = $aParts[2]; Group = $sGroup; Pops = $lPops; Push = $sPush }
                $oByName[$sFull] = $lCode
            }
            $aFamilies += [pscustomobject]@{ Code = $lBase; Name = $sName; Types = ($aMembers -join ' '); Operand = $aParts[2]
                Pops = $aParts[3]; Pushes = $aParts[4]; Text = $aParts[5]; Group = $sGroup }
        }
    }
}
if ($lFormat -lt 1) { throw "${Table}: Missing format number" }
if ($oByCode.Count -eq 0) { throw "${Table}: No instructions" }
$aOpcodes = @($oByCode.Values | Sort-Object Code)

function Write-Changed([string]$Path, [string]$Text) {
    if ((Test-Path $Path) -and [IO.File]::ReadAllText($Path) -ceq $Text) { return }
    [IO.File]::WriteAllText($Path, $Text, [Text.Encoding]::ASCII)
    Write-Host "  written $Path"
}

function Get-Proper([string]$Text) {
    $Text.Substring(0, 1).ToUpperInvariant() + $Text.Substring(1)
}

#--- VB6 module
$sBar = "'========================================================================="
$aOut = @(
    'Attribute VB_Name = "mdOpcodes"'
    $sBar, "'", "' VeryBasic", "'", "' Bytecode instructions. Generated from build/opcodes.txt, do not edit", "'", $sBar
    'Option Explicit', 'DefObj A-Z', ''
    $sBar, "' Public enums", $sBar, ''
    'Public Enum UcsDataTypeEnum'
    '    ucsTypNone = -1'
)
for ($lIdx = 0; $lIdx -lt $aTypes.Count; $lIdx++) { $aOut += "    ucsTyp$($aTypes[$lIdx]) = $lIdx" }
$aOut += 'End Enum', '', 'Public Enum UcsOperandEnum', '    ucsOpdNone = 0'
for ($lIdx = 0; $lIdx -lt $aOperands.Count; $lIdx++) { $aOut += "    ucsOpd$(Get-Proper $aOperands[$lIdx]) = $($lIdx + 1)" }
$aOut += 'End Enum', '', 'Public Enum UcsOpcodeEnum'
$sGroup = ''
foreach ($oItem in ($aOpcodes | Sort-Object @{ Expression = { [Array]::IndexOf(@($aFamilies.Group), $_.Group) } }, Code)) {
    if ($oItem.Group -ne $sGroup) {
        $sGroup = $oItem.Group
        $aOut += "    '--- $($sGroup.ToLowerInvariant())"
    }
    $aOut += '    ucsOpc{0} = &H{1:X}' -f $oItem.Name, $oItem.Code
}
$aOut += 'End Enum', '', $sBar, "' Constants and member variables", $sBar, ''
$aOut += 'Public Const LNG_BYTECODE_FORMAT        As Long = ' + $lFormat
$aOut += 'Public Const LNG_OPCODE_FAMILY          As Long = &HFF0'
$aOut += 'Public Const LNG_OPCODE_TYPE            As Long = &HF'
$aOut += 'Public Const LNG_OPCODE_TYPES           As Long = 16'
$aOut += '', $sBar, "' Functions", $sBar, ''
$aOut += 'Public Function GetOpcodeName(ByVal eOpcode As UcsOpcodeEnum) As String', '    Select Case eOpcode'
foreach ($oItem in $aOpcodes) { $aOut += "    Case ucsOpc$($oItem.Name)", "        GetOpcodeName = `"$($oItem.Name)`"" }
$aOut += '    End Select', 'End Function', ''
$aOut += 'Public Function GetOpcodeOperand(ByVal eOpcode As UcsOpcodeEnum) As UcsOperandEnum', '    Select Case eOpcode'
foreach ($sOperand in $aOperands) {
    $aItems = @($aOpcodes | Where-Object { $_.Operand -ceq $sOperand } | ForEach-Object { "ucsOpc$($_.Name)" })
    for ($lIdx = 0; $lIdx -lt $aItems.Count; $lIdx += 4) {
        $aOut += '    Case ' + ($aItems[$lIdx..([Math]::Min($lIdx + 3, $aItems.Count - 1))] -join ', ')
        $aOut += "        GetOpcodeOperand = ucsOpd$(Get-Proper $sOperand)"
    }
}
$aOut += '    End Select', 'End Function', ''

function Add-Cases($Items, [string]$Result) {
    $aNames = @($Items | ForEach-Object { "ucsOpc$($_.Name)" })
    for ($lIdx = 0; $lIdx -lt $aNames.Count; $lIdx += 4) {
        '    Case ' + ($aNames[$lIdx..([Math]::Min($lIdx + 3, $aNames.Count - 1))] -join ', ')
        "        $Result"
    }
}

$aOut += "'--- number of values taken from the stack, -1 if it depends on the operand"
$aOut += 'Public Function GetOpcodePops(ByVal eOpcode As UcsOpcodeEnum) As Long', '    Select Case eOpcode'
foreach ($lPops in $aOpcodes.Pops | Where-Object { $_ -ne 0 } | Sort-Object -Unique) { $aOut += Add-Cases ($aOpcodes | Where-Object { $_.Pops -eq $lPops }) "GetOpcodePops = $lPops" }
$aOut += '    End Select', 'End Function', ''
$aOut += "'--- type of the value put on the stack, ucsTypPtr for the address of a variable"
$aOut += 'Public Function GetOpcodePush(ByVal eOpcode As UcsOpcodeEnum) As UcsDataTypeEnum', '    Select Case eOpcode'
foreach ($sType in $aTypes) {
    $aItems = @($aOpcodes | Where-Object { $_.Push -ceq $sType })
    if ($aItems.Count -gt 0) { $aOut += Add-Cases $aItems "GetOpcodePush = ucsTyp$sType" }
}
$aOut += '    Case Else', '        GetOpcodePush = ucsTypNone', '    End Select', 'End Function', ''
Write-Changed $ModuleFile ($aOut -join "`r`n")

#--- reference
$aOut = @(
    '# Bytecode instructions', ''
    'Generated from `build/opcodes.txt`, do not edit.', ''
    "Bytecode format: $lFormat. Instructions: $($aOpcodes.Count).", ''
    'Code is a sequence of 32-bit numbers. An instruction is one number, followed by one more if it has an operand.'
    'For an instruction with several types, the code is the base code plus the number of the type, and the type is added to the name, as in `AddLong`.', ''
    '| Operand | Meaning |', '|---|---|'
    '| value | The value itself |', '| const | Index in the constant table |', '| slot | Local variable or parameter |'
    '| global | Module variable |', '| target | Position in the code of the procedure |', '| proc | Index in the procedure table |'
    '| builtin | Number of a built-in function |', '| type | Number of a type, from 64 on in the type table of the program |'
    '| field | Number of a type in the table times 65536 plus the number of the field |', ''
    'In the stack columns `T` is the type of the instruction, `S` the type given by the operand, `Ref` the address of a variable, and `*` depends on the operand. The last one listed is on top of the stack.', ''
    '## Types', '', '| Number | Type |', '|---|---|'
)
for ($lIdx = 0; $lIdx -lt $aTypes.Count; $lIdx++) { $aOut += "| $lIdx | $($aTypes[$lIdx]) |" }
$sGroup = ''
foreach ($oItem in $aFamilies) {
    if ($oItem.Group -ne $sGroup) {
        $sGroup = $oItem.Group
        $aOut += '', "## $sGroup", '', '| Code | Name | Types | Operand | Pops | Pushes | Description |', '|---|---|---|---|---|---|---|'
    }
    $aOut += '| {0:X3} | {1} | {2} | {3} | {4} | {5} | {6} |' -f $oItem.Code, $oItem.Name, $oItem.Types,
        $oItem.Operand.Replace('-', ''), $oItem.Pops.Replace('-', '').Replace('*', '`*`'), $oItem.Pushes.Replace('-', '').Replace('*', '`*`'), $oItem.Text
}
Write-Changed $DocFile (($aOut -join "`n") + "`n")
Write-Host "  $($aOpcodes.Count) instructions, format $lFormat"
