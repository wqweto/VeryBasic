# Writes the version of the next release where the programs and their tests have it: build\set-version.ps1 1.0.1
param([Parameter(Mandatory)][ValidatePattern('^\d+\.\d+\.\d+$')][string]$Version)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
$aParts = $Version.Split('.')
$oLatin = [Text.Encoding]::GetEncoding(28591)

function Edit-File([string]$Name, [string]$Pattern, [string]$Text) {
    $sFile = Join-Path $sRoot $Name
    $sOld = [IO.File]::ReadAllText($sFile, $oLatin)
    if ($sOld -notmatch $Pattern) { throw "$Name has no version" }
    [IO.File]::WriteAllText($sFile, [regex]::Replace($sOld, $Pattern, $Text), $oLatin)
}

Edit-File 'src\Cli\veb.vbp' '(?m)^MajorVer=\d+' "MajorVer=$($aParts[0])"
Edit-File 'src\Cli\veb.vbp' '(?m)^MinorVer=\d+' "MinorVer=$($aParts[1])"
Edit-File 'src\Cli\veb.vbp' '(?m)^RevisionVer=\d+' "RevisionVer=$($aParts[2])"
Edit-File 'src\Ide\main.veb' '(?m)^Attribute App\.Version = "[^"]*"' "Attribute App.Version = `"$Version`""
Edit-File 'test\cli\version.test' '(?m)^veb \d+\.\d+\.\d+,' "veb $Version,"
"Version $Version"
