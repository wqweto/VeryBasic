# Runs run-tests.veb, the tests of VeryBasic that are written in VeryBasic, with veb test
param(
    [string]$Filter = '',
    [int]$Timeout = 120
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$oResult = Invoke-Program (Join-Path $sRoot 'bin\veb.exe') "test run-tests.veb $Filter" $PSScriptRoot -Timeout $Timeout
($oResult.Output + $oResult.Error).TrimEnd() -split "`r?`n" | ForEach-Object { "  $_" }
exit [int]($oResult.Exit -ne '0')
