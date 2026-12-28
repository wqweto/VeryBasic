# Generates src/Core/mdLibraryFiles.bas, which has the text of all files of the standard library
param(
    [string]$SourceFolder,
    [string]$ModuleFile
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
if (-not $SourceFolder) { $SourceFolder = Join-Path $sRoot 'src\Std' }
if (-not $ModuleFile) { $ModuleFile = Join-Path $sRoot 'src\Core\mdLibraryFiles.bas' }

#--- the file for C code has its extension in the name
$aFiles = @(Get-ChildItem $SourceFolder -Filter *.veb | Sort-Object Name) + @(Get-ChildItem (Join-Path $sRoot 'src\Native') -Filter *.h | Sort-Object Name)
$aCode = @()
$aCases = @()
foreach ($oFile in $aFiles) {
    #--- not in one piece, because the size of a procedure is limited
    $aLines = [IO.File]::ReadAllLines($oFile.FullName)
    $aCases += "    Case `"$($(if ($oFile.Extension -eq '.h') { $oFile.Name } else { $oFile.BaseName }).ToLower())`""
    for ($lPart = 0; $lPart * 100 -lt $aLines.Count; $lPart++) {
        $sProcedure = "pvAdd$($oFile.BaseName)$($lPart + 1)"
        $aCases += "        $sProcedure cLines"
        $aCode += '', "Private Sub $sProcedure(cLines As Collection)"
        foreach ($sLine in $aLines | Select-Object -Skip ($lPart * 100) -First 100) {
            $sText = $sLine.Replace('"', '""')
            $aCode += if ($sLine) { '    cLines.Add "' + $sText + '"' } else { '    cLines.Add vbNullString' }
        }
        $aCode += 'End Sub'
    }
}
$aHead = @'
Attribute VB_Name = "mdLibraryFiles"
'=========================================================================
'
' VeryBasic
'
' The files of the standard library. Generated from src/Std by
' make-library.ps1, do not edit
'
'=========================================================================
Option Explicit
DefObj A-Z

'=========================================================================
' Functions
'=========================================================================

'--- the name is without a folder and an extension
Public Function GetLibraryText(sName As String, sText As String) As Boolean
    Dim cLines          As Collection

    Set cLines = New Collection
    Select Case LCase$(sName)
CASES
    End Select
    '--- a line end after the last line
    cLines.Add vbNullString
    sText = ConcatCollection(cLines, vbCrLf)
    GetLibraryText = (LenB(sText) <> 0)
End Function
'@
$sText = ($aHead.Replace("`r", '').Replace('CASES', $aCases -join "`n") + "`n" + ($aCode -join "`n") + "`n").Replace("`n", "`r`n")
if (-not (Test-Path $ModuleFile) -or [IO.File]::ReadAllText($ModuleFile) -cne $sText) { [IO.File]::WriteAllText($ModuleFile, $sText, [Text.Encoding]::ASCII) }
Write-Host "  $($aFiles.Count) files"
