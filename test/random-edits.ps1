# Pauses test\debug\mixed.veb and the programs of test\lang at random points, changes their text without
# changing what they do and compares the output with an ordinary run
#
# The same -Seed gives the same edits. A session that fails is kept in the folder given at the end, with the
# input for the debugger, so it can be repeated by hand
param(
    [string]$Filter = '*',
    [int]$Sessions = 200,
    [int]$Seed = 1,
    [int]$Parallel = 4,
    [int]$Timeout = 20
)
Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$sRoot = Split-Path $PSScriptRoot
. (Join-Path $sRoot 'build\run-program.ps1')
$sExe = Join-Path $sRoot 'bin\veb.exe'
$sTemp = Join-Path ([IO.Path]::GetTempPath()) "veb-random-$PID"
New-Item -ItemType Directory $sTemp | Out-Null

$script:oRandom = $null
$script:aText = $null
$script:aCommands = $null
$script:lUnique = 0

function Get-Random0([int]$Count) { $script:oRandom.Next($Count) }

function Add-Line([int]$Line, [string]$Text) {
    $script:aText.Insert($Line - 1, $Text)
    $script:aCommands.Add("i $Line $Text")
}

function Remove-Line([int]$Line) {
    $script:aText.RemoveAt($Line - 1)
    $script:aCommands.Add("d $Line")
}

# Numbers of the first and the last line of every procedure
function Get-Procedures {
    $lStart = 0
    for ($lIdx = 1; $lIdx -le $script:aText.Count; $lIdx++) {
        $sLine = $script:aText[$lIdx - 1]
        if ($sLine -match '^\s*((Public|Private)\s+)?(Sub|Function)\s') {
            $lStart = $lIdx
        } elseif ($sLine -match '^\s*End (Sub|Function)' -and $lStart) {
            [pscustomobject]@{ Start = $lStart; End = $lIdx }
            $lStart = 0
        }
    }
}

# A new statement can stand before the line
function Test-Place([int]$Line) {
    if ($script:aText[$Line - 2] -match '(^|\s)_$') { return $false }
    for ($lIdx = $Line - 1; $lIdx -ge 1; $lIdx--) {
        if ($script:aText[$lIdx - 1] -match "^\s*('.*)?$") { continue }
        return $script:aText[$lIdx - 1] -notmatch '^\s*Select Case'
    }
    return $false
}

function Test-Simple([int]$Line) {
    $sLine = $script:aText[$Line - 1]
    $sLine -match '^\s+(Console\.|\w+ = |\w+\$? = )' -and $sLine -notmatch '\s_$' -and $script:aText[$Line - 2] -notmatch '\s_$' -and $sLine -notmatch ':'
}

function Edit-Text {
    $aProcedures = @(Get-Procedures)
    $oProcedure = $aProcedures[(Get-Random0 $aProcedures.Count)]
    $lLine = $oProcedure.Start + 1 + (Get-Random0 ($oProcedure.End - $oProcedure.Start))
    $script:lUnique++
    $lId = $script:lUnique
    switch (Get-Random0 10) {
    0 { if (Test-Place $lLine) { Add-Line $lLine "    '--- comment $lId" } }
    1 { if (Test-Place $lLine) { Add-Line $lLine '' } }
    2 {
        #--- a variable and a statement that uses it
        if (Test-Place $lLine) {
            $sType = @('Long', 'String', 'Double', 'Currency', 'Byte')[(Get-Random0 5)]
            Add-Line $lLine "    vRnd$lId = 1"
            Add-Line ($oProcedure.Start + 1) "    Dim vRnd$lId As $sType"
        }
    }
    3 {
        #--- a statement moves into a block
        if (Test-Simple $lLine) {
            Add-Line $lLine '    If True Then'
            Add-Line ($lLine + 2) '    End If'
        }
    }
    4 {
        if (Test-Simple $lLine) {
            Add-Line $lLine '    Do'
            Add-Line ($lLine + 2) '    Loop While False'
        }
    }
    5 {
        #--- a new procedure and a call
        if (Test-Place $lLine) {
            Add-Line $lLine "    Added$lId `"x`", $lId"
            $lAt = $script:aText.Count + 1
            Add-Line $lAt "Private Sub Added$lId(sText As String, ByVal lValue As Long)"
            Add-Line ($lAt + 1) '    sText = sText & lValue'
            Add-Line ($lAt + 2) 'End Sub'
        }
    }
    6 {
        #--- a procedure moves to the end of the text or of its class
        $aLines = $script:aText.GetRange($oProcedure.Start - 1, $oProcedure.End - $oProcedure.Start + 1).ToArray()
        foreach ($sLine in $aLines) { Remove-Line $oProcedure.Start }
        $lAt = $script:aText.Count + 1
        for ($lIdx = $oProcedure.Start; $lIdx -le $script:aText.Count; $lIdx++) {
            if ($script:aText[$lIdx - 1] -match '^(End )?Class\b') {
                if ($Matches[1]) { $lAt = $lIdx }
                break
            }
        }
        foreach ($sLine in $aLines) { Add-Line $lAt $sLine; $lAt++ }
    }
    7 { Add-Line 1 "Private m_vRnd$lId As String" }
    8 {
        #--- an error, corrected with the next edit
        if (Test-Place $lLine) {
            Add-Line $lLine '    garbage = ((('
            $script:aCommands.Add('apply')
            $script:aCommands.Add('hold')
            Remove-Line $lLine
        }
    }
    9 {
        #--- removes something that was added
        for ($lIdx = 1; $lIdx -le $script:aText.Count; $lIdx++) {
            if ($script:aText[$lIdx - 1] -match "^    ('--- comment|Added|vRnd\w+ = 1)") {
                Remove-Line $lIdx
                break
            }
        }
    }
    }
}

# The texts of all files, in the order of their numbers in the debugger
function Read-Texts([string]$File) {
    $sFolder = Split-Path $File
    $aNames = , (Split-Path $File -Leaf)
    if ([IO.File]::ReadAllText($File) -match '(?m)^Import ') {
        $sOutput = (Invoke-Program $sExe "debug --inline $aNames" $sFolder -InputText "file`r`n" -Timeout $Timeout).Output
        #--- the files of the standard library are the last ones
        $aNames = [regex]::Matches($sOutput, '(?m)^[* ] \d+  (?!std\\)(.+)$') | ForEach-Object { $_.Groups[1].Value }
    }
    foreach ($sName in $aNames) {
        $aLines = New-Object Collections.Generic.List[string]
        $aLines.AddRange([string[]][IO.File]::ReadAllLines((Join-Path $sFolder $sName)))
        , $aLines
    }
}

function New-Session([string]$File, [int]$Number) {
    $script:oRandom = New-Object Random ($Seed * 100000 + $Number)
    $aTexts = @(Read-Texts $File)
    $script:aCommands = New-Object Collections.Generic.List[string]
    $script:aCommands.Add('x all')
    $script:lUnique = 0
    $lSteps = 1 + (Get-Random0 60)
    for ($lRound = 1 + (Get-Random0 6); $lRound -gt 0; $lRound--) {
        if ((Get-Random0 8) -eq 0) { $script:aCommands.Add('c 1') }
        for ($lStep = Get-Random0 $lSteps; $lStep -gt 0; $lStep--) { $script:aCommands.Add('sssssnno'[(Get-Random0 8)]) }
        $script:aCommands.Add('hold')
        for ($lEdit = 1 + (Get-Random0 4); $lEdit -gt 0; $lEdit--) {
            $lFile = Get-Random0 $aTexts.Count
            $script:aText = $aTexts[$lFile]
            if ($aTexts.Count -gt 1) { $script:aCommands.Add("file $($lFile + 1)") }
            Edit-Text
        }
        $script:aCommands.Add('apply')
    }
    $script:aCommands.Add('c')
    $script:aCommands -join "`r`n"
}

# What is left when the messages of the debugger are removed
function Get-ProgramOutput([string]$Text, [string]$File) {
    $sText = $Text.Replace("`r", '')
    $sText = $sText -replace '(?m)^> [^\n]*\n', ''
    #--- what Console.Write left on the line is not a part of the name after it
    foreach ($oMatch in [regex]::Matches([IO.File]::ReadAllText($File), '(?m)^\s*(?:Public |Private |Partial )*Class (\w+)')) {
        $sText = $sText -creplace "(?<=\w)($($oMatch.Groups[1].Value)\.[\w().]+( \[\w+\])?, line \d+:)", "`u{1}`$1"
    }
    #--- bracket-names.veb has procedures with a space in the name
    $sText = $sText -replace '(Print It|m_oTimer_On Done|[\w().]+)( \[\w+\])?, (\S+\.veb, )?(line \d+: ?[^\n]*|deleted line)\n', ''
    $sText = $sText -replace '\S+\.veb\(\d+,\d+\): error \d+: [^\n]*\n', ''
    $sText = $sText -replace 'The program does not stop at these errors when it handles them:\n  all\n', ''
    $sText = $sText -replace '(?m)^Note: [^\n]*\n', ''
    $sText = $sText -replace '(Paused|The program is not running, r starts it|The program has ended with exit code \d+)\n', ''
    $sText = $sText.Replace("`u{1}", '')
    $sText -replace '> $', ''
}

$aFiles = @(Get-ChildItem (Join-Path $PSScriptRoot 'lang') -Filter '*.veb' | Where-Object { $_.BaseName -like $Filter } | Sort-Object Name)
$aFiles = @($aFiles | Where-Object {
    $sTest = [IO.Path]::ChangeExtension($_.FullName, '.test')
    #--- drag-late follows the mouse, which other programs can move
    (Test-Path $sTest) -and $sTest -notlike '*\drag-late.test' -and [IO.File]::ReadAllText($sTest) -notmatch '(?m)^(--- error|input:|exit:)|args: (?!run )'
})
#--- the largest program gets half of the sessions
$aFiles += @(Get-Item (Join-Path $PSScriptRoot 'debug\mixed.veb') | Where-Object { $_.BaseName -like $Filter }) * [Math]::Max(1, $aFiles.Count)
if ($aFiles.Count -eq 0) { throw 'No programs' }
$oExpected = @{}
foreach ($oFile in $aFiles) {
    $oExpected[$oFile.Name] = (Invoke-Program $sExe "run $($oFile.Name)" $oFile.DirectoryName -Timeout $Timeout).output.Replace("`r", '')
}
$aSessions = foreach ($lIdx in 1..$Sessions) {
    $oFile = $aFiles[$lIdx % $aFiles.Count]
    [pscustomobject]@{ Number = $lIdx; File = $oFile.Name; Folder = $oFile.DirectoryName; Input = New-Session $oFile.FullName $lIdx }
}
$sLibrary = Join-Path $sRoot 'build\run-program.ps1'
$aResults = $aSessions | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    . $using:sLibrary
    $oResult = Invoke-Program $using:sExe "debug --inline $($_.File)" $_.Folder -InputText ($_.Input + "`r`n") -Timeout $using:Timeout
    [pscustomobject]@{ Session = $_; Exit = $oResult.exit; Output = $oResult.output; Error = $oResult.error }
}
$lFailed = 0
foreach ($oResult in $aResults | Sort-Object { $_.Session.Number }) {
    $sActual = Get-ProgramOutput $oResult.Output (Join-Path $oResult.Session.Folder $oResult.Session.File)
    if ($sActual -cne $oExpected[$oResult.Session.File] -or "$($oResult.Exit)" -ne '0' -or $oResult.Error) {
        $lFailed++
        $sName = Join-Path $sTemp $oResult.Session.Number
        [IO.File]::WriteAllText("$sName.input.txt", $oResult.Session.Input)
        [IO.File]::WriteAllText("$sName.output.txt", $oResult.Output + $oResult.Error)
        if ($lFailed -le 10) { Write-Host "  FAILED session $($oResult.Session.Number), $($oResult.Session.File), exit $($oResult.Exit)" }
    }
}
Write-Host "  $(@($aFiles.Name | Select-Object -Unique).Count) programs, $($Sessions - $lFailed) sessions passed, $lFailed failed"
if ($lFailed -ne 0) {
    Write-Host "  Details in $sTemp"
    exit 1
}
Remove-Item -Recurse $sTemp
exit 0