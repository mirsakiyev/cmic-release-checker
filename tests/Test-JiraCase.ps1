# Disposable selected masters, exercised through the interactive and automation entry points.
Write-Host 'Checking JIRA marker placement, migration, byte preservation, and recovery.'
$id = 'V12-023-2-02-HF-AMA-21'
$root = New-TestHotfix "jira\$id" 'placeholder' @{}
$sql = Join-Path $root 'sql'
$master = Join-Path $sql "$id.sql"
Move-Item -LiteralPath (Join-Path $sql 'master.sql') -Destination $master
$assignment = "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '$id';"
$message = 'JIRA hotfix case is missing from the master script.'
$prompt = 'Enter the JIRA build number (e.g. 12312 or BUILD-12312), or press Enter to skip:'
$label = 'Inserted JIRA hotfix case BUILD-00123 before the last SPOOL OFF'
$line = 'PROMPT JIRA HOTFIX CASE is BUILD-00123'
$cli = @('-HotfixPath', $root, '-MasterPath', $master)

$markers = @(
    'PROMPT JIRA HOTFIX CASE is BUILD-12312'
    'PROMPT -- JIRA HOTFIX CASE is BUILD-12312'
    'PROMPT - JIRA HOTFIX CASE is BUILD-12312'
    '-- Jira Hotfix Case is BUILD-9876'
    "PROMPT   jira`thotfix  case   IS  `tbuild-12312"
    'PROMPT JIRA HOTFIX CASE is BUILD-XXXXX'
    'SELECT ''JIRA HOTFIX CASE is BUILD-'' FROM dual;'
    "-- JIRA HOTFIX CASE is BUILD-old `r`nPROMPT -- jira hotfix CASE is BUILD-old"
)
foreach ($marker in $markers) {
    [IO.File]::WriteAllText($master, "$assignment`r`nSPOOL OFF`r`nEXIT`r`n$marker  ")
    $before = (Get-FileHash -LiteralPath $master).Hash
    $time = [IO.File]::GetLastWriteTimeUtc($master)
    $run = Run-Interactive $checker @($root, '', 'Y') 'jira-recorded' -NoFinalPause -Nested
    Assert-Equal $run.ExitCode 0 "An existing marker is accepted verbatim: $marker"
    Assert-True (-not $run.Output.Contains($prompt) -and -not $run.Output.Contains('Local file changes')) 'Recorded cases bypass input and edits'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $before 'Existing markers retain every byte'
    Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $time.Ticks 'An already correct master retains its timestamp'
}

$helper = Join-Path $sql 'driver.sql'
[IO.File]::WriteAllText($helper, $line)
$missing = "$assignment`n@driver.sql`n-- BUILD-9999`n-- JIRA HOTFIX CASE is`nBUILD-123`nSPOOL OFF`nEXIT"
[IO.File]::WriteAllText($master, $missing)
$csv = Join-Path $work 'jira-input.csv'
[pscustomobject]@{ HotfixPath=$root; MasterPath=$master } | Export-Csv -LiteralPath $csv -NoTypeInformation
foreach ($case in @(
    @{ Name='paths'; Arguments=$cli }
    @{ Name='nested'; Arguments=$cli + @('-IncludeNested','-DetailedReport','-NonInteractive') }
    @{ Name='csv'; Arguments=@('-InputCsv',$csv) }
)) {
    $run = Run-Cli $case.Arguments ('jira-' + $case.Name) $true
    $summary = Get-Content -LiteralPath $run.SummaryPath -Raw
    Assert-Equal $run.ExitCode 1 'A missing master marker alone gives exit 1 in automation'
    Assert-Equal ([regex]::Matches($summary, [regex]::Escape($message)).Count) 1 'One missing-case finding in the saved TXT'
    Assert-True (-not $summary.Contains('optional review') -and -not $summary.Contains('Local file changes')) 'Missing JIRA is independent of coverage and edits'
    $console = Get-Content -LiteralPath $run.Log -Raw
    Assert-True ($console.Contains($summary.TrimEnd()) -and -not $console.Contains($prompt)) 'Automation reports missing JIRA without asking for input'
    Assert-Equal ([IO.File]::ReadAllText($master)) $missing 'A helper marker, standalone ID and cross-line phrase cannot satisfy the check'
}
foreach ($case in @(@{ Name='skip'; Answers=@('') }, @{ Name='eof'; Answers=@() })) {
    $run = Run-Interactive $checker (@($root, '', 'Y') + $case.Answers) ('jira-' + $case.Name) -NoFinalPause
    Assert-Equal $run.ExitCode 1 'Empty or closed input skips insertion and reports a finding'
    Assert-True ($run.Output.Contains($prompt) -and $run.Output.Contains('Saved report')) 'The checker offers the prompt and completes the report'
    Assert-Equal ([IO.File]::ReadAllText($master)) $missing 'A skipped master is unchanged'
}
Remove-Item -LiteralPath $helper

$decoys = @'
PROMPT SPOOL OFF
REM SPOOL OFF
-- SPOOL OFF
/* compiler note
SPOOL OFF
*/
SELECT 'a doubled '' quote
SPOOL OFF
ends here' FROM dual;
SELECT q'[release text
SPOOL OFF
]' FROM dual;
SELECT "a quoted identifier
SPOOL OFF
" FROM dual;
SPOOL OFF.log
SPOOL "OFF"
'@
$noSpool = "$assignment`n$decoys`nEXIT"
[IO.File]::WriteAllText($master, $noSpool)
$hash = (Get-FileHash -LiteralPath $master).Hash
$stamp = [IO.File]::GetLastWriteTimeUtc($master)
$why = 'JIRA marker could not be inserted: no SPOOL OFF found in the master script'
$run = Run-Interactive $checker @($root, '', 'Y') 'jira-no-spool' -NoFinalPause
Assert-Equal $run.ExitCode 1 'A missing marker with no active SPOOL OFF is a finding'
Assert-True ($run.Output.Contains($why) -and -not $run.Output.Contains($prompt)) 'The interactive run gives the specific reason and skips the build-number prompt'
$run = Run-Cli $cli 'jira-no-spool-cli' $true
$summary = [IO.File]::ReadAllText($run.SummaryPath)
Assert-True ($run.ExitCode -eq 1 -and $summary.Contains($why) -and -not $summary.Contains($message)) 'Automation reports the single placement reason in the TXT'
Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'Lookalikes cannot trigger an insertion'
Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $stamp.Ticks 'No insertion point means no write'

$head = "$assignment`nSPOOL first.txt`nSPOOL OFF`nSPOOL last.txt`r`n"
$off = " `tSpOoL`t  oFf  "
foreach ($case in @(
    @{ Name='direct-eof'; Old="$off`r`n$line"; New="$line`r`n$off" }
    @{ Name='after-exit'; Old="$off`nEXIT`r`n$line`r`n"; New="$line`n$off`nEXIT`r`n" }
    @{ Name='trailing-blanks'; Old="$off`r`n$decoys`nEXIT`n$line`r`n  `n`n"; New="$line`r`n$off`r`n$decoys`nEXIT`n  `n`n" }
)) {
    $utf16 = [Text.Encoding]::BigEndianUnicode
    [IO.File]::WriteAllText($master, $head + $case.Old, $utf16)
    $run = Run-Cli ($cli + '-NonInteractive') ('jira-move-' + $case.Name) $true
    $summary = [IO.File]::ReadAllText($run.SummaryPath)
    Assert-Equal $run.ExitCode 0 'A canonical marker at EOF migrates in automation'
    Assert-True ($summary.Contains('Moved existing JIRA hotfix case BUILD-00123 before the last SPOOL OFF') -and -not $summary.Contains($label)) 'The report distinguishes a move and preserves leading zeros'
    $expected = [byte[]]($utf16.GetPreamble() + $utf16.GetBytes($head + $case.New))
    Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($expected)) 'Migration preserves every surrounding byte and leaves a single marker'
    $hash = (Get-FileHash -LiteralPath $master).Hash
    $stamp = [IO.File]::GetLastWriteTimeUtc($master)
    $again = Run-Interactive $checker @($root,'','Y') ('jira-moved-again-' + $case.Name) -NoFinalPause
    Assert-True ($again.ExitCode -eq 0 -and -not $again.Output.Contains($prompt) -and -not $again.Output.Contains('Local file changes')) 'Correctly placed markers skip both prompt and write on rerun'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'The migrated master keeps its hash on rerun'
    Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $stamp.Ticks 'The migrated master keeps its timestamp on rerun'
}
foreach ($body in @("$off`n-- JIRA HOTFIX CASE is BUILD-X`n$line", "$off`n$line`n-- later comment", "$off`nprompt JIRA HOTFIX CASE is BUILD-00123", $line)) {
    [IO.File]::WriteAllText($master, "$assignment`r`n$body")
    $hash = (Get-FileHash -LiteralPath $master).Hash
    $run = Run-Interactive $checker @($root, '', 'Y') 'jira-keep-recorded' -NoFinalPause
    Assert-True ($run.ExitCode -eq 0 -and -not $run.Output.Contains($prompt) -and -not $run.Output.Contains('Local file changes')) 'Only a sole canonical trailing marker after a real SPOOL OFF qualifies for migration'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'Other recorded forms remain byte-identical'
}

# The newline before the spool command can differ from the one on the command itself.
foreach ($case in @(
    @{ Mode='Auto'; Page=65001; Bom=$false; Body="`r`nEXIT   "; Eol="`r`n" }
    @{ Mode='UTF8'; Page=65001; Bom=$true; Body="`r`nEXIT`r`n  `r`n`r`n"; Eol="`r`n" }
    @{ Mode='Auto'; Page=1252; Bom=$false; Body="`nEXIT`n`n"; Eol="`n" }
    @{ Mode='Windows1252'; Page=1252; Bom=$false; Body="`nEXIT  "; Eol="`n" }
    @{ Mode='Default'; Page=[Text.Encoding]::Default.CodePage; Bom=$false; Body="`r`nEXIT`r`n"; Eol="`r`n" }
    @{ Mode='Unicode'; Page=1200; Bom=$false; Body="`nEXIT`n"; Eol="`n" }
    @{ Mode='BigEndianUnicode'; Page=1201; Bom=$false; Body=''; Eol="`r`n" }
    @{ Mode='Auto'; Page=1200; Bom=$true; Body="`rEXIT`r"; Eol="`r" }
    @{ Mode='Auto'; Page=1201; Bom=$true; Body="`r`nEXIT`n"; Eol="`r`n" }
    @{ Mode='Auto'; Page=12000; Bom=$true; Body="`r`nEXIT`r`n"; Eol="`r`n" }
    @{ Mode='Auto'; Page=12001; Bom=$true; Body="`nEXIT "; Eol="`n" }
)) {
    $encoding = [Text.Encoding]::GetEncoding($case.Page)
    [byte[]]$bom = @()
    if ($case.Bom) { $bom = $encoding.GetPreamble() }
    $head = $assignment + ' -- caf' + [char]233 + "`r`nSPOOL OFF`nSPOOL second.txt`r`n"
    $tail = " `tsPoOl  `t OfF  " + $case.Body
    $original = [byte[]]($bom + $encoding.GetBytes($head + $tail))
    [IO.File]::WriteAllBytes($master, $original)
    $run = Run-Interactive $checker @($root, '', 'Y', ' build-00123 ') ("jira-bytes-" + $case.Page) -NoFinalPause -EncodingMode $case.Mode
    Assert-Equal $run.ExitCode 0 "Protected insertion succeeds in $($case.Mode), code page $($case.Page)"
    Assert-True ($run.Output.Contains($label) -and $run.Output.Contains('Local file changes')) 'Verified insertion is recorded as a local edit'
    $expected = [byte[]]($bom + $encoding.GetBytes($head + $line + $case.Eol + $tail))
    Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($expected)) 'Only the marker and its local line separator are inserted'
}

# Exercise the actual no-argument BAT, including per-hotfix input and the existing ID correction.
$tool = [IO.Directory]::CreateDirectory((Join-Path $work 'jira-launcher')).FullName
Copy-Item -LiteralPath $launcher, $checker -Destination $tool
$batch = Join-Path $tool 'Hotfix-Checker.bat'
$otherId = 'V12-023-2-02-HF-SPH-14'
$otherRoot = New-TestHotfix "jira\$otherId" "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '$otherId';`r`nSPOOL OFF" @{}
$otherMaster = Join-Path $otherRoot "sql\$otherId.sql"
Move-Item -LiteralPath (Join-Path $otherRoot 'sql\master.sql') -Destination $otherMaster
$compiler = 'V12-023-2-02-HF-AMA-01'
[IO.File]::WriteAllText($master, "SPOOL $compiler.TXT`r`nUPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';`r`nSPOOL OFF`r`nEXIT")
$run = Run-Interactive $batch @($root,$otherRoot,'','Y','Y','BUILD-','-7','12.3','BUILD-7x','0007','build-0042','x') 'jira-multi' $true
Assert-Equal $run.ExitCode 0 'Both selected hotfixes accept their own JIRA number'
Assert-Equal ([regex]::Matches($run.Output, 'Use digits alone').Count) 4 'Invalid entries reprompt until valid'
Assert-Equal ([IO.File]::ReadAllText($master)) "SPOOL $id.TXT`r`n$assignment`r`nPROMPT JIRA HOTFIX CASE is BUILD-0007`r`nSPOOL OFF`r`nEXIT" 'The insertion preserves all prior master corrections'
Assert-True ([IO.File]::ReadAllText($otherMaster).EndsWith("PROMPT JIRA HOTFIX CASE is BUILD-0042`r`nSPOOL OFF`r`n")) 'The next hotfix gets its own case'
foreach ($item in @(@{ Id=$id; Code='0007' },@{ Id=$otherId; Code='0042' })) {
    $report = Get-ChildItem -LiteralPath (Join-Path $tool 'reports') -Recurse -File -Filter ("summary_" + $item.Id + '.txt')
    $summary = [IO.File]::ReadAllText($report.FullName)
    Assert-True ($summary.Contains('Inserted JIRA hotfix case BUILD-' + $item.Code + ' before the last SPOOL OFF') -and $run.Output.Contains($summary.TrimEnd())) 'The correct per-hotfix change is saved and displayed'
}
$hash = (Get-FileHash -LiteralPath $master).Hash
$stamp = [IO.File]::GetLastWriteTimeUtc($master)
$again = Run-Interactive $batch @($root,'','Y','x') 'jira-again' $true
Assert-Equal $again.ExitCode 0 'The second launcher run succeeds'
Assert-True ($again.Output.Contains('Check complete. No findings.') -and -not $again.Output.Contains($prompt) -and -not $again.Output.Contains('Local file changes')) 'No second prompt or edit'
Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'The second run preserves the hash'
Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $stamp.Ticks 'The second run preserves the timestamp'

# Deterministically change the source at both points where another editor can intervene.
& {
    [IO.File]::WriteAllText($master, "$assignment`nSPOOL OFF")
    function Read-Host { [IO.File]::AppendAllText($master, "`n-- concurrent edit`nSPOOL OFF"); return '00123' }
    $audit = New-Audit $root $master $sql $false
    $audit.Interactive = $true; $audit.RecoveryDirectory = $tool
    Invoke-Audit $audit
    Assert-Equal ([IO.File]::ReadAllText($master)) "$assignment`nSPOOL OFF`n-- concurrent edit`n$line`nSPOOL OFF" 'A newer spool command becomes the insertion point after the prompt'
    [IO.File]::WriteAllText($master, "$assignment`nSPOOL OFF")
    $writer = (Get-Command Write-ProtectedHotfixFile).ScriptBlock
    function Write-ProtectedHotfixFile($Audit,$Path,$Kind,$Bytes,$Replacement) {
        [IO.File]::AppendAllText($Path, "`n-- JIRA HOTFIX CASE is BUILD-other")
        & $writer $Audit $Path $Kind $Bytes $Replacement
    }
    $audit = New-Audit $root $master $sql $false
    $audit.Interactive = $true; $audit.RecoveryDirectory = $tool
    Invoke-Audit $audit
    Assert-Equal $audit.ExitCode 0 'The exclusive byte comparison triggers a fresh check before retrying'
    Assert-Equal ([IO.File]::ReadAllText($master)) "$assignment`nSPOOL OFF`n-- concurrent edit`nSPOOL OFF`n-- JIRA HOTFIX CASE is BUILD-other" 'The concurrent marker wins without duplication'
    Assert-Equal $audit.MasterChanges.Count 0 'The checker claims no edit for a concurrently supplied marker'
}
& {
    [IO.File]::WriteAllText($master, "$assignment`nSPOOL OFF")
    $before = (Get-FileHash -LiteralPath $master).Hash
    $stamp = [IO.File]::GetLastWriteTimeUtc($master)
    function Read-Host { return '00123' }
    $writer = (Get-Command Write-ScriptBytes).ScriptBlock
    $writes = [Collections.Generic.List[int]]::new()
    function Write-ScriptBytes([IO.FileStream]$Stream, [byte[]]$Bytes) {
        $writes.Add($Bytes.Length)
        if ($writes.Count -eq 1) { $Stream.SetLength(1); throw 'Injected JIRA insertion failure.' }
        & $writer $Stream $Bytes
    }
    $audit = New-Audit $root $master $sql $false
    $audit.Interactive = $true; $audit.RecoveryDirectory = $tool
    Invoke-Audit $audit
    Assert-Equal $audit.ExitCode 2 'A failed insertion takes precedence over a missing marker'
    Assert-Equal $writes.Count 2 'The protected writer restored the original after a partial write'
    Assert-Equal $audit.MasterChanges.Count 0 'A failed insertion has no success note'
    Assert-True ((Get-Summary $audit).Contains('original master was restored and verified')) 'The summary reports verified recovery'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $before 'Recovery restores the original bytes'
    Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $stamp.Ticks 'Recovery restores the timestamp'
}
