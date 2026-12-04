# Run by Test-Checker.ps1 with its scratch directory and real BAT launcher.
Write-Host 'Checking prohibited SQL*Plus calls in the default console and TXT reports.'
$id = 'V12-023-2-02-HF-SPH-14'
$name = 'create_z_audit_columns_trap_delete.pb'
$title = 'PROHIBITED HOTFIX SCRIPT CALL'

function Test-CallReport([string]$Root, [string]$Master, [string]$Label, [int]$Code, [string[]]$Options = @()) {
    $run = Run-Cli (@('-HotfixPath', $Root, '-MasterPath', $Master, '-NonInteractive') + $Options) $Label $true
    Assert-Equal $run.ExitCode $Code "$Label returns the expected process exit code"
    $summary = Get-Content -Raw -LiteralPath $run.SummaryPath
    Assert-True ((Get-Content -Raw -LiteralPath $run.Log).Contains($summary.TrimEnd())) "$Label displays the saved summary in CMD"
    return $summary
}

$root = New-TestHotfix ("ban-direct\" + $id) "-- compiler header`nPROMPT apply patch`nstart $name;" @{ ("sql\" + $name) = '-- packaged copy' }
$master = Set-TestMasterName $root
$masterHash = (Get-FileHash -LiteralPath $master).Hash
$summary = Test-CallReport $root $master 'ban-direct' 1
foreach ($line in @($title, "$id", "Source: sql\$id.sql (line 3)", "Detected call: start $name;", 'Remove the detected call before deployment.')) {
    Assert-True ($summary.Contains($line)) "Direct warning includes $line"
}
Assert-Equal (Get-FileHash -LiteralPath $master).Hash $masterHash 'The original direct call stays in the master'
$directJob = [pscustomobject]@{ HotfixPath = $root; MasterPath = $master }

$nestedCall = '@@"../Payload Files/CREATE_z_AUDIT_columns_TRAP_delete.PB" tenant1;'
$helperId = 'V12-023-2-02-HF-AMA-21'
$root = New-TestHotfix ("ban-nested\" + $helperId) "-- compiler header`nSTART `"drivers/prepare hotfix.sql`";" @{
    'sql\drivers\prepare hotfix.sql' = "-- child header`nPROMPT check inputs`n$nestedCall`n@@../$helperId.sql"
    ("sql\Payload Files\" + $name) = '-- packaged copy'
}
$master = Set-TestMasterName $root
$child = Join-Path $root 'sql\drivers\prepare hotfix.sql'
$childHash = (Get-FileHash -LiteralPath $child).Hash
$summary = Test-CallReport $root $master 'ban-nested' 0
Assert-True ($summary.Contains('Check complete. No findings.') -and -not $summary.Contains($title)) 'Only the master is checked for a prohibited call'
$summary = Test-CallReport $root $master 'ban-include-nested' 0 @('-IncludeNested')
Assert-True (-not $summary.Contains($title)) 'Opting into nested analysis does not expand the prohibition'
foreach ($case in @(@{ Label = 'ban-detail'; Flags = @('-DetailedReport'); Cycles = 0 }, @{ Label = 'ban-detail-nested'; Flags = @('-DetailedReport','-IncludeNested'); Cycles = 1 })) {
    $detail = Test-CallReport $root $master $case.Label $case.Cycles $case.Flags
    Assert-True (-not $detail.Contains($title) -and $detail.Contains('Prohibited script calls detected: 0')) 'Detailed reports also restrict the finding to direct calls'
    Assert-True ($detail.Contains("Cycles: $($case.Cycles)")) 'Only IncludeNested follows the cycle back to the master'
}
Assert-Equal (Get-FileHash -LiteralPath $child).Hash $childHash 'Nested calls stay intact'

$inputFile = Join-Path $work 'prohibited-multiple-masters.csv'
@($directJob, [pscustomobject]@{ HotfixPath = $root; MasterPath = $master }) |
    Export-Csv -LiteralPath $inputFile -NoTypeInformation -Encoding UTF8
$multi = Run-Cli @('-InputCsv', $inputFile, '-NonInteractive', '-IncludeNested') 'ban-multi' $true
Assert-Equal $multi.ExitCode 1 'The multi-hotfix run returns the highest per-master exit code'
Assert-Equal $multi.SummaryPaths.Count 2 'Each selected master gets a report'
$console = Get-Content -Raw -LiteralPath $multi.Log
foreach ($report in $multi.SummaryPaths) {
    $summary = Get-Content -Raw -LiteralPath $report
    Assert-True ($console.Contains($summary.TrimEnd())) 'The combined console contains the corresponding per-hotfix summary'
    if ((Split-Path -Leaf $report) -eq "summary_$id.txt") {
        Assert-True ($summary.Contains($title) -and $summary.Contains("Source: sql\$id.sql (line 3)")) 'The finding identifies the master making the direct call'
    } else {
        Assert-Equal (Split-Path -Leaf $report) "summary_$helperId.txt" 'The other report belongs to the helper-only hotfix'
        Assert-True ($summary.Contains('Check complete. No findings.') -and -not $summary.Contains($title)) 'A finding never carries over to another selected master'
    }
}

# The nested SET SUFFIX causes the general analyzer to rebuild its graph.
$quotedCall = '@@"Payload Files/CREATE_z_AUDIT_columns_TRAP_delete.PB" tenant1;'
$root = New-TestHotfix ("ban-quoted\" + $id) ("@driver.sql`n" + $quotedCall) @{
    'sql\driver.sql' = 'SET SUFFIX pb'
    ("sql\Payload Files\" + $name) = '-- packaged copy'
}
$master = Set-TestMasterName $root
$summary = Test-CallReport $root $master 'ban-quoted' 2 @('-IncludeNested')
Assert-Equal ([regex]::Matches($summary, '(?m)^  Detected call:').Count) 1 'Rechecking parser settings never duplicates a direct finding'
Assert-True ($summary.Contains("Source: sql\$id.sql (line 2)") -and $summary.Contains('Detected call: ' + $quotedCall)) 'Direct @@ preserves the mixed-case quoted path, argument, and semicolon'

$root = New-TestHotfix ("ban-missing\" + $id) "sta $name`nSTAR $name tenant;`n@$name;" @{}
$master = Set-TestMasterName $root
$summary = Test-CallReport $root $master 'ban-missing' 1
Assert-Equal ([regex]::Matches($summary, '(?m)^  Detected call:').Count) 3 'STA, STAR and @ flag each call to an absent target'
Assert-True ($summary.Contains('Master calls with no matching file (3)')) 'Missing-file diagnostics still apply'
$savedAllowance = $script:AllowedMissingCallNames.ContainsKey($name)
try {
    $script:AllowedMissingCallNames[$name] = $true
    $audit = New-Audit $root $master (Split-Path -Parent $master) $false
    Invoke-Audit $audit
    Assert-Equal $audit.Counts['Allowed missing calls ignored'] 3 'The exception applies to file presence'
    Assert-Equal $audit.ProhibitedCalls.Count 3 'An allowed absence cannot suppress a prohibited call'
    Assert-Equal $audit.ExitCode 1 'Allowed absences alone still fail when the calls are prohibited'
} finally { if (-not $savedAllowance) { $script:AllowedMissingCallNames.Remove($name) } }

$mentions = @'
-- START create_z_audit_columns_trap_delete.pb;
/* @@create_z_audit_columns_trap_delete.pb */
REM @create_z_audit_columns_trap_delete.pb
PROMPT START create_z_audit_columns_trap_delete.pb;
SELECT 'text
START create_z_audit_columns_trap_delete.pb;
more text' FROM dual;
SELECT q'[example:
@@create_z_audit_columns_trap_delete.pb]' FROM dual;
@create_z_audit_columns_trap_delete.pb.bak;
'@
$root = New-TestHotfix ("ban-negative\" + $id) $mentions @{
    ("sql\" + $name.ToUpperInvariant()) = '-- an uncalled copy is allowed'
    ("sql\" + $name + '.bak') = '-- similar filename'
    'sql\unreachable.txt' = "START $name;"
}
$master = Set-TestMasterName $root
$summary = Test-CallReport $root $master 'ban-negative' 0
Assert-True (-not $summary.Contains($title)) 'Mentions, an uncalled copy, an unreachable script and a similar filename give no warning'
Assert-True (-not $summary.Contains('Files with no matching call in the master')) 'Coverage never asks for a direct call to the prohibited file'
Set-Content -LiteralPath (Join-Path $root 'sql\unreachable.sql') -Value "START $name;"
$summary = Test-CallReport $root $master 'ban-unreachable' 1
Assert-True (-not $summary.Contains($title) -and $summary.Contains('Files with no matching call in the master (1)') -and $summary.Contains('sql\unreachable.sql')) 'An unreachable SQL script has a coverage finding only'

$root = New-TestHotfix ("ban-incomplete\" + $id) '@driver.sql' @{
    'sql\driver.sql' = '@@second.sql'
    'sql\second.sql' = "PROMPT checking`n@$name;`n@@&dynamic.sql`n@@locked.sql"
    'sql\locked.sql' = 'select 1 from dual;'
}
$master = Set-TestMasterName $root
$lock = [IO.File]::Open((Join-Path $root 'sql\locked.sql'), 'Open', 'Read', 'None')
try {
    $summary = Test-CallReport $root $master 'ban-incomplete' 2 @('-IncludeNested')
    Assert-True (-not $summary.Contains($title)) 'A grandchild cannot produce a direct finding even when general nested analysis is incomplete'
    Assert-True ($summary.Contains('Incomplete checks') -and $summary.Contains('sql\second.sql:3') -and $summary.Contains('sql\locked.sql')) 'Dynamic and unreadable nested targets explain the incomplete check'
} finally { $lock.Dispose() }

$root = New-TestHotfix ("ban-dynamic\" + $id) '@@driver.sql' @{ 'sql\driver.sql' = '@@&chosen_script' }
$master = Set-TestMasterName $root
$summary = Test-CallReport $root $master 'ban-dynamic' 2 @('-IncludeNested')
Assert-True (-not $summary.Contains($title) -and $summary.Contains('Incomplete checks') -and $summary.Contains('sql\driver.sql:1')) 'A dynamic nested call alone is incomplete and does not claim a prohibited call'

$deepFiles = @{}
for ($i = 1; $i -le 128; $i++) {
    $deepFiles["sql\step$i.sql"] = if ($i -eq 128) { "START $name;" } else { '@@step' + ($i + 1) + '.sql' }
}
$root = New-TestHotfix ("ban-depth\" + $id) '@@step1.sql' $deepFiles
$master = Set-TestMasterName $root
$summary = Test-CallReport $root $master 'ban-depth' 2 @('-IncludeNested')
Assert-True (-not $summary.Contains($title) -and $summary.Contains('sql\step128.sql - Nested depth limit (128) reached')) 'Optional nested traversal still reports its depth limit'
