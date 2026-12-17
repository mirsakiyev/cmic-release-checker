# Exercise the production BAT launcher and compare the complete operator report.
$id = 'V12-023-2-02-HF-SPH-14'
$compiler = 'V12-023-2-02-HF-SPH-01'
$nl = [Environment]::NewLine
$masterLines = @(
    "SPOOL $compiler.TXT"
    "PROMPT Send output file $compiler.TXT"
    "PROMPT $compiler"
    'PROMPT -- ==  CMiC Software Release v12-023-2                     UIG HOT FIX 22  =='
    'PROMPT -- ==                                                                      =='
    "SELECT '$compiler', '$compiler', '$compiler', '$compiler', '$compiler' FROM dual;"
    "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';"
    'start example_patch_step.sql'
    'PROMPT JIRA HOTFIX CASE is BUILD-12312'
)
$root = New-TestHotfix "layout\$id" ($masterLines -join $nl) @{
    'jspsql\review_step.sql' = 'select 1 from dual;'
    'sql\review_alias.syn' = '-- ordinary file'
    'v12hotfixinstall\v12hotfixinstall.pl' = ('my $hotfix = "' + $id + '";' + $nl + 'my $standardHotfixHasToBeInstalled = "v12-023-2-hf-02";')
    'sql\0612345_2.sql' = '-- shipped version'
}
$master = Join-Path $root "sql\$id.sql"
Move-Item -LiteralPath (Join-Path $root 'sql\master.sql') -Destination $master
$cliArgs = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
$run = Run-Cli $cliArgs 'layout' $true
Assert-Equal $run.ExitCode 1 'Routine observations retain exit 1'
$expected = @(
    'HOTFIX CHECKER', $id, "Master  sql\$id.sql", ''
    'Check complete. 3 items for optional review.', ''
    'Files with no matching call in the master (2)', '  jspsql\review_step.sql', '  sql\review_alias.syn', ''
    'Master calls with no matching file (1)', '  example_patch_step.sql (master script line 8)', ''
    'Local file changes', '  Master SQL: updated 8 hotfix ID references'
    '  Release banner: SPH UIG HOT FIX 14', '  Release banner: Based on/Requires V12-023-2-HF-02',
    "  SYS_CUSTOM_HOTFIX_CODE: set to $id", ''
    'Saved report', ('  ' + $run.SummaryPath)
) -join $nl
Assert-Equal (Get-Content -Raw -LiteralPath $run.SummaryPath).TrimEnd() $expected 'TXT uses the exact wording, spacing and section order'
Assert-True ((Get-Content -Raw -LiteralPath $run.Log).Contains($expected)) 'Redirected console contains the same complete mixed report'
$again = Run-Cli $cliArgs 'layout-rerun' $true
$summary = Get-Content -Raw -LiteralPath $again.SummaryPath
Assert-True ($summary.Contains('Check complete. 3 items for optional review.') -and -not $summary.Contains('Local file changes')) 'Rerun preserves observations and omits past corrections'

# Reuse the master with its original call at line 8 and repeat that target at line 11.
Add-Content -LiteralPath $master -Encoding UTF8 -Value @('START bpbanks.vwt;', 'STA "example_patch_step.sql" tenant1;')
$detail = Run-Cli ($cliArgs + '-DetailedReport') 'layout-repeat-missing' $true
Assert-Equal $detail.ExitCode 1 'Repeated missing targets retain the findings exit code'
$summary = Get-Content -Raw -LiteralPath $detail.SummaryPath
$rows = @('Master calls with no matching file (2)', '  example_patch_step.sql (master script line 8)',
    '  example_patch_step.sql (master script line 11)', '', '') -join $nl
Assert-True ($summary.Contains($rows) -and -not $summary.Contains('bpbanks.vwt')) 'The TXT lists the repeated required call in master line order and omits the allowed VWT absence'
Assert-True ((Get-Content -Raw -LiteralPath $detail.Log).Contains($summary.TrimEnd())) 'The console prints the same rows as the TXT'
$references = Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $detail.Folder -Filter '*_references.csv').FullName
Assert-Equal ($references | Where-Object { $_.LineNumber -eq '11' }).SourceText 'STA "example_patch_step.sql" tenant1;' 'The reference CSV retains the original call with its arguments'

Set-Content -LiteralPath $master -Encoding UTF8 -Value @(
    "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '$id';"
    '@create_z_audit_columns_trap_delete.pb'
    '@@&dynamic'
)
$run = Run-Cli $cliArgs 'layout-priority' $true
$summary = Get-Content -Raw -LiteralPath $run.SummaryPath
Assert-Equal $run.ExitCode 2 'An incomplete check takes precedence'
$sections = @('Check incomplete. 3 items for optional review.', 'PROHIBITED HOTFIX SCRIPT CALL', 'Incomplete checks', 'Files with no matching call in the master (2)', 'Master calls with no matching file (1)', 'Saved report')
$last = -1
foreach ($section in $sections) {
    $position = $summary.IndexOf($section, [StringComparison]::Ordinal)
    Assert-True ($position -gt $last) "Mixed diagnostics show $section in order"
    $last = $position
}
Assert-True ((Get-Content -Raw -LiteralPath $run.Log).Contains($summary.TrimEnd())) 'Console retains the warnings and evidence above the observations'
Assert-True (-not $summary.Contains('0612345') -and $summary -notmatch '(?i)exclud') 'Excluded version scripts produce no summary line'

$audit = New-Audit $root $master (Split-Path -Parent $master) $false
Invoke-Audit $audit
$colors = @{}
$lines = (Get-Summary $audit -Colors $colors) -split '\r?\n'
Assert-Equal $colors[1] 'Cyan' 'The hotfix ID uses cyan'
foreach ($heading in $sections[0..4]) {
    $expectedColor = if ($heading -like 'Files with*' -or $heading -like 'Master calls*') { 'Blue' } else { 'Red' }
    Assert-Equal $colors[[Array]::IndexOf($lines, $heading)] $expectedColor "$heading uses its operator color"
}
foreach ($item in @("Master  sql\$id.sql", '  sql\review_alias.syn', '  create_z_audit_columns_trap_delete.pb (master script line 2)', '  Detected call: @create_z_audit_columns_trap_delete.pb')) {
    $index = [Array]::IndexOf($lines, $item)
    Assert-True ($index -ge 0 -and -not $colors.ContainsKey($index)) 'Paths and SQL use the default foreground'
}

# Exercise every kind of successful change with real files and inspect the renderer's
# per-line colors. Redirected console text alone cannot verify a rename's foreground.
$root = New-TestHotfix "layout-colors\$id" ("SPOOL $compiler.TXT", "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';", 'SPOOL OFF' -join $nl) @{
    "sql\$compiler.last.perl" = '# fixture hook'
    "sql\$compiler.undeploy" = '# fixture hook'
    'v12hotfixinstall\v12hotfixinstall.pl' = 'my $hotfix = "OLD";'
    'documentation\old.docx' = 'fixture document'
}
$master = Join-Path $root "sql\$id.sql"
Move-Item -LiteralPath (Join-Path $root 'sql\master.sql') -Destination $master
$audit = New-Audit $root $master (Split-Path -Parent $master) $false
$audit.Interactive = $true
$audit.RecoveryDirectory = Join-Path $work 'layout-colors-recovery'
& {
    function Read-Host { '12312' }
    Invoke-Audit $audit
}
Assert-Equal $audit.ExitCode 0 'The color fixture completes its local corrections'
$colors = @{}
$reportPath = Join-Path $work 'summary-colors.txt'
$lines = (Get-Summary $audit -ReportPath $reportPath -Colors $colors) -split '\r?\n'
$expectedChanges = @(
    'Local file changes'
    '  Master SQL: updated 1 hotfix ID reference'
    "  SYS_CUSTOM_HOTFIX_CODE: set to $id"
    '  Inserted JIRA hotfix case BUILD-12312 before the last SPOOL OFF'
    ('  Installer updated: v12hotfixinstall\v12hotfixinstall.pl now uses hotfix "' + $id + '".')
    "  Script renamed: sql\$compiler.last.perl -> sql\$id.last.perl"
    "  Script renamed: sql\$compiler.undeploy -> sql\$id.undeploy"
    "  Documentation renamed: documentation\old.docx -> documentation\$id.docx"
)
$index = [Array]::IndexOf($lines, 'Local file changes')
Assert-True ($index -ge 0) 'The fixture produced a Local file changes section'
foreach ($change in $expectedChanges) {
    Assert-Equal $lines[$index] $change 'The complete change occupies a single console row'
    Assert-Equal $colors[$index] 'Green' "The entire row is green: $change"
    $index++
}
foreach ($next in @('', 'Saved report', ('  ' + $reportPath))) {
    Assert-Equal $lines[$index] $next 'The separator and saved report follow the last change'
    Assert-True (-not $colors.ContainsKey($index)) 'The next row uses the default foreground'
    $index++
}
