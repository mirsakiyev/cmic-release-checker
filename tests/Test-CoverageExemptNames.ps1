# Run by Test-Checker.ps1 using its fixture and launcher helpers.
Write-Host 'Checking exact filenames and DAR/OWKF version scripts in direct coverage.'
$id = 'V12-023-2-02-HF-SPH-14'
$nl = [Environment]::NewLine
[string[]]$names = @($script:CoverageExemptBaseNames | ForEach-Object { $_.ToLowerInvariant() })
[Array]::Sort($names, [StringComparer]::Ordinal)
Assert-Equal $names.Length 430 'The base set has 430 distinct leaf names'
# Fingerprint of the supplied list, lowercase ASCII, ordinal sort, LF between names.
# This catches a same-count substitution without maintaining a second filename list.
$sha = [Security.Cryptography.SHA256]::Create()
try { $hash = $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes(($names -join [char]10))) }
finally { $sha.Dispose() }
Assert-Equal ([BitConverter]::ToString($hash).Replace('-', '').ToLowerInvariant()) '268a72b3693e1e321ab3aacbc20ed3a0da117da164290a8a20f288525c693cb6' 'The maintained set matches the supplied list'

$forms = @{}
foreach ($name in $names) {
    $forms["sql\plain\$name"] = '-- plain'
    $forms["other\dAr_$($name.ToUpperInvariant())"] = '-- DAR'
    $forms["uig\sql\OwKf_$name"] = '-- OWKF'
}
Assert-Equal $forms.Count 1290 'Every approved filename has three distinct forms'
$nearMisses = @('OWKF_JSR_NEW.vw', 'DAR_ai_custom.tab', 'DAR_OWKF_ai.syn', 'OWKF_OWF_MONITOR.pb',
    'OWKF_ECMDEV.sql', 'DAR_CF-38207_1x.sql', 'DAR_CF-38207_1sc.sql', 'DAR_1CF-38_1.sql',
    'DAR_DA_BI-888_1.sql', 'DAR_OWKF_0612345_2.sql', 'DARai.syn', 'OWKF_ai#.vw.bak')
$otherFiles = @{ 'modules\dar_A1-7_22S.SQL' = '-- version' }
foreach ($name in $nearMisses) { $otherFiles["modules\$name"] = '-- ordinary file' }
$root = New-TestHotfix "coverage-table\$id" '-- no calls' ($forms + $otherFiles)
$master = Set-TestMasterName $root
$audit = New-Audit $root $master (Split-Path -Parent $master) $false
Invoke-Audit $audit
foreach ($path in $forms.Keys) {
    $entry = $audit.ByPath[(Join-Path $root $path)]
    Assert-True ($entry.RelativePath -ceq $path -and $entry.ExcludedFromCoverageByName) "Inventory preserves and exempts $path"
}
Assert-True $audit.ByPath[(Join-Path $root 'modules\dar_A1-7_22S.SQL')].ExcludedFromCoverageByName 'A mixed-case version module may contain digits and an S revision'
Assert-Equal $audit.Rows.Count $nearMisses.Count 'Only near misses require a direct call'
foreach ($name in $nearMisses) {
    Assert-Equal (Row $audit "modules\$name").DirectReferenceStatus 'NoDirectReferenceFound' "$name remains eligible"
}

$ordinary = 'sql\review_me.sql'
$root = New-TestHotfix "coverage-mixed\$id" '-- no calls' @{
    'jspsql\dbdefine_verify_HF2.sql' = '-- verify'
    'sql\DAR_ai.syn' = '-- synonym'
    'sql\owkf_py#.VW' = '-- view'
    'uig\sql\OWKF_JSR_JC.vw' = '-- view'
    'sql\OWKF_ECMDEV-15974_1c.sql' = '-- version'
    'uig\sql\DAR_CF-38207_1.sql' = '-- version'
    $ordinary = '-- ordinary file'
}
$master = Set-TestMasterName $root
$cliArgs = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
$mixed = Run-Cli $cliArgs 'coverage-mixed' $true
Assert-Equal $mixed.ExitCode 1 'One ordinary file produces exit 1'
$expected = @('HOTFIX CHECKER', $id, "Master  sql\$id.sql", '', 'Check complete. 1 item for optional review.', '',
    'Files with no matching call in the master (1)', "  $ordinary", '', 'Saved report', ('  ' + $mixed.SummaryPath)) -join $nl
Assert-Equal (Get-Content -LiteralPath $mixed.SummaryPath -Raw).TrimEnd() $expected 'Only review_me.sql appears in the standard summary'
Assert-True ((Get-Content -LiteralPath $mixed.Log -Raw).Contains($expected)) 'The normal console displays the same report'
$detail = Run-Cli ($cliArgs + '-DetailedReport') 'coverage-mixed-detail' $true
Assert-Equal $detail.ExitCode 1 'Detailed mode reports the same observation'
$summary = Get-Content -LiteralPath $detail.SummaryPath -Raw
Assert-True ($summary.Contains('Total files discovered: 8') -and $summary.Contains('Files not directly referenced: 1')) 'Detailed counts retain the complete inventory'
Assert-True ($summary.Contains("Files with no matching call in the master (1)$nl  $ordinary$nl$nl") -and -not $summary.Contains('excluded from coverage by name')) 'Detailed uncalled results list only the ordinary file'
$csv = Get-ChildItem -LiteralPath $detail.Folder -File -Filter '*_files.csv'
$rows = @(Import-Csv -LiteralPath $csv.FullName)
Assert-Equal $rows.Count 1 'The detailed coverage CSV has one row'
Assert-Equal $rows[0].RelativeFilePath $ordinary 'The CSV identifies the ordinary file'
Remove-Item -LiteralPath (Join-Path $root $ordinary)
$clean = Run-Cli $cliArgs 'coverage-only' $true
Assert-Equal $clean.ExitCode 0 'The six exempt uncalled files pass'
$expected = @('HOTFIX CHECKER', $id, "Master  sql\$id.sql", '', 'Check complete. No findings.', '',
    'Saved report', ('  ' + $clean.SummaryPath)) -join $nl
Assert-Equal (Get-Content -LiteralPath $clean.SummaryPath -Raw).TrimEnd() $expected 'Clean TXT omits coverage and exclusion sections'
Assert-True ((Get-Content -LiteralPath $clean.Log -Raw).Contains($expected)) 'Console also reports no findings'

$root = New-TestHotfix "coverage-resolution\$id" (@('@DAR_ai.syn', '@OWKF_JSR_JC.vw', '@OWKF_OWF_MONITOR.pb') -join $nl) @{
    'sql\ai.syn' = '-- plain copy'; 'sql\OWKF_ai.syn' = '-- other prefix'
    'sql\OWKF_JSR_JC.vw' = '@@create_z_audit_columns_trap_delete.pb;'
    'sql\create_z_audit_columns_trap_delete.pb' = '-- target'
    'sql\DAR_pc.vwt' = '-- replaced with empty file'
}
$master = Set-TestMasterName $root
[IO.File]::WriteAllBytes((Join-Path $root 'sql\DAR_pc.vwt'), [byte[]]@())
$run = Run-Cli @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive') 'coverage-resolution' $true
$summary = Get-Content -LiteralPath $run.SummaryPath -Raw
Assert-Equal $run.ExitCode 1 'Independent findings retain exit 1'
Assert-True ($summary.Contains("Master calls with no matching file (1)$nl  DAR_ai.syn (master script line 1)") -and -not $summary.Contains('OWKF_OWF_MONITOR.pb')) 'DAR_ai.syn cannot resolve to either other copy and the allowed absence is still ignored'
Assert-True ($summary.Contains("Zero-byte files (1)$nl  sql\DAR_pc.vwt")) 'A prefixed zero-byte file is identified by its actual name'
Assert-True (-not $summary.Contains('PROHIBITED HOTFIX SCRIPT CALL')) 'The call inside the prefixed helper is outside the master-only prohibition'
Assert-True ((Get-Content -LiteralPath $run.Log -Raw).Contains($summary.TrimEnd())) 'The console retains all independent findings'
$nested = New-Audit $root $master (Split-Path -Parent $master) $true
Invoke-Audit $nested
Assert-Equal @($nested.References | Where-Object { -not $_.Direct -and $_.Status -eq 'Resolved' -and $_.Target -eq 'create_z_audit_columns_trap_delete.pb' }).Count 1 'Optional nested analysis resolves the call inside the exempt file normally'
Assert-Equal $nested.ProhibitedCalls.Count 0 'Resolving the helper call leaves the prohibited-call count at zero'
