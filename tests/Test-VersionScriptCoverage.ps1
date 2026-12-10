# Run by Test-Checker.ps1 with its temporary hotfixes and BAT launcher.
Write-Host 'Checking version script exclusions from direct master coverage.'
$id = 'V12-023-2-02-HF-TEST-14'
$modules = @('BI', 'CAM', 'CB', 'CF', 'ECMDEV', 'FCST', 'FIN', 'GCS1', 'GG', 'HCM', 'INFRA', 'JBJCPC', 'NTGRTN', 'PC', 'TOOL', 'WKF')
$numericPrefixes = @('06', '11', '13', '14', '15', '16', '17', '18', '19', '20', '21', '22', '23', '24', '25')
$versionNames = @(
    foreach ($module in $modules) {
        foreach ($ending in @('9.sql', '10C.SQL', '22s.sql')) { "da_$module-7_$ending" }
        'UIG_{0}_13155.upd' -f $module
        'UIG_{0}_13155_1.upd' -f $module
    }
    'uig_tool_42_12.UPD'
    foreach ($prefix in $numericPrefixes) {
        foreach ($ending in @('2.sql', '11c.sql', '21S.SQL')) { $prefix + '12345_' + $ending }
        "dAr_${prefix}0_7S.SQL"
        "oWkF_${prefix}12345678901_123c.sql"
    }
)
$ordinaryNames = @('1286594_4.sql', '2686594_4.sql', 'DA_OTHER-123_1.sql', '2486594.sql',
    '06_2.sql', 'DA_GG41_9.sql', '24-86568_1.sql', 'DA_CAM-1_.sql', 'DA_BI-7_1cs.sql',
    'prefix2486594_4.sql', '2486594_4.sql.bak', 'DAR_121111_1.sql', 'DAR_26_1.sql',
    'OWKF_24_1.sql', 'DAR_2111_.sql', 'OWKF_24911_1cs.sql', 'DAR_21111_1.sql.bak', 'XOWKF_24911_1.sql')
$files = @{}
foreach ($name in ($versionNames + $ordinaryNames)) { $files["package\revisions\$name"] = 'select 1 from dual;' }
$root = New-TestHotfix "version-names\$id" '-- no calls' $files
$master = Set-TestMasterName $root
$audit = New-Audit $root $master (Split-Path -Parent $master) $false
Invoke-Audit $audit
Assert-Equal $audit.Counts['Total files discovered'] ($files.Count + 1) 'Every version script stays in the recursive inventory'
Assert-Equal $audit.Counts['Files excluded from coverage by name'] $versionNames.Count 'All approved prefixes and revision endings count as filename exclusions'
$uncalled = @($audit.Rows | Where-Object { $_.DirectReferenceStatus -eq 'NoDirectReferenceFound' } | ForEach-Object { $_.RelativeFilePath })
foreach ($name in $versionNames) {
    Assert-True ($uncalled -notcontains "package\revisions\$name") "$name is exempt from direct-call coverage"
}
foreach ($name in $ordinaryNames) {
    Assert-True ($uncalled -contains "package\revisions\$name") "$name still needs a direct master call"
}

$ordinary = 'jspsql\review_step.sql'
$root = New-TestHotfix "version-mixed\$id" '-- no calls' @{
    'sql\2486568_1.sql' = '-- version'; 'sql\2486594_4.sql' = '-- version'; 'jspsql\2511111_1.sql' = '-- version'
    'sql\DA_BI-888_1.sql' = '-- version'; 'jspsql\DA_GG-41_9.sql' = '-- version'
    'modules\bi\DA_CAM-10098_1c.sql' = '-- version'; 'modules\DA_TOOL-7006_1s.sql' = '-- version'
    'DAR_211111_1.sql' = '-- version'; 'sql\DAR_211121_1.sql' = '-- version'
    'other\revisions\DAR_2114411_1.sql' = '-- version'; 'jspsql\OWKF_2491911_1.sql' = '-- version'
    $ordinary = '-- ordinary script'
}
$master = Set-TestMasterName $root
$cliArgs = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
$section = 'Files with no matching call in the master (1)'
$newline = [Environment]::NewLine
$mixed = Run-Cli $cliArgs 'version-mixed' $true
Assert-Equal $mixed.ExitCode 1 'The ordinary uncalled file causes exit 1'
$summary = Get-Content -Raw -LiteralPath $mixed.SummaryPath
Assert-True ($summary.Contains('Check complete. 1 item for optional review.')) 'Default TXT counts one uncalled file'
Assert-True ($summary.Contains("$section$newline  $ordinary$newline$newline")) 'Default TXT lists exactly the ordinary file in the uncalled section'
Assert-True ((Get-Content -Raw -LiteralPath $mixed.Log).Contains($summary.TrimEnd())) 'Default console prints the same mixed-fixture summary'

$detail = Run-Cli ($cliArgs + '-DetailedReport') 'version-detail' $true
Assert-Equal $detail.ExitCode 1 'Detailed mode counts the same finding'
$detailedText = Get-Content -Raw -LiteralPath $detail.SummaryPath
Assert-True ($detailedText.Contains('Files not directly referenced: 1') -and $detailedText.Contains('Total files discovered: 13')) 'Detailed TXT reports one uncalled file and includes all files in its inventory total'
$coverageCsv = Get-ChildItem -LiteralPath $detail.Folder -Filter '*_files.csv'
$rows = @(Import-Csv -LiteralPath $coverageCsv.FullName)
Assert-Equal $rows.Count 1 'Detailed CSV contains only one coverage row'
Assert-Equal $rows[0].RelativeFilePath $ordinary 'Detailed CSV identifies the ordinary file'

Remove-Item -LiteralPath (Join-Path $root $ordinary)
$clean = Run-Cli $cliArgs 'version-only' $true
Assert-Equal $clean.ExitCode 0 'Uncalled version scripts alone pass the checker'
$summary = Get-Content -Raw -LiteralPath $clean.SummaryPath
Assert-True ($summary.Contains('Check complete. No findings.') -and -not $summary.Contains('Files with no matching call in the master')) 'Version-only summary has an empty uncalled section'
Assert-True ((Get-Content -Raw -LiteralPath $clean.Log).Contains($summary.TrimEnd())) 'Console prints the same version-only summary'

$root = New-TestHotfix "version-other-checks\$id" ('@0612345_2.sql' + $newline + '@DA_BI-888_1.sql') @{
    'sql\0612345_2.sql' = '@@create_z_audit_columns_trap_delete.pb;'
    'sql\DA_GG-41_9.sql' = '-- replaced with a zero-byte file'
}
$master = Set-TestMasterName $root
[IO.File]::WriteAllBytes((Join-Path $root 'sql\DA_GG-41_9.sql'), [byte[]]@())
$audit = New-Audit $root $master (Split-Path -Parent $master) $false
Invoke-Audit $audit
Assert-Equal $audit.ExitCode 1 'Independent checks still produce findings for version scripts'
Assert-Equal $audit.Counts['Files not directly referenced'] 0 'These independent findings do not affect uncalled counts'
Assert-Equal $audit.Counts['Calls with files present'] 1 'The master call resolves the supplied version script'
Assert-Equal $audit.Counts['Required calls missing files'] 1 'An explicitly called absent version script is required'
Assert-Equal $audit.ZeroByteFiles[0].RelativePath 'sql\DA_GG-41_9.sql' 'The zero-byte check includes uncalled version scripts'
Assert-Equal $audit.ProhibitedCalls.Count 0 'A call inside a version script is outside the master-only prohibition'
