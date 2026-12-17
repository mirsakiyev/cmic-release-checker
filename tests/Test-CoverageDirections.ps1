# Run by Test-Checker.ps1 with disposable hotfixes and the production BAT launcher.
Write-Host 'Checking which coverage direction each filename and directory exemption affects.'
$id = 'V12-024-2-HF-TEST-03'
$nl = [Environment]::NewLine
$files = @{
    'modules\deep\sCiDx.SQL' = '-- exempt index'
    'ArCoN.SQL' = '-- root'; 'sql\aRidx.sQl' = '-- index'
    'load\PyEmpImp.CTL' = 'control'; 'other\SdData_Hcm_Lovs.SQL' = '-- data'
    'root.ctl' = 'control'; 'load\deep\other_pyempimp.CtL' = 'control'
    'other\JCCON.SQL' = '-- constraint'; 'sql\apidx.sql' = '-- index'; 'jcidx.sql' = '-- index'
    'other\cmic_dummy_row_tn.TAB' = '-- table'; 'nested\tables\CMIC_CLIENT_LICENSE_POOL_TN.tab' = '-- table'
    'UIG_CAM_13155.upd' = '-- version'; 'modules\cam\uig_cam_13155_1.UPD' = '-- version'
    'modules\UIG_FIN_24537.upd' = '-- version'; 'uig\Uig_Fin_00042_12.UpD' = '-- version'
    'MeDia\JaVa\root.dat' = 'data'; 'MeDia\JaVa\sub\helper.sql' = "@@absent/view.vwt`n@@absent/uig_grants_to_jss.sql"
    'UiG\jAvA\root.dat' = 'data'; 'UiG\jAvA\deep\tree\resource.xml' = 'data'
    'sql\supplied\found.vwt' = '-- view'; 'sql\supplied\uig_grants_to_jss.sql' = '-- grants'
}
foreach ($module in @('cf', 'CMIC_bi', 'cmic_WF', 'jsd', 'JSR', 'UiG')) {
    foreach ($build in 1..9) { $files[('release\patch-{0:00}_{1}.SQL' -f $build, $module)] = '-- release' }
}
$calls = @('START "missing folder/absent.VwT" arg', '@@absent\UiG_GrAnTs_To_JsS',
    'START "missing folder/IMG_DEBUG_CONFIGURATION.TRG"', '@absent/UE_MAINTAIN.PB', '@@absent\Ue_Maintain.Ps',
    '@../MEDIA/JAVA/sub/HELPER.sql', '@@SUPPLIED/FOUND.VWT', '@@supplied/UIG_GRANTS_TO_JSS.SQL')
$root = New-TestHotfix "directions-clean\$id" ($calls -join $nl) $files
$master = Set-TestMasterName $root
$clean = Run-Cli @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive') 'directions-clean' $true
Assert-Equal $clean.ExitCode 0 'Only allowed absences and uncalled exemptions give a clean exit'
$expected = @('HOTFIX CHECKER', $id, "Master  sql\$id.sql", '', 'Check complete. No findings.', '',
    'Saved report', ('  ' + $clean.SummaryPath)) -join $nl
Assert-Equal (Get-Content -Raw -LiteralPath $clean.SummaryPath).TrimEnd() $expected 'Exemptions are silent in the normal report'
Assert-True ((Get-Content -Raw -LiteralPath $clean.Log).Contains($expected)) 'Console prints the clean report'

$ordinary = @('MeDia\javascript\check.sql', 'other\media\java\check.sql', 'UiG\java2\data.xml',
    'sql\scidx.sql.bak', 'sql\DAR_scidx.sql', 'sql\DAR_arcon.sql', 'sql\aridx.sql.bak', 'sql\sample.ctl.bak', 'sql\sddata_hcm_lovs2.sql',
    'sql\DAR_jccon.sql', 'sql\apidx2.sql', 'sql\cmic_dummy_row_tn.tab.bak',
    'sql\UIG_CAM_13155_extra.upd', 'sql\UIG_FIN_24537_1c.upd', 'sql\UIG_CAM_123_1.sql',
    'sql\UIG_AP_13155.upd', 'sql\DAR_UIG_CAM_13155.upd', 'sql\UIG_FIN_24537.upd.bak',
    'sql\UIG_UNKNOWN_13155.upd', 'sql\UIG_GG_13155_extra.upd', 'sql\UIG_GG_13155.upd.bak',
    'sql\ue_maintain.pb', 'sql\img_debug_configuration.trg', 'sql\ue_maintain.ps',
    'sql\patch-10_jsr.SQL', 'sql\patch-00_jsr.sql', 'sql\patch-1_jsr.sql', 'sql\patch-001_jsr.sql',
    'sql\patch-01_jsr.sql.bak', 'sql\patch-01_other.sql', 'sql\uncalled.VWT', 'sql\UIG_GRANTS_TO_JSS.sql')
$mixedFiles = $files.Clone()
foreach ($path in $ordinary) { $mixedFiles[$path] = '-- needs a call' }
$missing = @('absent/scidx.sql', 'absent/arcon.sql', 'absent/patch-04_jsd.SQL', '../UiG/jAvA/missing.sql', 'absent/DAR_110_2.sql',
    'absent/sample.ctl', 'absent/UIG_FIN_99999_2.upd', 'UIG_GG_13155.upd', 'absent/jcidx.sql', 'absent/ue_maintain_extra.pb',
    'absent/uig_grants_to_jss_extra.sql', 'absent/uig_grants_to_jss.sql.bak', 'absent/view.vwt.bak')
$mixedCalls = $calls + @($missing | ForEach-Object { '@@' + $_ })
$mixedRoot = New-TestHotfix "directions-mixed\$id" ($mixedCalls -join $nl) $mixedFiles
$mixedMaster = Set-TestMasterName $mixedRoot
$argsToPass = @('-HotfixPath', $mixedRoot, '-MasterPath', $mixedMaster, '-NonInteractive')
foreach ($mode in @('normal', 'detailed')) {
    $runArgs = $argsToPass
    if ($mode -eq 'detailed') { $runArgs += '-DetailedReport' }
    $run = Run-Cli $runArgs "directions-$mode" $true
    Assert-Equal $run.ExitCode 1 "$mode reports genuine findings"
    $summary = Get-Content -Raw -LiteralPath $run.SummaryPath
    Assert-True ((Get-Content -Raw -LiteralPath $run.Log).Contains($summary.TrimEnd())) "$mode console and TXT match"
    Assert-True ($summary.Contains("Check complete. $($ordinary.Count + $missing.Count) items for optional review.")) "$mode counts each required finding once"
    Assert-True ($summary.Contains("Files with no matching call in the master ($($ordinary.Count))")) "$mode has the expected uncalled count"
    foreach ($path in $ordinary) { Assert-True ($summary.Contains("  $path$nl")) "$mode lists $path" }
    Assert-True ($summary.Contains("Master calls with no matching file ($($missing.Count))")) "$mode has the expected missing call count"
    for ($i = 0; $i -lt $missing.Count; $i++) {
        Assert-True ($summary.Contains("  $($missing[$i]) (master script line $($calls.Count + $i + 1))")) "$mode lists the required call to $($missing[$i])"
    }
}
$coverage = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $run.Folder -Filter '*_files.csv').FullName)
Assert-Equal (@($coverage | Where-Object DirectReferenceStatus -eq 'NoDirectReferenceFound' | ForEach-Object RelativeFilePath | Sort-Object) -join '|') (($ordinary | Sort-Object) -join '|') 'CSV uncalled rows match the report'
Assert-Equal $coverage.Count ($ordinary.Count + 2) 'The two present, called missing-target exceptions retain ordinary coverage rows'
$refs = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $run.Folder -Filter '*_references.csv').FullName | Sort-Object { [int]$_.LineNumber })
$expectedStatuses = @('IgnoredMissing') * 5 + @('Resolved') * 3 + @('MissingInHotfix') * $missing.Count
Assert-Equal ($refs.Status -join ',') ($expectedStatuses -join ',') 'Reference CSV classifies each normalized call in master line order'
Assert-True ($summary.Contains("Total files discovered: $($mixedFiles.Count + 1)")) 'Detailed inventory includes every file'
Assert-True ($summary.Contains('Allowed missing calls ignored: 5')) 'Detailed total includes the five allowed absences'

# The excluded Java directories still participate in traversal, zero-byte and prohibited-call checks.
$empty = 'UiG\jAvA\deep\tree\resource.xml'
[IO.File]::WriteAllBytes((Join-Path $root $empty), [byte[]]@())
$emptyControl = 'load\deep\other_pyempimp.CtL'
[IO.File]::WriteAllBytes((Join-Path $root $emptyControl), [byte[]]@())
Set-Content -LiteralPath (Join-Path $root 'UiG\jAvA\create_z_audit_columns_trap_delete.pb') -Value '-- target'
Add-Content -LiteralPath $master -Value '@@../uig/java/create_z_audit_columns_trap_delete.pb'
$nested = New-Audit $root $master (Split-Path -Parent $master) $true
Invoke-Audit $nested
Assert-Equal (($nested.ZeroByteFiles.RelativePath | Sort-Object) -join '|') ((@($empty, $emptyControl) | Sort-Object) -join '|') 'Exempt Java resources and control files remain in the zero-byte check'
Assert-Equal $nested.ProhibitedCalls.Count 1 'A direct prohibited call into the exempt directory is still reported'
Assert-Equal @($nested.References | Where-Object { -not $_.Direct -and $_.Status -eq 'MissingInHotfix' }).Count 2 'The direct-call exceptions do not excuse missing calls in a reachable helper'

[IO.File]::WriteAllBytes((Join-Path $root 'modules\deep\sCiDx.SQL'), [byte[]]@())
Add-Content -LiteralPath $master -Value '@@../modules/deep/scidx.sql'
$indexAudit = New-Audit $root $master (Split-Path -Parent $master) $false
Invoke-Audit $indexAudit
Assert-True ($indexAudit.ZeroByteFiles.RelativePath -contains 'modules\deep\sCiDx.SQL') 'scidx.sql remains in zero-byte checks'
Assert-Equal @($indexAudit.References | Where-Object { $_.SourceText -like '*scidx.sql' -and $_.Status -eq 'Resolved' }).Count 1 'Calls to supplied scidx.sql resolve'
