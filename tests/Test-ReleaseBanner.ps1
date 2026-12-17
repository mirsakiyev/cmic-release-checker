# Run by Test-Checker.ps1 with disposable, inert SQL and Perl input.
Write-Host 'Checking mixed family IDs and release banner prerequisites.'
$rule = 'PROMPT -- =========================================================================='
$empty = 'PROMPT -- ==                                                                      =='
$oldTitle = 'PROMPT -- ==  CMiC Software Release v12-023-2                     UIG HOT FIX 22  =='
$title = 'PROMPT -- ==  CMiC Software Release v12-023-2                 AMA UIG HOT FIX 23  =='
$prereq = 'PROMPT -- ==                                   Based on/Requires V12-023-2-HF-02  =='
$variable = 'my $standardHotfixHasToBeInstalled = "v12-023-2-hf-02";'
$installer = 'v12hotfixinstall\v12hotfixinstall.pl'
$id = 'V12-023-2-02-HF-AMA-23'
$stale = 'V12-023-2-02-HF-AMA-22'

# Reconstruct the reported AMA distribution. Only this fixture knows the line numbers.
$lines = @('-- unrelated 01 22 100') * 5931
$banner = @($rule, $rule, $empty, $oldTitle, $empty, $rule, $rule)
$banner.CopyTo($lines, 0)
$lines[7] = 'PROMPT JIRA HOTFIX CASE is BUILD-12312'
foreach ($i in 1..206) { $lines[$i * 5 + 4] = "SPOOL $id.TXT APPEND" }
foreach ($i in 1236,1247,1253,2463,2487,2611,2633,2652,5787,5797,5798,5799) {
    $lines[$i - 1] = if ($i % 2) { "PROMPT Applying $stale" } else { "SELECT 'TIMESTAMPER $stale' FROM dual;" }
}
$lines[5814] = "UPDATE da.sysopt SET OPT_SYS_UPGRADE_DESC = '$stale',"
$lines[5815] = "    SYS_UPGRADE_DESC = '$stale',"
$lines[5816] = "    SYS_CUSTOM_HOTFIX_CODE = '$stale';"
$lines[5929] = "PROMPT Send output file $stale.TXT"
$lines[5930] = 'SPOOL OFF'
$root = New-TestHotfix "ama-regression\$id" ($lines -join "`r`n") @{
    $installer = ('my $hotfix = "' + $id + '";' + "`n" + $variable)
}
$master = Join-Path $root "sql\$id.sql"
Move-Item -LiteralPath (Join-Path $root 'sql\master.sql') -Destination $master
$before = [IO.File]::ReadAllText($master)
$expected = $before.Replace($stale, $id).Replace("$oldTitle`r`n$empty", "$title`r`n$prereq")
$cli = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive', '-DetailedReport')
$run = Run-Cli $cli 'ama-fix' $true
Assert-Equal $run.ExitCode 0 'AMA fixture passes through the batch launcher'
$after = [IO.File]::ReadAllText($master)
Assert-True ($after -ceq $expected) 'Only the 16 stale IDs and two release rows change'
Assert-Equal ([regex]::Matches($after, "(?m)^SPOOL $id\.TXT APPEND")).Count 206 'All correct log names remain unchanged'
$summary = Get-Content -Raw -LiteralPath $run.SummaryPath
Assert-True ($summary.Contains('Master SQL: updated 16 hotfix ID references') -and $summary.Contains("SYS_CUSTOM_HOTFIX_CODE: set to $id")) 'Assignment is included once in the 16 references'
Assert-True ((Get-Content -Raw -LiteralPath $run.Log).Contains($summary.TrimEnd())) 'AMA detailed console matches TXT'
$hash = (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash
$time = [IO.File]::GetLastWriteTimeUtc($master)
$again = Run-Cli $cli 'ama-again' $true
Assert-Equal $again.ExitCode 0 'AMA rerun passes'
Assert-Equal (Get-FileHash -LiteralPath $master -Algorithm SHA256).Hash $hash 'AMA rerun preserves SHA-256'
Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $time.Ticks 'AMA rerun preserves modification time'
Assert-True (-not (Get-Content -Raw -LiteralPath $again.SummaryPath).Contains('Local file changes')) 'AMA rerun reports no changes'

$perl = @'
# my $standardHotfixHasToBeInstalled = "v12-999-1-hf-99";
my $example = '
my $standardHotfixHasToBeInstalled = "v12-999-1-hf-99";
';
=pod
my $standardHotfixHasToBeInstalled = "v12-999-1-hf-99";
=cut
  my    $standardHotfixHasToBeInstalled=
    'v12-024-5-hf-007b' ; # authoritative
__DATA__
my $standardHotfixHasToBeInstalled = "v12-999-1-hf-99";
'@
foreach ($case in @(
    @('AMA','23','01',65001,"`n",'missing'),
    @('A','100','23',1200,"`r`n",'existing'),
    @('NETWORK','23b','22',1252,"`r",'empty'),
    @('AM12','003A','01b',1201,"`n",'later'),
    @('XYZ','23','100',12000,"`r`n",'missing'),
    @('AMA','23','23',12001,"`n",'correct')
)) {
    $customer, $build, $old, $page, $nl, $mode = $case
    $family = "V12-023-2-02-HF-$customer-"
    $target = $family + $build
    $root = New-TestHotfix "banner-$mode-$page\$target" 'placeholder' @{ $installer = $perl }
    $master = Join-Path $root "sql\$target.sql"
    $left = 'PROMPT -- ==  CMiC Software Release v12-023-2'
    $label = "$customer UIG HOT FIX $build"
    $newTitle = $left + $label.PadLeft(80 - $left.Length) + '  =='
    $newRow = 'PROMPT -- ==' + 'Based on/Requires V12-024-5-HF-007B'.PadLeft(68) + '  =='
    $inputRows = @($left + "OLD2  UiG HOT fix $old".PadLeft(80 - $left.Length) + '  ==')
    if ($mode -eq 'later') { $inputRows = @($left + "AM12 AM12 UIG HOT FIX $old".PadLeft(80 - $left.Length) + '  ==') }
    $outputRows = @($newTitle)
    if ($mode -eq 'later') {
        $other = 'PROMPT -- ==  Keep this row                                                       =='
        $inputRows += $other
        $outputRows += $other
    }
    if ($mode -in @('existing','later')) { $inputRows += $prereq }
    if ($mode -eq 'empty') { $inputRows += $empty }
    if ($mode -eq 'correct') { $inputRows = @($newTitle, $newRow) }
    $outputRows += $newRow
    $untouched = "-- $([char]233) 22 100 V12-023-2-HF-02 V12-024-2-02-HF-$customer-22 V12-023-2-02-HF-OTHER-01 " +
        "X$($family)22 $($family)22_x $($family)22-1 $($family)22zz $($family)22$([char]233) $($family)22#"
    $common = @($rule, $untouched, "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '$target';")
    $mixed = @('01','22','01b','100','23' | ForEach-Object { $family + $_ })
    $mixed += $family.ToLowerInvariant() + '02'
    $before = ($inputRows + $common + ('PROMPT ' + ($mixed -join ', '))) -join $nl
    $expected = ($outputRows + $common + ('PROMPT ' + ((@($target) * $mixed.Count) -join ', '))) -join $nl
    $enc = [Text.Encoding]::GetEncoding($page)
    [IO.File]::WriteAllText($master, $before, $enc)
    $audit = New-Audit $root $master $root $false
    Update-MasterHotfixId $audit
    Assert-True (-not $audit.MasterCorrectionFailed) "$mode $target $($audit.MasterCorrectionNote)"
    Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($enc.GetPreamble() + $enc.GetBytes($expected))) "$mode preserves encoding, BOM, separators, unrelated IDs and EOF"
    $count = @($mixed | Where-Object { $_ -cne $target }).Count
    Assert-Equal $audit.MasterChanges[0] "Master SQL: updated $count hotfix ID references" 'Mixed builds count only stale IDs'
    $expectedChanges = if ($mode -eq 'correct') { 1 } else { 3 }
    Assert-Equal $audit.MasterChanges.Count $expectedChanges 'Already correct rows produce no change notes'
    if ($mode -eq 'empty') {
        $colors = @{}
        $report = (Get-Summary $audit -Colors $colors) -split '\r?\n'
        foreach ($change in @("Release banner: $label", 'Release banner: Based on/Requires V12-024-5-HF-007B')) {
            Assert-Equal $colors[[Array]::IndexOf($report, "  $change")] 'Green' "$change is green"
        }
    }
    $again = New-Audit $root $master $root $false
    Update-MasterHotfixId $again
    Assert-True (-not $again.MasterCorrectionFailed -and -not $again.MasterChanges.Count) "$mode is idempotent"
}

foreach ($case in @(
    @('missing', '', 'missing'),
    @('absent', "# $variable", 'found 0'),
    @('ambiguous', "$variable`n$variable", 'found 2'),
    @('invalid', $variable.Replace('v12-023-2-hf-02', '$computed'), 'Invalid'),
    @('unsafe', ('my $example = q{' + "`n$variable`n};"), 'complex Perl'),
    @('locked', $variable, 'read|access|used by another process')
)) {
    $mode, $content, $reason = $case
    $files = @{}
    if ($content) { $files[$installer] = 'my $hotfix = "' + $id + '";' + "`n" + $content }
    $oldRow = $prereq.Replace('V12-023-2-HF-02', $stale)
    $root = New-TestHotfix "prereq-$mode\$id" "$oldTitle`n$oldRow`nPROMPT $stale" $files
    $master = Set-TestMasterName $root
    $before = [IO.File]::ReadAllText($master)
    $audit = New-Audit $root $master $root $false
    $lock = $null
    try {
        if ($mode -eq 'locked') { $lock = [IO.File]::Open((Join-Path $root $installer), 'Open', 'Read', 'None') }
        Invoke-Audit $audit
    } finally { if ($lock) { $lock.Dispose() } }
    Assert-Equal ([IO.File]::ReadAllText($master)) $before.Replace($oldTitle,$title).Replace("PROMPT $stale","PROMPT $id") "$mode preserves prerequisite and updates other references"
    Assert-True ($audit.PrerequisiteNote -match $reason -and (Get-Summary $audit).Contains($audit.PrerequisiteNote)) "$mode explains skipped prerequisite in summary"
}
