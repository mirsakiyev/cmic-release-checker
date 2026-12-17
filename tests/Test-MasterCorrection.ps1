# The main regression harness supplies the assertions, scratch space and CLI helper.
Write-Host 'Checking selected master hotfix ID corrections.'

# Keep the compiler's actual banner and the expected output as literal examples.
# Comparing the entire master also checks the spaces inside the banner and APPEND.
$compilerId = 'V12-024-2-02-HF-AMI-01'
$targetId = 'V12-024-2-02-HF-AMI-10b'
$utf8 = [Text.UTF8Encoding]::new($false)
$bannerCases = @(
    @{
        Name = 'compiler'; Occurrences = 1
        Before = 'PROMPT -- ==  CMiC Software Release v12-024-2                     UIG HOT FIX 01  =='
        After  = 'PROMPT -- ==  CMiC Software Release v12-024-2                AMI UIG HOT FIX 10b  =='
    },
    @{
        Name = 'tabs'; Occurrences = 3
        Before = "  `tPROMPT`t--  ==`tCMiC Software  Release`tv12-024-2`t  UIG`tHOT  FIX`t 01`t ==  "
        After  = "  `tPROMPT`t--  ==`tCMiC Software  Release`tv12-024-2                   AMI UIG HOT FIX 10b  ==  "
    },
    @{ Name = 'absent'; Occurrences = 19; Before = ''; After = '' }
)
foreach ($case in $bannerCases) {
    $root = Join-Path $work ("banner-" + $case.Name + '\' + $targetId)
    $sql = [IO.Directory]::CreateDirectory((Join-Path $root 'sql'))
    $master = Join-Path $sql.FullName ($targetId + '.sql')
    $inputLines = @('-- JIRA HOTFIX CASE is BUILD-12312', '@wrong\py_post.pb', '@missing.sql',
        'PROMPT V12-024-2-02-HF-AMI-010 V12-024-2-02-HF-AMI-01b V12-024-2-02-HF-AMI-01-extra')
    $expectedLines = $inputLines[0..2] + "PROMPT $targetId $targetId V12-024-2-02-HF-AMI-01-extra"
    if ($case.Before) {
        $inputLines += $case.Before
        $expectedLines += $case.After
    }
    foreach ($n in 1..$case.Occurrences) {
        $inputLines += "SPOOL $compilerId.$n.TXT aPpEnD"
        $expectedLines += "SPOOL $targetId.$n.TXT aPpEnD"
    }
    $inputLines += "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';"
    $expectedLines += "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '$targetId';"
    [IO.File]::WriteAllText($master, ($inputLines -join "`r`n"), $utf8)
    $argsForChecker = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
    $label = 'banner-' + $case.Name
    $first = Run-Cli $argsForChecker $label $true
    Assert-Equal $first.ExitCode 1 "$label completes correction with two missing calls"
    $expectedBytes = $utf8.GetBytes(($expectedLines -join "`r`n"))
    Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($expectedBytes)) "$label preserves every byte outside the intended edits"
    $summary = Get-Content -Raw -LiteralPath $first.SummaryPath
    $status = 'Check complete. 2 items for optional review.'
    Assert-True ($summary.Contains($status) -and (Get-Content -Raw -LiteralPath $first.Log).Contains($status)) "$label reports the optional review status in the TXT and console"
    Assert-True ($summary.Contains('wrong\py_post.pb (master script line 2)') -and $summary.Contains('missing.sql (master script line 3)')) "$label lists both missing calls"
    $expectedCount = $case.Occurrences + 2
    Assert-True ($summary.Contains("Master SQL: updated $expectedCount hotfix ID references") -and $summary.Contains("SYS_CUSTOM_HOTFIX_CODE: set to $targetId")) "$label reports the applied changes"
    Assert-Equal $summary.Contains("Release banner: AMI UIG HOT FIX 10b") ([bool]$case.Before) "$label shows only a changed banner"

    $hash = (Get-FileHash -LiteralPath $master).Hash
    $time = [IO.File]::GetLastWriteTimeUtc($master)
    $second = Run-Cli $argsForChecker ($label + '-again') $true
    Assert-Equal $second.ExitCode 1 "$label rerun retains the missing calls"
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash "$label rerun preserves the file bytes"
    Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $time.Ticks "$label rerun skips the write"
    $summary = Get-Content -Raw -LiteralPath $second.SummaryPath
    Assert-True ($summary.Contains($status) -and $summary -notmatch 'Local file changes') "$label rerun retains both observations and reports zero changes"
}

# Braces mark only the build tokens that should change. Compare the full byte
# stream, including the BOM, mixed line endings and the final unterminated line.
$id = 'V12-024-2-02-HF-ALC-10b'
$layout = @'
-- JIRA HOTFIX CASE is BUILD-12312
SPOOL V12-024-2-02-HF-ALC-{01}.TXT
  sPoOl    "log files\V12-024-2-02-HF-ALC-01\v12-024-2-02-hf-alc-{02}.TxT"   aPpEnD
SPOOL 'logs/archive/V12-024-2-02-HF-ALC-{01b}.txt' APPEND
/* log */ SPOOL V12-024-2-02-HF-ALC-{10B}.TXT
SPOOL D:V12-024-2-02-HF-ALC-{000123Z}.TXT
SPOOL V12-024-2-02-HF-ALC-10b.TXT
SPOOL plain.log APPEND
SPOOL V12-024-2-02-HF-OTHER-02.TXT
SPOOL V12-024-2-02-HF-ALC-{02}.TXT.bak
SPOOL COPY-V12-024-2-02-HF-ALC-02.TXT
SPOOL OFF
-- SPOOL V12-024-2-02-HF-ALC-{02}.TXT
/*
SPOOL V12-024-2-02-HF-ALC-{02}.TXT
*/
PROMPT SPOOL V12-024-2-02-HF-ALC-{01b}.TXT
SELECT q'[
SPOOL V12-024-2-02-HF-ALC-{02}.TXT
]' FROM dual;
UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = 'V12-024-2-02-HF-ALC-10b';
'@
$layout = ($layout -replace '\r?\n', "`n").Replace('  sPoOl    ', "`tsPoOl`t").Replace('SPOOL OFF', "SPOOL OFF`r")
$root = Join-Path $work "mixed-spools\$id"
$sql = [IO.Directory]::CreateDirectory((Join-Path $root 'sql'))
$master = Join-Path $sql.FullName ($id + '.sql')
$encoding = [Text.Encoding]::Unicode
$beforeText = $layout -replace '\{([0-9]+[A-Za-z]?)\}', '$1'
$afterText = $layout -replace '\{[0-9]+[A-Za-z]?\}', '10b'
[IO.File]::WriteAllText($master, $beforeText, $encoding)
$argsForChecker = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
$first = Run-Cli $argsForChecker 'mixed-spools' $true
Assert-Equal $first.ExitCode 0 'SPOOL corrections alone exit cleanly'
Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($encoding.GetPreamble() + $encoding.GetBytes($afterText))) 'Five active SPOOL logs and five other complete IDs change'
$summary = Get-Content -Raw -LiteralPath $first.SummaryPath
Assert-True ($summary.Contains('Master SQL: updated 10 hotfix ID references') -and (Get-Content -Raw -LiteralPath $first.Log).Contains($summary.TrimEnd())) 'Console and TXT count each corrected SPOOL once'
$hash = (Get-FileHash -LiteralPath $master).Hash
$stamp = [IO.File]::GetLastWriteTimeUtc($master)
$second = Run-Cli $argsForChecker 'mixed-spools-again' $true
Assert-Equal $second.ExitCode 0 'Corrected SPOOL master exits cleanly on rerun'
Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'Corrected SPOOL targets are byte-identical on rerun'
Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $stamp.Ticks 'Corrected SPOOL master skips the second write'
Assert-True (-not (Get-Content -Raw -LiteralPath $second.SummaryPath).Contains('Local file changes')) 'Rerun reports zero edits'

$template = @'
-- JIRA HOTFIX CASE is BUILD-12312
SPOOL {mixed}.TXT aPpEnD
SELECT 'TIMESTAMPER {id}: begin' FROM dual;
PROMPT *{banner}*
PROMPT Send output file {id}.TXT
PROMPT unrelated build 01
PROMPT Example only: UIG HOT FIX 01
/* comment */ PROMPT UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = 'display';
-- Nexus_01, v12-023-2, V12-023-2-02-HF-SPH-010ZZ, V12-023-2-02-HF-SPH-01-extra, V12-023-2-02-HF-OTHER-01
/* UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = 'comment'; */
PROMPT UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = 'display';
SELECT q'[it's an example:
PROMPT * UIG HOT FIX 01        *
UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = 'sample';]' FROM dual;
UPDATE another_table SET SYS_CUSTOM_HOTFIX_CODE = '';
UPDATE da.sysopt SET OTHER_FIELD = 'literal' WHERE SYS_CUSTOM_HOTFIX_CODE = 'predicate';
UPDATE da.sysopt
   SET OPT_SYS_UPGRADE_DESC = CASE WHEN x=1 THEN '{id}' ELSE '{id}' END,
       SYS_CUSTOM_HOTFIX_CODE = '{value}',
       SYS_UPGRADE_DESC = CASE WHEN x=1 THEN '{id}' ELSE '{id}' END
 WHERE SYS_CUSTOM_HOTFIX_CODE = 'old predicate';
@{id}.child.sql
'@
foreach ($case in @(
    @('V12-023-2-02-HF-SPH-', '14', 65001, $true, ''),
    @('V12-020-2-02N-HF-AMI-', '03', 1252, $false, 'STALE'),
    @('V12-024-2-02-HF-AMI-', '05b', 1252, $false, 'STALE'),
    @('V12-024-2-02-HF-AMI-', '01B', 65001, $true, ''),
    @('V12-024-2-02-HF-ALC-', '01', 1200, $true, ''),
    @('V12-023-2-02-HF-XYZ-', '103', 65001, $false, 'V12-023-2-02-HF-XYZ-01')
)) {
    $prefix, $build, $page, $bom, $oldValue = $case
    $id = $prefix + $build
    $compiler = $prefix + '01'
    $root = Join-Path $work ('master correction\' + $id)
    $sql = Join-Path $root 'sql'
    [void][IO.Directory]::CreateDirectory($sql)
    $master = Join-Path $sql ($id.ToLowerInvariant() + '.SQL')
    $child = Join-Path $sql ($id + '.child.sql')
    $childText = "-- nested script $compiler"
    [IO.File]::WriteAllText($child, $childText)
    $layout = $template.Replace('Nexus_01', ([char]233 + ' Nexus_01'))
    if ($page -eq 1252) { $layout = $layout.Replace([string][char]13, '').TrimEnd() + [char]10 }
    else { $layout = [regex]::Replace($layout.TrimEnd(), '\r?\n', [Environment]::NewLine) }
    $customer = $prefix.Split('-')[-2]
    $label = "$customer UIG HOT FIX $build"
    $beforeText = $layout.Replace('{mixed}', $compiler.ToLowerInvariant()).Replace('{id}', $compiler).Replace('{banner}', ' UIG HOT FIX 01        ').Replace('{value}', $oldValue)
    $afterText = $layout.Replace('{mixed}', ($prefix.ToLowerInvariant() + $build)).Replace('{id}', $id).Replace('{banner}', ($label.PadLeft(21) + '  ')).Replace('{value}', $id)
    $encoding = [Text.Encoding]::GetEncoding($page)
    [byte[]]$preamble = @()
    if ($bom) { $preamble = $encoding.GetPreamble() }
    [IO.File]::WriteAllBytes($master, ($preamble + $encoding.GetBytes($beforeText)))
    $argsForChecker = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive', '-IncludeNested')
    $run = Run-Cli ($argsForChecker + '-DetailedReport') ('master-detail-' + $build) $true
    Assert-Equal $run.ExitCode 0 "All checks read the corrected master for build $build"
    Assert-Equal ([Convert]::ToBase64String([IO.File]::ReadAllBytes($master))) ([Convert]::ToBase64String($preamble + $encoding.GetBytes($afterText))) 'Only intended bytes change, including in both CASE branches'
    Assert-Equal ([IO.File]::ReadAllText($child)) $childText 'Nested SQL is read without edits'
    $changes = if ($build -eq '01') { 0 } elseif ($oldValue -eq $compiler) { 9 } else { 8 }
    $summary = Get-Content -Raw -LiteralPath $run.SummaryPath
    if ($changes) { Assert-True ($summary.Contains("Master SQL: updated $changes hotfix ID reference")) 'Detailed report counts the changed ID references' }
    else { Assert-True (-not $summary.Contains('Master SQL: updated')) 'An already correct build produces no ID change' }
    Assert-True ($summary.Contains("SYS_CUSTOM_HOTFIX_CODE: set to $id") -and $summary.Contains("Release banner: $label")) 'Detailed report records assignment and banner changes'
    $time = [IO.File]::GetLastWriteTimeUtc($master)
    $hash = (Get-FileHash -LiteralPath $master).Hash
    $rerun = Run-Cli $argsForChecker ('master-repeat-' + $build)
    Assert-Equal $rerun.ExitCode 0 'Already correct master passes normal mode'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'A second run is byte-identical'
    Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $time.Ticks 'No-op preserves the timestamp'
    Assert-True ((Get-Content -Raw -LiteralPath $rerun.SummaryPath) -notmatch 'Local file changes') 'No-op results are reported'
}

$id = 'V12-023-2-02-HF-SPH-14'
$root = Join-Path $work ('master failure\' + $id)
$sql = Join-Path $root 'sql'
[void][IO.Directory]::CreateDirectory($sql)
$master = Join-Path $sql ($id + '.sql')
$good = "SPOOL V12-023-2-02-HF-SPH-01.TXT" + [Environment]::NewLine +
    "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';"
$decoys = @'
PROMPT * UIG HOT FIX 01     *
/* UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE='decoy'; */
select 'doubled '' quote: UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '''';' from dual;
UPDATE da.sysopt SET flag=1 WHERE SYS_CUSTOM_HOTFIX_CODE='';
'@
foreach ($invalid in @($decoys, ($good + [Environment]::NewLine + $good), ($good.Replace("= '';", "= '' || flag;")))) {
    [IO.File]::WriteAllText($master, $invalid)
    $hash = (Get-FileHash -LiteralPath $master).Hash
    $audit = New-Audit $root $master $sql $false
    Invoke-Audit $audit
    Assert-Equal $audit.ExitCode 2 'Missing, ambiguous or computed assignments require review'
    Assert-Equal (Get-FileHash -LiteralPath $master).Hash $hash 'No partial banner or ID changes after planning fails'
}
foreach ($badName in @('wrong.sql', 'V12-023-2-02-HF-SPH-X', 'V12-024-2-02-HF-AMI-10bb', ('V12-024-2-02-HF-AMI-10' + [char]0x212A))) {
    $badFolder = if ($badName -eq 'wrong.sql') { $root } else { Join-Path $work $badName }
    [void][IO.Directory]::CreateDirectory($badFolder)
    $badPath = if ($badName -eq 'wrong.sql') { Join-Path $root $badName } else { Join-Path $badFolder ($badName + '.sql') }
    [IO.File]::WriteAllText($badPath, $good)
    $audit = New-Audit $badFolder $badPath $badFolder $false
    Invoke-Audit $audit
    Assert-Equal $audit.ExitCode 2 'Mismatched names and invalid builds are incomplete'
    Assert-True ($audit.MasterCorrectionNote -match 'filename does not match|Cannot identify') 'Identity failure includes the reason'
    Assert-Equal ([IO.File]::ReadAllText($badPath)) $good 'Identity failure leaves the selected master untouched'
}

[IO.File]::WriteAllText($master, $good)
$before = (Get-FileHash -LiteralPath $master).Hash
$time = [IO.File]::GetLastWriteTimeUtc($master)
$audit = New-Audit $root $master $sql $false
$audit.RecoveryDirectory = Join-Path $work '_master-recovery'
$originalWriter = (Get-Command Write-ScriptBytes).ScriptBlock
$attempts = [Collections.Generic.List[int]]::new()
function Write-ScriptBytes([IO.FileStream]$Stream, [byte[]]$Bytes) {
    $attempts.Add($Bytes.Length)
    if ($attempts.Count -eq 1) {
        $Stream.SetLength(1)
        throw 'Injected partial master write.'
    }
    & $originalWriter $Stream $Bytes
}
Invoke-Audit $audit
Assert-Equal $attempts.Count 2 'A partial master write triggers restoration'
Assert-Equal $audit.ExitCode 2 'Restoring the master leaves the correction incomplete'
Assert-True ($audit.MasterCorrectionNote.Contains('original master was restored and verified')) 'Report identifies successful recovery'
Assert-Equal (Get-FileHash -LiteralPath $master).Hash $before 'Master recovery restores every byte'
Assert-Equal ([IO.File]::GetLastWriteTimeUtc($master).Ticks) $time.Ticks 'Master recovery restores the original timestamp'
Assert-Equal @(Get-ChildItem -LiteralPath $audit.RecoveryDirectory -File).Count 0 'Verified recovery is cleaned up'
Assert-True ($audit.MasterChanges.Count -eq 0) 'A rolled-back plan reports zero applied changes'

function Write-ScriptBytes([IO.FileStream]$Stream, [byte[]]$Bytes) {
    $Stream.SetLength(1)
    throw 'Injected persistent write failure.'
}
$audit = New-Audit $root $master $sql $false
$audit.RecoveryDirectory = Join-Path $work '_master-recovery'
Invoke-Audit $audit
$saved = @(Get-ChildItem -LiteralPath $audit.RecoveryDirectory -Filter 'master-original-*.bak')
Assert-Equal $audit.ExitCode 2 'A failed restoration is incomplete'
Assert-Equal $saved.Count 1 'The verified original survives a failed restoration'
Assert-Equal (Get-FileHash -LiteralPath $saved[0].FullName).Hash $before 'Recovery file retains the original master'
Assert-True ($audit.MasterCorrectionNote.Contains($saved[0].FullName) -and $audit.MasterChanges.Count -eq 0) 'Report names the recovery file and avoids claiming known changes'
