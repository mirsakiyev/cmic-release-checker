# Run by Test-Checker.ps1 against disposable input only.
Write-Host 'Checking Oracle source, SET ESCAPE OFF and external-command evidence.'
$id = 'V12-023-2-02-HF-AMA-21'
$nl = [Environment]::NewLine
$source = @'
EXECUTE da.pkg.update_example(1);
EXEC :out_value := da.example_fn('literal');
CALL da.pkg.other_proc(2);
FUNCTION example_fn(p NUMBER) RETURN NUMBER;
FUNCTION example_fn(p NUMBER) RETURN NUMBER IS
  r number;
BEGIN
  r := t_tax4_inc_factor;
  EXECUTE IMMEDIATE q'[select 'text'
    @string_only.sql
    HOST sqlplus string_only
  from dual]';
  EXECUTE da.pkg.log_text('example
    START string_only.sql
  text');
  RETURN r;
END;
/
/* EXECUTE sample
   HOST sqlplus comment_only */
PROMPT RUN and HOST sqlplus display_only
'@
$root = New-TestHotfix "oracle-source\$id" '@compiled.pb' @{ 'sql\compiled.pb' = $source }
$master = Set-TestMasterName $root
$cliArgs = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
$clean = Run-Cli ($cliArgs + '-IncludeNested') 'oracle-source-clean' $true
Assert-Equal $clean.ExitCode 0 'Ordinary Oracle source creates no file-call finding'
Assert-True ((Get-Content -LiteralPath $clean.SummaryPath -Raw).Contains('Check complete. No findings.')) 'No false incomplete warning in standard TXT'
$parsed = Read-Script (Join-Path $root 'sql\compiled.pb')
Assert-Equal $parsed.Issues.Count 0 'Multiline literals in EXEC and EXECUTE IMMEDIATE keep their lexical state'
Assert-Equal $parsed.Calls.Count 0 'Oracle declarations and mentions in output, comments and strings are not script calls'

$root = New-TestHotfix "oracle-run\$id" (@('r number;', 'r := t_tax4_inc_factor;', 'R -- run buffer', 'run', 'GET buffer.sql') -join $nl) @{}
$master = Set-TestMasterName $root
$parsed = Read-Script $master
Assert-Equal (($parsed.Calls | ForEach-Object LineNumber) -join ',') '3,4,5' 'Standalone R, RUN and GET are distinguished from PL/SQL r statements'
$run = Run-Cli @('-HotfixPath', $root, '-MasterPath', $master) 'oracle-run-buffer' $true
Assert-Equal $run.ExitCode 2 'Unsupported buffer commands remain incomplete'

$root = New-TestHotfix "oracle-escape\$id" '@driver.sql' @{
    'sql\driver.sql' = (@('set eScApE off; -- compiler setting', 'START DAR_CF-38207_1.sql') -join $nl)
    'sql\DAR_CF-38207_1.sql' = '@@create_z_audit_columns_trap_delete.pb;'
    'sql\create_z_audit_columns_trap_delete.pb' = '-- inert target'
}
$master = Set-TestMasterName $root
$cliArgs = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
foreach ($mode in @('default','detailed')) {
    $options = if ($mode -eq 'default') { $cliArgs } else { $cliArgs + @('-IncludeNested', '-DetailedReport') }
    $run = Run-Cli $options ('oracle-escape-' + $mode) $true
    $summary = Get-Content -LiteralPath $run.SummaryPath -Raw
    Assert-Equal $run.ExitCode 0 'Literal child calls after SET ESCAPE OFF do not cause incomplete or prohibited findings'
    Assert-True (-not $summary.Contains('PROHIBITED HOTFIX SCRIPT CALL')) 'A child call to the named file is outside the master-only rule'
    Assert-True (-not $summary.Contains('Incomplete checks')) 'ESCAPE OFF alone is fully modeled for literal calls'
    if ($mode -eq 'detailed') {
        $refs = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $run.Folder -Filter '*_references.csv').FullName)
        Assert-Equal @($refs | Where-Object { $_.Target -eq 'DAR_CF-38207_1.sql' -and $_.Status -eq 'Resolved' }).Count 1 'The detailed reference CSV agrees about the START'
        Assert-Equal @($refs | Where-Object { $_.Target -eq 'create_z_audit_columns_trap_delete.pb' -and $_.Status -eq 'Resolved' -and $_.Direct -eq 'False' }).Count 1 'General nested analysis still records the indirect reference'
    }
}
foreach ($case in @(
    @{ Text = @('SET ESCAPE OFF','START &chosen.sql'); Target = '&chosen.sql' }
    @{ Text = @('SET ESCAPE !','SET ESCAPE OFF','START driver.sql'); Target = 'driver.sql' }
)) {
    $root = New-TestHotfix ("oracle-setting-" + $case.Target + '\' + $id) ($case.Text -join $nl) @{ 'sql\driver.sql' = '-- supplied' }
    $master = Set-TestMasterName $root
    $audit = New-Audit $root $master (Split-Path -Parent $master) $true
    Invoke-Audit $audit
    Assert-Equal $audit.ExitCode 2 'Variables and unsupported custom settings remain uncertain'
    Assert-Equal $audit.References[0].Status 'Unresolved' 'ESCAPE OFF never turns a variable or an unknown setting into a filename match'
}

# A stand-in client and shell marker make accidental dispatch observable without a database.
$bin = [IO.Directory]::CreateDirectory((Join-Path $work 'inert-clients')).FullName
$marker = Join-Path $bin 'unexpected-dispatch.txt'
Set-Content -LiteralPath (Join-Path $bin 'sqlplus.cmd') -Encoding ASCII -Value ('@echo fixture > "' + $marker + '"')
$external = @('-- fixture padding') * 81
$external += @('HOST sqlplus fixture_user/fixture_password@fixture_service /* -',
    '@fixture_continuation', ('! echo fixture > "' + $marker + '"'),
    'sqlplus fixture_second_login', 'START DAR_CF-38207_1.sql')
$root = New-TestHotfix "oracle-external\$id" 'START "../jspsql/dbdefine_verify_HF.sql"' @{
    'jspsql\dbdefine_verify_HF.sql' = $external -join $nl
    'sql\DAR_CF-38207_1.sql' = '-- version script'
}
$master = Set-TestMasterName $root
$previousPath = $env:PATH
try {
    $env:PATH = $bin + ';' + $previousPath
    # Record actual Read-Script invocations while running the normal checker entry point.
    & {
        $originalReader = (Get-Command Read-Script).ScriptBlock
        $readPaths = [Collections.Generic.List[string]]::new()
        function Read-Script([string]$Path, $Audit = $null, $MasterSnapshot = $null) {
            $readPaths.Add($Path)
            & $originalReader $Path $Audit $MasterSnapshot
        }
        $HotfixPath = @($root)
        $MasterPath = @($master)
        $ReportDirectory = Join-Path $work 'oracle-reader-trace'
        $NonInteractive = $true
        $code = Invoke-Checker 6>$null
        Assert-Equal $code 0 'The instrumented default checker completes'
        Assert-Equal $readPaths.Count 1 'Only one script is passed to Read-Script in default mode'
        Assert-Equal $readPaths[0] $master 'That script is the selected master'
        $readPaths.Clear()
        $IncludeNested = $true
        $code = Invoke-Checker 6>$null
        Assert-Equal $code 2 'The instrumented nested run analyzes the external command'
        Assert-True ($readPaths.Contains((Join-Path $root 'jspsql\dbdefine_verify_HF.sql'))) 'The same instrumentation observes the helper when nested traversal is requested'
    }
    foreach ($mode in @('default','nested','detailed')) {
        $options = @('-HotfixPath', $root, '-MasterPath', $master, '-NonInteractive')
        if ($mode -ne 'default') { $options += '-IncludeNested' }
        if ($mode -eq 'detailed') { $options += '-DetailedReport' }
        $run = Run-Cli $options ('oracle-external-' + $mode) $true
        $summary = Get-Content -LiteralPath $run.SummaryPath -Raw
        $console = Get-Content -LiteralPath $run.Log -Raw
        if ($mode -eq 'default') {
            Assert-Equal $run.ExitCode 0 'A present helper with a HOST command does not make the default run incomplete'
            Assert-True ($summary.Contains('Check complete. No findings.') -and $console -notmatch 'HOST sqlplus|External command found') 'A helper-only HOST command produces no warning in the default console or TXT'
        } else {
            Assert-Equal $run.ExitCode 2 'An external command in a parsed helper makes general nested analysis incomplete'
            Assert-True ($summary.Contains('jspsql\dbdefine_verify_HF.sql:82 - External command found in source; not executed by Hotfix Checker.') -and $summary.Contains('    HOST sqlplus')) 'External command evidence shows its location and safe command words'
            Assert-Equal ([regex]::Matches($summary, 'Static analysis cannot determine which scripts an external command would reach\.').Count) 1 'The reachability limitation appears once per summary'
        }
        Assert-True (-not $summary.Contains('for optional review')) 'External commands are outside the optional count'
        Assert-True (-not (Test-Path -LiteralPath $marker)) 'Neither a client nor a shell command in source was dispatched'
        Assert-True ($console.Contains($summary.TrimEnd())) 'The console agrees with the saved summary'
        foreach ($path in @($run.Log) + @(Get-ChildItem -LiteralPath $run.Folder -File | ForEach-Object FullName)) {
            Assert-True ((Get-Content -LiteralPath $path -Raw) -notmatch 'fixture_user|fixture_password|fixture_service|fixture_continuation|fixture_second_login|unexpected-dispatch') 'External arguments and connection strings are omitted from the log, TXT and CSV'
        }
        if ($mode -eq 'detailed') {
            $refs = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $run.Folder -Filter '*_references.csv').FullName)
            Assert-Equal @($refs | Where-Object { $_.Command -eq 'HOST' -and $_.Status -eq 'Unsupported' -and -not $_.Arguments }).Count 3 'All external source forms retain a redacted unsupported reference'
            Assert-Equal @($refs | Where-Object { $_.Target -eq 'DAR_CF-38207_1.sql' -and $_.Status -eq 'Resolved' }).Count 1 'Shell punctuation and continued operands do not hide the following real START'
        }
    }
    # CSV selection uses the same audit. Include a callable hook, installer and
    # deployment script whose execution would leave a marker in the test folder.
    $perlMarker = 'open(my $fh, ">", q{' + $marker.Replace('\','/') + '}) or die;'
    $masterText = @('START ../deploy.cmd', 'START ../v12hotfixinstall/v12hotfixinstall.pl',
        ("START $id.last.perl"), 'BEGIN NULL; END;', '/', "UPDATE da.sysopt SET SYS_CUSTOM_HOTFIX_CODE = '';", '-- JIRA HOTFIX CASE is BUILD-12312') -join $nl
    $root = New-TestHotfix "oracle-csv\$id" $masterText @{
        'deploy.cmd' = 'REM fixture' + $nl + 'echo dispatched > "' + $marker + '"'
        'v12hotfixinstall\v12hotfixinstall.pl' = 'my $hotfix = "OLD";' + $nl + $perlMarker
        'sql\V12-023-2-02-HF-AMA-01.last.perl' = $perlMarker
        'documentation\old.docx' = 'fixture document'
    }
    $master = Join-Path $root "sql\$id.sql"
    Move-Item -LiteralPath (Join-Path $root 'sql\master.sql') -Destination $master
    Set-Content -LiteralPath (Join-Path $bin 'perl.cmd') -Encoding ASCII -Value ('@echo fixture > "' + $marker + '"')
    $csv = Join-Path $work 'oracle-source-input.csv'
    [pscustomobject]@{HotfixPath=$root; MasterPath=$master; WorkingDirectory=(Split-Path -Parent $master)} |
        Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8
    $run = Run-Cli @('-InputCsv', $csv, '-NonInteractive') 'oracle-local-edits' $true
    Assert-Equal $run.ExitCode 0 'The CSV audit can resolve these files and finish with only local edits'
    Assert-True (-not (Test-Path -LiteralPath $marker)) 'Deployment script, Perl hooks and installer were never run'
    Assert-True ((Get-Content -LiteralPath $run.SummaryPath -Raw).Contains('Local file changes')) 'Completed edits are explicitly labeled as local'
    Assert-True ([IO.File]::ReadAllText($master).Contains("SYS_CUSTOM_HOTFIX_CODE = '$id'")) 'The assignment changed in the SQL file on disk'
    Assert-True ([IO.File]::ReadAllText((Join-Path $root 'v12hotfixinstall\v12hotfixinstall.pl')).Contains(('my $hotfix = "' + $id + '";'))) 'The installer hotfix value changed on disk'
    Assert-True ((Test-Path -LiteralPath (Join-Path $root "sql\$id.last.perl")) -and (Test-Path -LiteralPath (Join-Path $root "documentation\$id.docx"))) 'Hook and document renames still apply'
} finally { $env:PATH = $previousPath }
