#requires -Version 5.1
<#
.SYNOPSIS
Hotfix Checker: static SQL*Plus reference auditing and hotfix file naming.
.DESCRIPTION
No arguments starts the hotfix/master selection workflow. Supplied hotfixes and
masters are paired by array position; relative master/working paths use the hotfix
root. Reports and this utility must be outside every supplied hotfix.
The selected SQL master is corrected to the folder ID before call analysis.
The installer my $hotfix assignment is synchronized with the hotfix folder name.
The five supported Perl/undeploy script filenames in sql are also synchronized.
The documentation DOCX filename is synchronized, and zero-byte files are reported.
Exit codes: 0 completed/no findings; 1 completed/findings; 2 incomplete or failed.
Created by Aslan Mirsakiyev
#>
[CmdletBinding()]
param(
    [string[]]$HotfixPath,
    [string[]]$MasterPath,
    [string[]]$WorkingDirectory,
    [switch]$IncludeNested,
    [switch]$DetailedReport,
    [string]$ReportDirectory = '',
    [string]$InputCsv,
    [ValidateSet('Auto', 'UTF8', 'Default', 'Windows1252', 'Unicode', 'BigEndianUnicode')]
    [string]$ScriptEncoding = 'Auto',
    [ValidateRange(1, 1024)][int]$MaxScriptSizeMB = 64,
    [switch]$NonInteractive,
    [switch]$NoPause,
    [switch]$Help
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$script:ExcludedExtensions = @('.ear', '.java', '.war', '.bc', '.zip',
    '.docx', '.wft', '.perl', '.pl', '.txt', '.cmd', '.sh', '.bat', '.undeploy', '.properties', '.jar', '.deploy', '.bundle')
$script:ZeroByteIgnoredExtensions = @('.pl', '.perl', '.undeploy', '.txt')
$script:ProhibitedScriptName = 'create_z_audit_columns_trap_delete.pb'
$script:JiraCaseMarker = [regex]::new('JIRA[\p{Zs}\t]+HOTFIX[\p{Zs}\t]+CASE[\p{Zs}\t]+is[\p{Zs}\t]+BUILD-', 'IgnoreCase,CultureInvariant')
$script:JiraMissingMessage = 'JIRA hotfix case is missing from the master script.'
$script:JiraNoSpoolMessage = 'JIRA marker could not be inserted: no SPOOL OFF found in the master script'
$script:IncompleteReferenceStatuses = @('Unresolved', 'Ambiguous', 'Unsupported')
$script:ExternalCommandPattern = '^(?:HO(?:S(?:T)?)?(?=\s|$)|SQLPLUS(?:\.EXE)?(?=\s|$)|!)'
$script:ExternalCommandNote = 'External command found in source; not executed by Hotfix Checker.'
$versionModulePattern = @('BI', 'CAM', 'CB', 'CF', 'ECMDEV', 'FCST', 'FIN', 'GCS1',
    'GG', 'HCM', 'INFRA', 'JBJCPC', 'NTGRTN', 'PC', 'TOOL', 'WKF') -join '|'
$script:VersionScriptName = [regex]::new(
    ("\A(?:UIG_(?:$versionModulePattern)_[0-9]+(?:_[0-9]+)?\.upd" +
     "|(?:DA_(?:$versionModulePattern)-" +
     '|(?:DAR|OWKF)_[A-Z][A-Z0-9]*-' +
     '|(?:(?:DAR|OWKF)_)?(?:06|11|1[3-9]|2[0-5]))[0-9]+_[0-9]+[cs]?\.sql)\z'),
    'IgnoreCase,CultureInvariant')
$script:CoverageExemptSuffix = [regex]::new('-0[1-9]_(?:cf|cmic_bi|cmic_wf|jsd|jsr|uig)\.sql\z', 'IgnoreCase,CultureInvariant')
$script:CoverageExemptExactNames = [Collections.Generic.HashSet[string]]::new(
    [string[]]@($script:ProhibitedScriptName, 'arcon.sql', 'aridx.sql', 'sddata_hcm_lovs.sql',
        'jccon.sql', 'apidx.sql', 'jcidx.sql', 'scidx.sql', 'CMIC_DUMMY_ROW_TN.tab', 'cmic_client_license_pool_tn.tab'), [StringComparer]::OrdinalIgnoreCase)
# These base names may additionally have one DAR_ or OWKF_ prefix.
$script:CoverageExemptBaseNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
$script:CoverageExemptBaseNames.UnionWith([string[]](@'
dbdefine_verify.sql
dbdefine_verify_HF2.sql
ai.con ai.syn ai.trg ai.dat ai.idx ai.pb ai.ps ai.tab ai.vw ai#.vw
ap.idx ap.tab ap.vw ap#.vw ap.prd ap.rppd ap.trd
ar.pb ar.ps ar.tab ar.trg ar#.vw ar.vw ar.prd ar.rppd ar.trd
ba.idx
bd.con bd.tab bd#.vw bd.vw
bi.con bi.idx bi.pb bi.ps bi.syn bi.tab bi.trg bi#.vw bi.vw
bp.idx bp.pb bp.ps bp.trg
ci.con ci.idx ci.pb ci.ps ci.tab ci#.vw ci.vw ci.prd ci.rppd ci.trd
cm.con cm.trg cm#.vw cm.vw cm.prd cm.rppd cm.trd
dm.con dm.idx dm.pb dm.ps dm.tab dm.trg dm#.vw dm.vw dm.prd dm.rppd dm.trd
ecm.con ecm.pb ecm.ps ecm.vw
em.idx em.pb em.ps em.trg em#.vw em.vw em.prd em.rppd em.trd
fa.con fa.pb fa.ps fa.tab fa.trg fa#.vw fa.vw fa.prd fa.rppd fa.trd
gl.con gl.idx gl.trg gl#.vw gl.vw gl.prd gl.rppd gl.trd
gt.con gt.pb gt.ps gt.tab gt.trg gt#.vw gt.vw gt.prd gt.rppd gt.trd
hr.con hr.idx hr.tab hr.trg hr#.vw hr.vw hr.prd hr.rppd hr.trd
img.con img.dat img.idx img.pb img.ps img.tab img.trg img#.vw img.vw img.prd img.rppd img.trd
jb.con jb.dat jb.idx jb.pb jb.ps jb.tab jb#.vw jb.vw jb.prd jb.rppd jb.trd
jc.pb jc.ps jc.trg jc#.vw jc.vw jc.prd jc.rppd jc.trd
ms.con ms.dat ms.idx ms.pb ms.ps ms.tab ms.trg ms#.vw ms.vw ms.prd ms.rppd ms.trd
om.con om.idx om.pb om.ps om.tab om.trg om#.vw om.vw om.prd om.rppd om.trd
pc.con pc.pb pc.ps pc.tab pc.trg pc.vw pc.vwt
mp.con mp.idx mp.tab mp.trg mp.vw
pm.con pm.idx pm.pb pm.ps pm.tab pm.trg pm#.vw pm.vw pm.prd pm.rppd pm.trd
po.con po.idx po.tab po.trg po#.vw po.vw po.prd po.rppd po.trd
prm.con prm.idx prm.tab prm.trg prm.vw prm#.vw prm.prd prm.rppd prm.trd
py.con py.idx py.pb py.ps py.tab py.trg py#.vw py.vw py.prd py.rppd py.trd
rad.con rad.pb rad.ps rad#.vw rad.vw
rp.con rp.idx rp.pb rp.ps rp.trg rp#.vw rp.vw rp.prd rp.rppd rp.trd
rq.con rq.idx rq.tab rq.trg rq#.vw rq.vw rq.prd rq.rppd rq.trd
rti.con rti.idx rti.pb rti.ps rti.tab rti.trg rti#.vw rti.vw rti.seq rti.prd rti.rppd rti.trd
sc.con sc.pb sc.ps sc.tab sc.trg sc#.vw sc.vw sc.prd sc.rppd sc.trd
sd.con sd.idx sd.pb sd.ps sd.tab sd.trg sd#.vw sd.vw sd.prd sd.rppd sd.trd
sys.con sys.idx sys.pb sys.ps sys.tab sys.trg sys#.vw sys.vw
tm.con tm.idx tm.pb tm.ps tm.trg tm#.vw tm.vw
ue.pb ue.ps ue.tab ue.trg ue#.vw ue.vw
wkf.con wkf.dat wkf.idx wkf.pb wkf.ps wkf.tab wkf.trg wkf#.vw wkf.vw wkf.prd wkf.rppd wkf.trd
da.trg da.vw
ap_rti.vw
cm_rti.vw
jc_rti.vw
rti_rti.vw
rti_uig.vw
sc_rti.vw
uig_rti.pb uig_rti.ps
sa.con sa.pb sa.ps sa.trg sa.vw
sys_uig.con sys_uig.cxt sys_uig.pb sys_uig.ps sys_uig.seq sys_uig.tab sys_uig.trg sys_uig.typ sys_uig.vw
uig.con uig.pb uig.ps uig.trg uig.vw uig.prd uig.rppd uig.trd
od.prd od.rppd od.trd
rti_rfi.prd rti_rfi.rppd rti_rfi.trd
trn.prd trn.rppd trn.trd
wkf_uig.con wkf_uig.pb wkf_uig.ps wkf_uig.trg wkf_uig.typ wkf_uig.vw
JSR_SYS.pb JSR_SYS.ps JSR_SYS.vw
JSR_AP.pb JSR_AP.ps JSR_AP.vw
JSR_AR.pb JSR_AR.ps JSR_AR.vw
JSR_BA.pb JSR_BA.ps JSR_BA.vw
JSR_CI.pb JSR_CI.ps JSR_CI.vw
JSR_CM.pb JSR_CM.ps JSR_CM.vw
JSR_EM.pb JSR_EM.ps JSR_EM.vw
JSR_GL.pb JSR_GL.ps JSR_GL.vw
JSR_FA.pb JSR_FA.ps JSR_FA.vw
JSR_HR.pb JSR_HR.ps JSR_HR.vw
JSR_JB.pb JSR_JB.ps JSR_JB.vw
JSR_JC.pb JSR_JC.ps JSR_JC.vw
JSR_MS.pb JSR_MS.ps JSR_MS.vw
JSR_OM.pb JSR_OM.ps JSR_OM.vw
JSR_PM.pb JSR_PM.ps JSR_PM.vw
JSR_PO.pb JSR_PO.ps JSR_PO.vw
JSR_PRM.pb JSR_PRM.ps JSR_PRM.vw
JSR_PY.pb JSR_PY.ps JSR_PY.vw
JSR_SC.pb JSR_SC.ps JSR_SC.vw
JSR_WKF.pb JSR_WKF.ps JSR_WKF.vw
JSR_SD.pb JSR_SD.ps JSR_SD.vw
'@ -split '\s+'))

# These master-call targets may be absent from the hotfix. Keep this list separate
# from coverage exclusions: if a listed file is supplied, it is still checked.
# Match whole filenames ignoring case, after the default .sql suffix is applied.
$script:AllowedMissingCallTargets = @(
    'dbdefine_verify_HF.sql'
    'dbdefine.sql'
    'OWKF_OWF_MONITOR.ps'
    'OWKF_OWF_MONITOR.pb'
    'CMiC_Connect_OWF_Administrator.SQL'
    'dbk_patch_flag.ps'
    'dbk_patch_flag.pb'
    'ptfcompx'
    'get_con_idx_trg_status.sql'
    'sys_multitenant_view.ps'
    'sys_multitenant_view.pb'
    'create_z_audit_columns.sql'
    'uig_grants_to_da.sql'
    'uig_grants_to_jss.sql'
    'da_synonyms_for_uig_obj.sql'
    'sys_create_api.ps'
    'sys_create_api.pb'
    'sysopt.vw'
    'sys_opt.ps'
    'sec.vwt'
    'sys#opt.vw'
    'sys_opt.pb'
    'omopt.vw'
    'om#opt.vw'
    'recreate_altered_vwt.sql'
    'sysinfo.ps'
    'sysinfo.pb'
    'add_jasper_om_reports.sql'
    'add_jasper_pm_reports.sql'
    'cmic_fk_idx_synchronize.sql'
    'da_grants_to_cmic_bi_runtime.sql'
    'da_grants_to_cmic_user_defined_views.sql'
    'da_grants_to_uig.sql'
    'ptfcompx.sql'
    'CF_DA_Grants_To_UIG.grnt'
    'CF_UIG_Grants_To_CF.grnt'
    'CF_DA_Grants_To_CF.grnt'
    'CF_DA_Grants_To_DAR.grnt'
    'CF_UIG_synonyms_for_DA_obj.syn'
    'CF_synonyms_for_DA_obj.syn'
    'CF_synonyms_for_UIG_obj.syn'
    'CF_synonyms_for_CF_obj.syn'
    'CF_Grants_To_UIG.grnt'
    'CF_Grants_To_DA.grnt'
    'CF_Grants_To_DAR.grnt'
    'CF_DA_synonyms_for_CF_obj.syn'
    'CF_UIG_synonyms_for_CF_obj.syn'
    'CF_DAR_synonyms_for_CF_obj.syn'
    'Da_grants_to_jsr.sql'
    'Da_grants_to_jsd.sql'
    'Da_grants_to_owkf.sql'
    'OWKF_Grants_To_DA.sql'
    'CMIC_WF_Grants_To_All.grnt'
    'DA_Grants_To_CMIC_WF.sql'
    'OWKF_Grants_To_CMIC_WF.sql'
    'CMIC_WF_Required_Grants_From_Others.grnt'
    'deftbsp.sql'
    'jss_grants_to_da.sql'
    'dar_grants_to_uig.sql'
    'uig_synonyms_for_da_obj.sql'
    'sys_uig_db_info_ps.plb'
    'dar_synonyms_for_uig_obj.sql'
    'uig_grants_to_dar.sql'
    'uigstdtarget.dat'
    'uigstdtargetforms.dat'
    'uigstdmenuv10x.dat'
    'uigstdmenusaas.dat'
    'uigstdmenuprofessional.dat'
    'uigstdmenuxprojects.dat'
    'uigstdmenucrm.dat'
    'uigstdmenu1000.dat'
    'uigstdmenuforms.dat'
    'uigstdmenu_rp.dat'
    'uigstdmenuv12.dat'
    'uigstdmenunexus.dat'
    'uigfeaturetestmenu.dat'
    'uigconsole.dat'
    'uigconsoleprofessional.dat'
    'uigconsolesaas.dat'
    'uigconsolexprojects.dat'
    'uigconsolenexus.dat'
    'da_grants_to_cmic_report_views.sql'
    'cmic_report_views.dat'
    'CMIC_REPORT_VIEWS_grants_to_CMIC_REPORT_WRITER.sql'
    'CMIC_REPORT_VIEWS_grants_to_CMIC_BI_RUNTIME.sql'
    'DA_Grants_To_CMIC_BI.sql'
    'custinst.sql'
    'dar_custinst.sql'
    'uig_custinst.sql'
    'jsr_custinst.sql'
    'install_custom_prd.sql'
    'bi_cmic_default.dsd'
    'cmic_compile_detail.sql'
    'invalidobjects.sql'
    'img_debug_configuration.trg'
    'ue_maintain.pb'
    'ue_maintain.ps'
)
$script:AllowedMissingCallNames = [Collections.Hashtable]::new([StringComparer]::OrdinalIgnoreCase)
foreach ($allowedTarget in $script:AllowedMissingCallTargets) {
    $name = if ([IO.Path]::GetExtension($allowedTarget)) { $allowedTarget } else { $allowedTarget + '.sql' }
    $script:AllowedMissingCallNames[$name] = $true
}
$script:ReportAudits = @()
$script:HotfixBuildPattern = '[0-9]+(?-i:[A-Za-z]?)'
$script:FreeTextCommands = 'REM(?:A(?:R(?:K)?)?)?|PRO(?:M(?:P(?:T)?)?)?|PAU(?:S(?:E)?)?|SPO(?:O(?:L)?)?|DEF(?:I(?:N(?:E)?)?)?|UNDEF\w*|ACC(?:E(?:P(?:T)?)?)?|COL(?:U(?:M(?:N)?)?)?|TTI\w*|BTI\w*'
$script:FreeTextCommandPattern = '^\s*(?i:' + $script:FreeTextCommands + ')(?:\s|$)'

function New-PathMap { return [Collections.Hashtable]::new([StringComparer]::OrdinalIgnoreCase) }
function Test-SamePath([string]$Left, [string]$Right) { return [string]::Equals($Left, $Right, [StringComparison]::OrdinalIgnoreCase) }

function Test-CoverageExemptName([string]$Name) {
    if ($script:CoverageExemptExactNames.Contains($Name) -or $script:CoverageExemptBaseNames.Contains($Name) -or
        $script:VersionScriptName.IsMatch($Name) -or $script:CoverageExemptSuffix.IsMatch($Name)) { return $true }
    foreach ($prefix in @('DAR_', 'OWKF_')) {
        if ($Name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
            return $script:CoverageExemptBaseNames.Contains($Name.Substring($prefix.Length))
        }
    }
    return $false
}

function ConvertTo-SafeText([string]$Text, [switch]$Multiline) {
    $pattern = if ($Multiline) { '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F-\x9F\p{Cf}\u2028\u2029]' } else { '[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]' }
    return [regex]::Replace($Text, $pattern, { param($m) '\u{0:X4}' -f [int]$m.Value[0] })
}
function Write-Console([string]$Message, [string]$Color, [string]$Label) {
    $text = ConvertTo-SafeText $Message -Multiline
    if ($Label) { $Label = ConvertTo-SafeText $Label -Multiline }
    if (-not $Color -or [Console]::IsOutputRedirected) {
        Write-Host ($Label + $text)
    } elseif ($Label) {
        Write-Host $Label -ForegroundColor $Color -NoNewline
        Write-Host $text
    } else { Write-Host $text -ForegroundColor $Color }
}

function Update-AuditProgress($Audit, [string]$Message, [switch]$Force) {
    if ($Audit -and $Audit.ShowProgress) {
        Write-Verbose (ConvertTo-SafeText $Message)
        if ($Force -or $Audit.ProgressWatch.Elapsed.TotalSeconds -ge 2) {
            Write-Console ('  ' + (ConvertTo-SafeText $Message))
            $Audit.ProgressWatch.Restart()
        }
    }
}

function Get-PhysicalPath([string]$Path) {
    if (-not ('HotfixChecker.NativePaths' -as [type])) {
        Add-Type -TypeDefinition @'
using System; using System.Text; using System.Runtime.InteropServices; using Microsoft.Win32.SafeHandles;
namespace HotfixChecker {
    public static class NativePaths {
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern SafeFileHandle CreateFile(string path, uint access, uint share, IntPtr security, uint mode, uint flags, IntPtr template);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
        static extern uint GetFinalPathNameByHandle(SafeFileHandle handle, StringBuilder path, uint size, uint flags);
        public static string Resolve(string path) {
            using (var handle = CreateFile(path, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
                if (handle.IsInvalid) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                var result = new StringBuilder(32768);
                uint size = GetFinalPathNameByHandle(handle, result, (uint)result.Capacity, 2);
                if (size == 0 || size >= result.Capacity) throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                return result.ToString();
            }
        }
    }
}
'@
    }
    $cursor = $Path; $suffix = ''
    while (-not (Test-Path -LiteralPath $cursor)) {
        $suffix = '\' + [IO.Path]::GetFileName($cursor) + $suffix
        $cursor = [IO.Path]::GetDirectoryName($cursor.TrimEnd('\'))
        if (-not $cursor) { throw "Cannot determine the filesystem location: $Path" }
    }
    return [HotfixChecker.NativePaths]::Resolve($cursor).TrimEnd('\') + $suffix
}

function Test-LocationInRoot([string]$Path, [string]$Root) {
    return ((Test-InRoot $Path $Root) -or ((Test-Path -LiteralPath $Root -PathType Container) -and
        (Test-InRoot (Get-PhysicalPath $Path) (Get-PhysicalPath $Root))))
}

function Assert-ReportLocation([string]$Path) {
    foreach ($audit in $script:ReportAudits) {
        if ($audit.NormalizedRoot -and (Test-LocationInRoot $Path $audit.Root)) { throw "ReportDirectory must be outside ALL scanned hotfixes: $($audit.Root)" }
    }
    Assert-NoPathLinks $Path
}

function Write-ReportText([string]$Path, [string[]]$Lines) {
    Assert-ReportLocation $Path
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
    $writer = $null
    try {
        $writer = [IO.StreamWriter]::new($stream, [Text.UTF8Encoding]::new($true))
        foreach ($line in $Lines) { $writer.WriteLine((ConvertTo-SafeText $line -Multiline)) }
    } finally { if ($writer) { $writer.Dispose() } else { $stream.Dispose() } }
}

function Read-ScriptBytes([string]$Path) {
    Assert-NoPathLinks $Path
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
    try {
        if ($stream.Length -gt $MaxScriptSizeMB * 1MB) { throw "Script exceeds the $MaxScriptSizeMB MB read limit; use -MaxScriptSizeMB to increase it." }
        $bytes = New-Object byte[] ([int]$stream.Length)
        $offset = 0
        while ($offset -lt $bytes.Length) {
            $read = $stream.Read($bytes, $offset, $bytes.Length - $offset)
            if (-not $read) { throw 'Script changed or ended unexpectedly while reading.' }
            $offset += $read
        }
        return ,$bytes
    } finally { $stream.Dispose() }
}

function Get-HotfixName([string]$Root, [switch]$SkipLookup) {
    # Get-Item.Name can echo the caller's casing on Windows. The filesystem
    # handle resolves the stored name, including callers using an 8.3 alias.
    $path = if (-not $SkipLookup -and (Test-Path -LiteralPath $Root -PathType Container)) { Get-PhysicalPath $Root } else { $Root }
    $name = ($path.TrimEnd('\', '/') -split '[\\/]')[-1]
    if (-not $name) { return 'InvalidHotfix' }
    return $name
}

function Get-ReportTimestamp([datetime]$UtcNow = [datetime]::UtcNow) {
    $zone = [TimeZoneInfo]::FindSystemTimeZoneById('Eastern Standard Time')
    $localTime = [TimeZoneInfo]::ConvertTimeFromUtc($UtcNow, $zone)
    return $localTime.ToString('yyyyMMdd_hhmmtt', [Globalization.CultureInfo]::InvariantCulture)
}

function Get-ReportName([string]$Name) {
    $safe = [regex]::Replace($Name, '[\\/:*?"<>|\p{Cc}\p{Cf}]', '_').TrimEnd(' ', '.')
    if (-not $safe) { return 'InvalidHotfix' }
    return $safe
}

function New-ReportFolder([string]$ReportRoot, [string]$Timestamp, [string]$Name) {
    $stem = $Timestamp + '_' + (Get-ReportName $Name)
    for ($number = 1; ; $number++) {
        $suffix = if ($number -eq 1) { '' } else { '_' + $number }
        $path = Join-Path $ReportRoot ($stem + $suffix)
        Assert-ReportLocation $path
        if (Test-Path -LiteralPath $path) { continue }
        try { [void](New-Item -ItemType Directory -Path $path -ErrorAction Stop) }
        catch {
            # Another run may have claimed this minute's name after Test-Path.
            if (Test-Path -LiteralPath $path -PathType Container) { continue }
            throw
        }
        Assert-ReportLocation $path
        return $path
    }
}

function Get-InstallerHotfixAssignment([string]$Text, [switch]$Prerequisite) {
    $name = if ($Prerequisite) { 'standardHotfixHasToBeInstalled' } else { 'hotfix' }
    $pattern = '(?:\A|(?<=\n)|(?<=\r)(?!\n))[ \t]*my[ \t]+\$' + $name + '\b'
    if (-not $Prerequisite) {
        $pattern += '[ \t]*=[ \t]*(?<quote>["''])(?<value>(?:\\[^\r\n]|(?!\k<quote>)[^\\\r\n])*)\k<quote>[ \t]*;'
    }
    $candidates = @([regex]::Matches($Text, $pattern))
    $active = New-Object System.Collections.ArrayList
    if ($candidates.Count) {
        $last = $candidates[-1].Index
        $byLine = @{}; foreach ($candidate in $candidates) { $byLine[$candidate.Index] = $candidate }
        $quoteOperator = [regex]'\G(?:(?:q[qxwr]?|m|s|tr|y)(?:\s|[^\w\s]|$)|format(?:\s|=|$))'
        # A complete one-line import of literal symbol names cannot hide an
        # assignment or open a multiline string. Do not skip arbitrary use lines.
        $literalImport = [regex]'\A[ \t]*use[ \t]+[A-Za-z_][A-Za-z0-9_]*(?:::[A-Za-z_][A-Za-z0-9_]*)*[ \t]+qw[ \t]*\([A-Za-z0-9_: \t]*\)[ \t]*;[ \t]*(?:#.*)?\z'
        $quote = ''; $pod = $false; $offset = 0; $lineNumber = 1
        # This is a conservative edit guard, not a Perl interpreter. Inspect
        # context only through the last potential assignment, never execute it.
        while ($offset -le $last) {
            $end = $Text.IndexOfAny([char[]]"`r`n", $offset)
            if ($end -lt 0) { $end = $Text.Length }
            $line = $Text.Substring($offset, $end - $offset)
            if ($pod) { if ($line -cmatch '^=cut(?:\s|$)') { $pod = $false } }
            elseif (-not $quote -and $line -cmatch '^=[A-Za-z]') { $pod = $true }
            elseif (-not $quote -and $line -cmatch '^\s*__(?:DATA|END)__(?:\s|$)') { break }
            elseif (-not $quote -and $literalImport.IsMatch($line)) {
                # e.g. use Fcntl qw(:DEFAULT :flock); -- text only, never loaded.
            }
            else {
                if (-not $quote -and $byLine.ContainsKey($offset)) { [void]$active.Add($byLine[$offset]) }
                if ($offset -eq $last) { break }
                for ($i = 0; $i -lt $line.Length; $i++) {
                    $c = [string]$line[$i]
                    if ($quote) {
                        if ($c -eq '\') { $i++ }
                        elseif ($c -eq $quote) { $quote = '' }
                        continue
                    }
                    if ($c -eq '#') { break }
                    if ($c -eq '"' -or $c -eq "'" -or $c -eq '`') { $quote = $c; continue }
                    # Perl's regex/quote operators, heredocs and format bodies
                    # need a full parser. Refuse candidates beyond them rather
                    # than treating embedded example text as executable code.
                    if ($c -eq '/' -or ($c -eq '<' -and $i + 1 -lt $line.Length -and $line[$i + 1] -eq '<') -or
                        (($i -eq 0 -or $line[$i - 1] -notmatch '[\w$]') -and
                        $quoteOperator.Match($line, $i).Success)) {
                        throw ('Cannot safely identify the hotfix assignment after complex Perl syntax (regex, quote operator, heredoc or format) at line ' + $lineNumber + ', column ' + ($i + 1) + '. Update it manually.')
                    }
                }
            }
            $offset = $end
            if ($offset -lt $Text.Length -and $Text[$offset] -eq "`r") { $offset++ }
            if ($offset -lt $Text.Length -and $Text[$offset] -eq "`n") { $offset++ }
            $lineNumber++
            if ($end -eq $Text.Length) { break }
        }
    }
    if ($active.Count -ne 1) { throw ('Expected exactly one active literal my $' + $name + ' assignment; found ' + $active.Count + '.') }
    if ($Prerequisite) {
        # Count declarations before validating the literal so an invalid second
        # declaration cannot silently select the first one.
        $standardId = [regex]::new(('\G\s*=\s*(?<quote>["''])(?<value>V[0-9]+-(?:[0-9][A-Z0-9]*-)+HF-' +
            $script:HotfixBuildPattern + ')\k<quote>\s*;[ \t]*(?:#[^\r\n]*)?(?=\r|\n|\z)'), 'IgnoreCase,CultureInvariant')
        $literal = $standardId.Match($Text, $active[0].Index + $active[0].Length)
        if (-not $literal.Success) { throw 'Invalid my $standardHotfixHasToBeInstalled assignment. Expected a quoted standard hotfix ID.' }
        return $literal
    }
    return $active[0]
}

function Test-ScriptBytes([IO.Stream]$Stream, [byte[]]$Bytes) {
    if ($Stream.Length -ne $Bytes.Length) { return $false }
    $hasher = [Security.Cryptography.SHA256]::Create()
    try {
        $Stream.Position = 0
        return ([BitConverter]::ToString($hasher.ComputeHash($Bytes)) -eq
            [BitConverter]::ToString($hasher.ComputeHash($Stream)))
    } finally { $hasher.Dispose() }
}

function Write-ScriptBytes([IO.FileStream]$Stream, [byte[]]$Bytes) {
    $Stream.Position = 0
    $Stream.Write($Bytes, 0, $Bytes.Length)
    $Stream.SetLength($Bytes.Length)
    $Stream.Flush($true)
}

function Write-ProtectedHotfixFile($Audit, [string]$Path, [string]$Kind, [byte[]]$Bytes, [byte[]]$Replacement) {
    $stream = $null; $recovery = $null; $backup = ''; $backupCreated = $false
    $keepBackup = $false
    $writeState = 'Original'
    try {
        Assert-NoPathLinks $path
        $item = Get-Item -LiteralPath $path -Force
        $linkType = $item.PSObject.Properties['LinkType']
        if ($null -ne $linkType -and $linkType.Value -eq 'HardLink') { throw "$Kind has multiple hardlinks; refusing to modify another file through an alias." }
        # Open the existing file without truncation and deny all other handles.
        # Writing through this handle avoids ReplaceFile's delete/ACL-merge
        # permissions on network shares and creates no siblings in the hotfix.
        $stream = [IO.File]::Open($path, [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        Assert-NoPathLinks $path
        if (-not (Test-ScriptBytes $stream $bytes)) {
            $failure = [IO.IOException]::new("$Kind changed while preparing the update.")
            $failure.Data['SourceChanged'] = $true
            throw $failure
        }
        $recoveryRoot = Get-NormalPath $Audit.RecoveryDirectory
        Assert-ReportLocation $recoveryRoot
        if (Test-LocationInRoot $recoveryRoot $Audit.Root) { throw "The $Kind recovery directory must be outside the hotfix." }
        if (-not (Test-Path -LiteralPath $recoveryRoot -PathType Container)) {
            [void](New-Item -ItemType Directory -Path $recoveryRoot -Force)
        }
        Assert-ReportLocation $recoveryRoot
        $backup = Join-Path $recoveryRoot ($Kind + '-original-' + [guid]::NewGuid().ToString('N') + '.bak')
        Assert-ReportLocation $backup
        $recovery = [IO.File]::Open($backup, [IO.FileMode]::CreateNew, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
        $backupCreated = $true
        $recovery.Write($bytes, 0, $bytes.Length)
        $recovery.Flush($true)
        if (-not (Test-ScriptBytes $recovery $bytes)) { throw "The $Kind recovery copy could not be verified; no update was attempted." }
        $recovery.Dispose(); $recovery = $null
        $originalTime = $item.LastWriteTimeUtc
        try {
            $keepBackup = $true
            $writeState = 'Unverified'
            Write-ScriptBytes $stream $replacement
            if (-not (Test-ScriptBytes $stream $replacement)) { throw "$Kind update verification failed." }
            $writeState = 'Updated'
            $keepBackup = $false
        } catch {
            $writeFailure = $_.Exception.Message
            try {
                Write-ScriptBytes $stream $bytes
                if (-not (Test-ScriptBytes $stream $bytes)) { throw "Restored $Kind verification failed." }
                $writeState = 'Restored'
                $keepBackup = $false
            } catch {
                $failure = [IO.IOException]::new("$writeFailure Original restoration also failed: " + $_.Exception.Message +
                    ' Restore the original from the recovery copy outside the hotfix before retrying: ' + $backup)
                $failure.Data['ManualRecovery'] = $true
                throw $failure
            }
            # Close the exclusive handle before restoring the timestamp.
            $stream.Dispose(); $stream = $null
            [IO.File]::SetLastWriteTimeUtc($path, $originalTime)
            throw ($writeFailure + " The original $Kind was restored and verified.")
        }
    } catch {
        $_.Exception.Data['WriteState'] = $writeState
        throw
    } finally {
        if ($stream) { $stream.Dispose() }
        if ($recovery) { $recovery.Dispose() }
        if ($backupCreated -and -not $keepBackup) {
            try {
                Assert-ReportLocation $backup
                [IO.File]::Delete($backup)
            } catch {
                $failure = [IO.IOException]::new("Recovery copy cleanup failed outside the hotfix: $backup. " + $_.Exception.Message)
                $failure.Data['ManualRecovery'] = $true
                $failure.Data['WriteState'] = $writeState
                throw $failure
            }
        }
    }
}

function ConvertFrom-ScriptBytes([byte[]]$Bytes, [string]$Mode, [string]$Path, $Audit) {
    $codePage = @{ Auto = 65001; UTF8 = 65001; Default = [Text.Encoding]::Default.CodePage; Windows1252 = 1252; Unicode = 1200; BigEndianUnicode = 1201 }[$Mode]
    $offset = 0
    foreach ($bom in @(@('FF-FE-00-00', 12000, 4), @('00-00-FE-FF', 12001, 4),
        @('EF-BB-BF', 65001, 3), @('FF-FE', 1200, 2), @('FE-FF', 1201, 2))) {
        if ($bytes.Length -ge $bom[2] -and [BitConverter]::ToString($bytes, 0, $bom[2]) -eq $bom[0]) {
            $codePage = $bom[1]; $offset = $bom[2]; break
        }
    }
    $encoding = [Text.Encoding]::GetEncoding($codePage, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
    try { $text = $encoding.GetString($bytes, $offset, $bytes.Length - $offset) }
    catch {
        $decodeError = $_.Exception.GetBaseException()
        if ($decodeError -isnot [Text.DecoderFallbackException]) { throw }
        if ($offset -eq 0 -and $Mode -eq 'Auto') {
            $encoding = [Text.Encoding]::GetEncoding(1252, [Text.EncoderFallback]::ExceptionFallback, [Text.DecoderFallback]::ExceptionFallback)
            $text = $encoding.GetString($bytes, 0, $bytes.Length)
            if ($Audit -and -not $Audit.EncodingFallbacks.Contains($Path)) {
                $Audit.EncodingFallbacks[$Path] = 'Windows1252'
                Update-AuditProgress $Audit ('Reading as Windows1252 after invalid UTF-8: ' + $Path) -Force
            }
        } else {
            $message = 'Encoding error (' + $encoding.WebName + '): ' + $decodeError.Message
            if ($offset -eq 0 -and $codePage -eq 65001) {
                $message += ' If this is a legacy Windows ANSI script, rerun Hotfix-Checker.bat -ScriptEncoding Default; use -ScriptEncoding Windows1252 for a known Western Windows-1252 file. No encoding was guessed and no source was changed.'
            } else { $message += ' Check the file encoding; a Unicode BOM overrides -ScriptEncoding.' }
            throw $message
        }
    }
    if ($text.IndexOf([char]0) -ge 0) { throw 'Binary/NUL content is not a supported SQL*Plus text script.' }
    return [pscustomobject]@{ Text = $text; Encoding = $encoding; BomLength = $offset }
}

function ConvertTo-ScriptBytes($Source, [byte[]]$Original, [string]$Text) {
    $offset = $Source.BomLength
    # Legacy code pages can have multiple byte sequences for the same text.
    # Refuse a lossy round trip before opening either file for writing.
    if ($Source.Encoding.CodePage -notin @(65001, 1200, 1201, 12000, 12001)) {
        $stream = [IO.MemoryStream]::new($Original, $offset, $Original.Length - $offset, $false)
        try {
            if (-not (Test-ScriptBytes $stream ($Source.Encoding.GetBytes($Source.Text)))) {
                throw 'Cannot preserve the original bytes in this encoding.'
            }
        } finally { $stream.Dispose() }
    }
    $body = $Source.Encoding.GetBytes($Text)
    [byte[]]$result = New-Object byte[] ($offset + $body.Length)
    [Array]::Copy($Original, $result, $offset)
    [Array]::Copy($body, 0, $result, $offset, $body.Length)
    return ,$result
}

function Update-HotfixInstallerAttempt($Audit) {
    $path = Join-Path $Audit.Root 'v12hotfixinstall\v12hotfixinstall.pl'
    $Audit.InstallerNote = ''; $Audit.InstallerCanRetry = $true
    try {
        Assert-NoPathLinks $path
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { $Audit.InstallerStatus = 'Missing'; return }
        $bytes = Read-ScriptBytes $path
        $source = ConvertFrom-ScriptBytes $bytes 'Auto' $path $null
        $text = $source.Text
        $assignment = Get-InstallerHotfixAssignment $text
        $value = $assignment.Groups['value']; $quote = $assignment.Groups['quote'].Value
        $name = (Get-HotfixName $Audit.Root).Replace('\', '\\').Replace($quote, ('\' + $quote))
        if ($quote -eq '"') { $name = $name.Replace('$', '\$').Replace('@', '\@') }
        if ([string]::Equals($value.Value, $name, [StringComparison]::Ordinal)) { $Audit.InstallerStatus = 'AlreadyMatches'; return }
        $updated = $text.Substring(0, $value.Index) + $name + $text.Substring($value.Index + $value.Length)
        $replacement = ConvertTo-ScriptBytes $source $bytes $updated
        Write-ProtectedHotfixFile $Audit $path 'installer' $bytes $replacement
        $Audit.InstallerStatus = 'Updated'
        $Audit.InstallerNote = 'Installer updated: v12hotfixinstall\v12hotfixinstall.pl now uses hotfix "' + (Get-HotfixName $Audit.Root) + '".'
    } catch {
        $Audit.InstallerStatus = 'Failed'
        $Audit.InstallerNote = 'Installer update failed: ' + $_.Exception.Message
        $Audit.InstallerCanRetry = -not $_.Exception.Data.Contains('ManualRecovery')
        if ($_.Exception.Data['WriteState'] -in @($null, 'Original')) {
            $Audit.InstallerNote += ' No installer bytes were written. Check that the file is writable and close any editor, installer, or other process holding it open.'
        }
    }
}

function Get-BannerColumn([string]$Text) {
    if (-not $Text.Contains([char]9)) { return $Text.Length }
    $column = 0
    foreach ($c in $Text.ToCharArray()) {
        if ($c -eq "`t") { $column += 8 - ($column % 8) } else { $column++ }
    }
    return $column
}

function Get-BannerPrerequisite($Audit) {
    $path = Join-Path $Audit.Root 'v12hotfixinstall\v12hotfixinstall.pl'
    try {
        Assert-NoPathLinks $path
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { throw 'Installer file is missing.' }
        $source = ConvertFrom-ScriptBytes (Read-ScriptBytes $path) 'Auto' $path $null
        $assignment = Get-InstallerHotfixAssignment $source.Text -Prerequisite
        return $assignment.Groups['value'].Value.ToUpperInvariant()
    } catch {
        $Audit.PrerequisiteNote = 'Release banner prerequisite unchanged (v12hotfixinstall\v12hotfixinstall.pl): ' + $_.Exception.Message
    }
}

function Format-BannerRow([string]$Left, [string]$Message, [string]$Right, [int]$Column) {
    $gap = $Column - (Get-BannerColumn $Left) - $Message.Length
    $margin = [Math]::Min(2, [Math]::Max(0, $gap - 1))
    return $Left + (' ' * [Math]::Max(1, $gap - $margin)) + $Message + (' ' * $margin) + $Right
}

function Add-BannerEdits($Audit, [string]$Text, $Sites, [string]$Label, $Edits, $Changes) {
    if (-not $Sites.Banners.Count) { return }
    $required = Get-BannerPrerequisite $Audit
    foreach ($banner in $Sites.Banners) {
        $line = $banner.Match
        $frame = $line.Groups['frame'].Value
        $left = $frame + $line.Groups['release'].Value
        $edge = $line.Groups['edge'].Value
        $right = $line.Groups['right'].Value
        $column = Get-BannerColumn $line.Value.Substring(0, $line.Groups['right'].Index)
        if ($edge) {
            $newLine = Format-BannerRow $left $Label $right $column
            # If even a single separating space exhausts the padding, use
            # the resulting border position for both rows on this first pass.
            $column = Get-BannerColumn $newLine.Substring(0, $newLine.Length - $right.Length)
        } else {
            $newLine = $left + $line.Groups['gap'].Value + $Label + $line.Groups['pad'].Value
        }
        if ($newLine -cne $line.Value) {
            $Edits.Add(@{ Index = $banner.Index; Length = $line.Length; Value = $newLine })
            $Changes.Add("Release banner: $Label")
        }

        # Look through adjacent rows of the same box before using an empty
        # row or inserting one. Leave any intervening banner content in place.
        $end = $banner.Index + $line.Length
        $row = $null
        $next = [regex]::new('\G(?:\r\n?|\n)(?<line>(?<frame>[ \t]*PRO(?:M(?:P(?:T)?)?)?[ \t]+(?:--[ \t]*)?' +
            [regex]::Escape($edge) + ')(?<body>[^\r\n]*?)(?<right>' + [regex]::Escape($edge) + '[ \t]*))(?=\r|\n|\z)', 'IgnoreCase,CultureInvariant')
        for ($m = $next.Match($Text, $end); $m.Success; $m = $m.NextMatch()) {
            $body = $m.Groups['body'].Value.Trim()
            if ($body -match '^Based[ \t]+on[ \t]*/[ \t]*Requires\b') {
                $row = $m
                $Sites.Protected.Add(@{ Start = $m.Index; End = $m.Index + $m.Length })
                break
            }
            if (-not $edge -or $body -match '^(?:[=*#|-]+|CMiC[ \t]+Software[ \t]+Release\b)') { break }
            if ($m.Index -eq $end -and -not $body) { $row = $m }
        }
        if (-not $required) { continue }
        $message = "Based on/Requires $required"
        if ($row) {
            $frame = $row.Groups['frame'].Value
            $right = $row.Groups['right'].Value
        }
        if ($edge) {
            $messageRow = Format-BannerRow $frame $message $right $column
        } else { $messageRow = $frame + $message + $right }
        if ($row) {
            $old = $row.Groups['line']
            if ($old.Value -ceq $messageRow) { continue }
            $Edits.Add(@{ Index = $old.Index; Length = $old.Length; Value = $messageRow })
        } else {
            # Insert before the existing terminator, including at unterminated EOF.
            $nl = ([regex]'\G(?:\r\n?|\n)').Match($Text, $end).Value
            if (-not $nl) { $nl = [regex]::Match($Text, '\r\n?|\n').Value }
            if (-not $nl) { $nl = [Environment]::NewLine }
            $Edits.Add(@{ Index = $end; Length = 0; Value = $nl + $messageRow })
        }
        $Changes.Add("Release banner: $message")
    }
}

function Get-MasterEditSites([string]$Text, [string]$Prefix) {
    # Keep character offsets while hiding comments, literals and SQL*Plus commands.
    # A marker for each ordinary string lets the SET parser retrieve its exact span.
    $sql = [Text.StringBuilder]::new($Text.Length)
    $cursor = 0
    $strings = @{}
    $banners = [Collections.Generic.List[object]]::new()
    $spools = [Collections.Generic.List[object]]::new()
    $protected = [Collections.Generic.List[object]]::new()
    $bannerLine = [regex]::new(('\A(?<frame>[ \t]*PRO(?:M(?:P(?:T)?)?)?(?>[ \t]+)(?:--(?>[ \t]*))?(?<edge>==|\*|\||#|))' +
        '(?<release>[ \t]*CMiC[ \t]+Software[ \t]+Release[ \t]+V[0-9]+(?:-[0-9A-Z]+)+(?=[ \t]))?' +
        '(?<gap>[ \t]*)(?:(?<code>[A-Z0-9-]+)[ \t]+(?:\k<code>[ \t]+)*)?UIG[ \t]+HOT[ \t]+FIX[ \t]+' +
        $script:HotfixBuildPattern + '(?<pad>(?>[ \t]*))(?<right>\k<edge>[ \t]*)\z'), 'IgnoreCase,CultureInvariant')
    $spoolOperand = [regex]'(?i)\A[ \t]*SPO(?:O(?:L)?)?[ \t]+(?:"(?<path>(?:[^"]|"")*)"|''(?<path>(?:[^'']|'''')*)''|(?<path>[^ \t"''][^ \t]*?))(?=;?(?:[ \t]|\z))'
    $spoolLog = [regex]::new(('(?:\A(?:[A-Z]:)?|[\\/])' + [regex]::Escape($Prefix) +
        '(?<build>' + $script:HotfixBuildPattern + ')\.txt\z'), 'IgnoreCase,CultureInvariant')
    $commands = $script:FreeTextCommands + '|STA(?:R(?:T)?)?|CONN(?:ECT)?|EXEC(?:UTE)?(?![ \t]+IMMEDIATE\b)|HOST|WHENEVER|SHOW|SET[ \t]+(?:SQLPROMPT|PAUSE)'
    $commandLine = '(?:(?<![^\r\n])|(?<=\*/))[ \t]*(?:(?:' + $commands + ')(?=[ \t]|\r|\n|\z)|@@?|!)[^\r\n]*'
    $lex = [regex]('(?i)' + $commandLine + '|--[^\r\n]*|/\*|(?<![\w$#])n?q''(?<delimiter>[^\s''])|[''"]')
    for ($m = $lex.Match($Text); $m.Success; $m = $lex.Match($Text, $end)) {
        $start = $m.Index
        $end = $start + $m.Length
        $marker = ' '
        if ($m.Value -eq '/*') {
            $close = $Text.IndexOf('*/', $end, [StringComparison]::Ordinal)
            if ($close -lt 0) { throw 'Unterminated SQL block comment.' }
            $end = $close + 2
        } elseif ($m.Groups['delimiter'].Success) {
            $delimiter = $m.Groups['delimiter'].Value
            $pairs = @{ '[' = ']'; '{' = '}'; '(' = ')'; '<' = '>' }
            if ($pairs.ContainsKey($delimiter)) { $delimiter = $pairs[$delimiter] }
            $close = $Text.IndexOf($delimiter + "'", $end, [StringComparison]::Ordinal)
            if ($close -lt 0) { throw 'Unterminated Oracle alternative quote.' }
            $end = $close + 2
            $marker = '?'
        } elseif ($m.Value -in @("'", '"')) {
            do {
                $close = $Text.IndexOf($m.Value, $end, [StringComparison]::Ordinal)
                if ($close -lt 0) { throw 'Unterminated SQL literal or quoted identifier.' }
                $end = $close + 1
                if ($end -eq $Text.Length -or $Text[$end] -cne $m.Value) { break }
                $end++ # doubled quote
            } while ($true)
            $marker = '?'
            if ($m.Value -eq "'") { $strings[$start] = $end - $start }
            else {
                # Preserve only the quoted identifiers relevant to this UPDATE.
                $name = $Text.Substring($start + 1, $end - $start - 2)
                if ($name -cin @('DA', 'SYSOPT', 'SYS_CUSTOM_HOTFIX_CODE')) { $marker = $name }
            }
        } elseif ($m.Value -match '^[ \t]*PRO(?:M(?:P(?:T)?)?)?\b') {
            $banner = $bannerLine.Match($m.Value)
            if ($banner.Success) {
                $protected.Add(@{ Start = $start; End = $end })
                $banners.Add(@{ Index = $start; Match = $banner })
            }
        } else {
            $path = $spoolOperand.Match($m.Value).Groups['path']
            if ($path.Success) {
                $oldBuild = $spoolLog.Match($path.Value).Groups['build']
                if ($oldBuild.Success) {
                    $pathStart = $start + $path.Index
                    $protected.Add(@{ Start = $pathStart; End = $pathStart + $path.Length })
                    $spools.Add(@{ BuildIndex = $pathStart + $oldBuild.Index; OldBuild = $oldBuild.Value })
                }
            }
        }
        [void]$sql.Append($Text, $cursor, $start - $cursor).Append($marker).Append([char]32, $end - $start - $marker.Length)
        $cursor = $end
    }

    $masked = $sql.Append($Text, $cursor, $Text.Length - $cursor).ToString()
    $updates = [regex]'(?i)(?<![\w$#.])UPDATE\s+da\s*\.\s*sysopt\s+(?:[a-z][\w$#]*\s+)?SET(?![\w$#])'
    $separators = [regex]'(?i)[(),;]|(?<![\w$#])(?:WHERE|RETURNING|RETURN|LOG\s+ERRORS)(?![\w$#])|(?<![^\r\n])[ \t]*/[ \t]*(?=[\r\n]|\z)|\z'
    $assignment = $null
    foreach ($update in $updates.Matches($masked)) {
        $itemStart = $update.Index + $update.Length
        $depth = 0
        for ($sep = $separators.Match($masked, $itemStart); $sep.Success; $sep = $sep.NextMatch()) {
            if ($sep.Value -eq '(') { $depth++; continue }
            if ($sep.Value -eq ')') {
                $depth--
                if ($depth -lt 0) { throw 'Unbalanced UPDATE da.sysopt SET list.' }
                continue
            }
            if ($depth -and $sep.Value -notin @(';','')) { continue }
            if ($depth) { throw 'Unbalanced UPDATE da.sysopt SET list.' }
            $item = $masked.Substring($itemStart, $sep.Index - $itemStart)
            $lhs = ($item -split '=', 2)[0]
            if ($lhs -match '(?i)(?<![\w$#])SYS_CUSTOM_HOTFIX_CODE(?![\w$#])') {
                $literal = [regex]::Match($item, '(?i)^\s*SYS_CUSTOM_HOTFIX_CODE\s*=\s*(?<literal>\?)\s*$')
                $index = $itemStart + $literal.Groups['literal'].Index
                if (-not $literal.Success -or -not $strings.ContainsKey($index)) {
                    throw 'Expected a single quoted literal assigned to SYS_CUSTOM_HOTFIX_CODE.'
                }
                if ($assignment) { throw 'Multiple active SYS_CUSTOM_HOTFIX_CODE assignments in UPDATE da.sysopt.' }
                $assignment = @{ Index = $index + 1; Length = $strings[$index] - 2 }
            }
            if ($sep.Value -ne ',') { break }
            $itemStart = $sep.Index + 1
        }
    }
    if (-not $assignment) { throw 'Missing active SYS_CUSTOM_HOTFIX_CODE literal assignment in UPDATE da.sysopt SET.' }
    return @{ Assignment = $assignment; Banners = $banners; Spools = $spools; Protected = $protected }
}

function Update-MasterHotfixId($Audit) {
    $target = Get-HotfixName $Audit.Root
    $count = 0
    $bannerChanges = [Collections.Generic.List[string]]::new()
    $assignmentChanged = $false
    try {
        $identity = [regex]::Match($target, ('\A(?<prefix>V[0-9]+-(?:[0-9][a-z0-9]*-)+HF-(?<customer>[a-z0-9]+(?:-[a-z0-9]+)*)-)' +
            '(?<build>' + $script:HotfixBuildPattern + ')\z'), 'IgnoreCase,CultureInvariant')
        if (-not $identity.Success) { throw 'Cannot identify the final hotfix build in the folder name.' }
        if (-not (Test-SamePath ([IO.Path]::GetFileNameWithoutExtension($Audit.Master)) $target)) {
            throw 'Selected master filename does not match the hotfix folder name.'
        }
        $build = $identity.Groups['build'].Value
        $prefix = $identity.Groups['prefix'].Value
        $customer = $identity.Groups['customer'].Value
        $bytes = Read-ScriptBytes $Audit.Master
        $source = ConvertFrom-ScriptBytes $bytes $ScriptEncoding $Audit.Master $null
        $sites = Get-MasterEditSites $source.Text $prefix
        $assignment = $sites.Assignment
        $assignmentChanged = $source.Text.Substring($assignment.Index, $assignment.Length) -cne $target
        $edits = [Collections.Generic.List[object]]::new()
        if ($assignmentChanged) {
            $assignment.Value = $target
            $edits.Add($assignment)
        }
        Add-BannerEdits $Audit $source.Text $sites "$customer UIG HOT FIX $build" $edits $bannerChanges
        foreach ($spool in $sites.Spools) {
            if ($spool.OldBuild -ceq $build) { continue }
            $edits.Add(@{ Index = $spool.BuildIndex; Length = $spool.OldBuild.Length; Value = $build })
            $count++
        }
        $ids = [regex]::new(('(?<![\w$#-])' + [regex]::Escape($prefix) + $script:HotfixBuildPattern + '(?![\w$#-])'), 'IgnoreCase,CultureInvariant')
        # SPOOL paths and release banner rows have their own rules. Walk these
        # spans once in source order, including paths whose builds already match.
        $protected = @($sites.Protected | Sort-Object { $_.Start })
        $index = 0
        foreach ($id in $ids.Matches($source.Text)) {
            if ($id.Value -ceq $target) { continue }
            while ($index -lt $protected.Count -and $id.Index -ge $protected[$index].End) { $index++ }
            if ($index -lt $protected.Count -and $id.Index -ge $protected[$index].Start) { continue }
            $count++
            # Count a stale ID within the assignment once, but apply only the whole-value edit.
            if ($id.Index -ge $assignment.Index -and $id.Index -lt ($assignment.Index + $assignment.Length)) { continue }
            $edits.Add(@{ Index = $id.Index; Length = $id.Length; Value = $target })
        }
        if ($edits.Count) {
            $result = [Text.StringBuilder]::new()
            $cursor = 0
            foreach ($edit in ($edits | Sort-Object { $_.Index })) {
                [void]$result.Append($source.Text, $cursor, $edit.Index - $cursor).Append($edit.Value)
                $cursor = $edit.Index + $edit.Length
            }
            [void]$result.Append($source.Text, $cursor, $source.Text.Length - $cursor)
            $replacement = ConvertTo-ScriptBytes $source $bytes $result.ToString()
            Write-ProtectedHotfixFile $Audit $Audit.Master 'master' $bytes $replacement
        }
    } catch {
        $Audit.MasterCorrectionFailed = $true
        $Audit.MasterWriteUnverified = $_.Exception.Data['WriteState'] -eq 'Unverified'
        $Audit.MasterCorrectionNote = 'Master SQL: ' + $_.Exception.Message
        if ($_.Exception.Data['WriteState'] -ne 'Updated') { return }
    }
    if ($count) {
        $unit = if ($count -eq 1) { 'reference' } else { 'references' }
        $Audit.MasterChanges.Add("Master SQL: updated $count hotfix ID $unit")
    }
    $Audit.MasterChanges.AddRange($bannerChanges)
    if ($assignmentChanged) { $Audit.MasterChanges.Add("SYS_CUSTOM_HOTFIX_CODE: set to $target") }
}

function Read-JiraBuildNumber($Audit) {
    Write-Console ('Hotfix: ' + (Get-HotfixName $Audit.Root))
    Write-Console $script:JiraMissingMessage 'Yellow'
    while ($true) {
        Write-Console 'Enter the JIRA build number (e.g. 12312 or BUILD-12312), or press Enter to skip:'
        $answer = Read-Host
        if ([string]::IsNullOrWhiteSpace($answer)) { return }
        if ($answer.Trim() -imatch '\A(?:BUILD-)?([0-9]+)\z') { return ('BUILD-' + $Matches[1]) }
        Write-Console 'Use digits alone or BUILD- followed by digits.'
    }
}

function Update-MasterJiraCase($Audit) {
    $answer = ''
    $prompted = $false
    $attempt = 0
    try {
        while ($true) {
            $snapshot = @{ SpoolLine = -1; LegacyLine = -1 }
            $parsed = Read-Script $Audit.Master $Audit $snapshot
            $Audit.Cache[$Audit.Master] = $parsed
            $Audit.JiraFinding = ''
            if (-not $parsed.ReadSucceeded) { return }
            if ($snapshot.Missing) {
                if ($snapshot.SpoolLine -lt 0) { $Audit.JiraFinding = $script:JiraNoSpoolMessage; return }
                $Audit.JiraFinding = $script:JiraMissingMessage
                if (-not $Audit.Interactive) { return }
                if (-not $prompted) {
                    $prompted = $true
                    $answer = Read-JiraBuildNumber $Audit
                    continue # Recheck the file and insertion point after waiting for input.
                }
                if (-not $answer) { return }
                $jiraId = $answer
                $change = "Inserted JIRA hotfix case $jiraId before the last SPOOL OFF"
            } else {
                if ($snapshot.SpoolLine -lt 0 -or $snapshot.LegacyLine -le $snapshot.SpoolLine) { return }
                $jiraId = $snapshot.LegacyId
                $change = "Moved existing JIRA hotfix case $jiraId before the last SPOOL OFF"
            }

            # Even indexes are physical lines; odd indexes are their original terminators.
            $parts = [regex]::Split($snapshot.Source.Text, '(\r\n|[\r\n])')
            $at = 2 * $snapshot.SpoolLine
            $newline = if ($at + 1 -lt $parts.Length) { $parts[$at + 1] }
                elseif ($at -gt 0) { $parts[$at - 1] } else { [Environment]::NewLine }
            if ($snapshot.LegacyLine -ge 0) {
                $old = 2 * $snapshot.LegacyLine
                $parts[$old] = ''
                # An unterminated EOF marker owns the separator the old writer inserted before it.
                if ($old + 1 -lt $parts.Length) { $parts[$old + 1] = '' } else { $parts[$old - 1] = '' }
            }
            $parts[$at] = "PROMPT JIRA HOTFIX CASE is $jiraId" + $newline + $parts[$at]
            $replacement = ConvertTo-ScriptBytes $snapshot.Source $snapshot.Bytes ($parts -join '')
            $Audit.Cache.Remove($Audit.Master) # Reparse persisted content and its source line numbers.
            $attempt++
            try {
                Write-ProtectedHotfixFile $Audit $Audit.Master 'master' $snapshot.Bytes $replacement
                break
            } catch {
                if ($_.Exception.Data['SourceChanged'] -and $attempt -lt 3) { continue }
                throw
            }
        }
    } catch {
        Add-Issue $Audit ('JIRA hotfix case: ' + $_.Exception.Message) $Audit.Master
        if ($_.Exception.Data['WriteState'] -ne 'Updated') { return }
    }
    $Audit.JiraFinding = ''
    $Audit.MasterChanges.Add($change)
}

function Update-HotfixInstaller($Audit) {
    do {
        Update-HotfixInstallerAttempt $Audit
        if ($Audit.InstallerStatus -ne 'Failed' -or -not $Audit.Interactive -or -not $Audit.InstallerCanRetry) { break }
        Write-Console $Audit.InstallerNote
        Write-Console ('Installer: ' + (Join-Path $Audit.Root 'v12hotfixinstall\v12hotfixinstall.pl'))
        while ($true) {
            Write-Console 'Retry only the installer update step? (Y/N)'
            $answer = Read-Host 'Y/N'
            # Redirected/closed input must not cause an endless prompt loop.
            if ($null -eq $answer) { $answer = 'N' }
            $answer = $answer.Trim()
            if ($answer -imatch '^(Y|YES|N|NO)$') { break }
            if ([Console]::IsInputRedirected -and $answer -eq '') { $answer = 'N'; break }
            Write-Console 'Please enter Y or N.'
        }
    } while ($answer -imatch '^(Y|YES)$')
    if ($Audit.InstallerStatus -eq 'Failed') {
        Add-Issue $Audit $Audit.InstallerNote (Join-Path $Audit.Root 'v12hotfixinstall\v12hotfixinstall.pl')
    }
}

function Rename-HotfixScripts($Audit) {
    $sqlRoot = Join-Path $Audit.Root 'sql'
    try {
        Assert-NoPathLinks $sqlRoot
        if (-not (Test-Path -LiteralPath $sqlRoot -PathType Container)) { return }
        $files = @(Get-ChildItem -LiteralPath $sqlRoot -File -Force -ErrorAction Stop)
        $hotfixName = Get-HotfixName $Audit.Root
        foreach ($suffix in @('aftercopy.perl', 'beforecopy.perl', 'beforedeploy.perl', 'last.perl', 'undeploy')) {
            try {
                $pattern = '^V12-[^.]+\.' + [regex]::Escape($suffix) + '$'
                $candidates = @($files | Where-Object { $_.Name -imatch $pattern })
                if (-not $candidates.Count) { continue }
                $destinationName = $hotfixName + '.' + $suffix
                if ($candidates.Count -gt 1) {
                    throw ('Multiple matching files would map to ' + $destinationName + ': ' + (($candidates | ForEach-Object { $_.Name }) -join ', '))
                }
                $file = $candidates[0]
                if ([string]::Equals($file.Name, $destinationName, [StringComparison]::Ordinal)) { continue }
                $destination = Get-NormalPath $destinationName $sqlRoot
                if (-not (Test-SamePath ([IO.Path]::GetDirectoryName($file.FullName)) $sqlRoot) -or
                    -not (Test-SamePath ([IO.Path]::GetDirectoryName($destination)) $sqlRoot)) { throw 'Rename must stay directly inside the hotfix sql folder.' }
                Assert-NoPathLinks $file.FullName
                Assert-NoPathLinks $destination
                # Windows treats case-only destinations as the same file.
                if ((Test-Path -LiteralPath $destination) -and -not (Test-SamePath $file.FullName $destination)) {
                    throw ('Destination already exists: ' + $destinationName)
                }
                Rename-Item -LiteralPath $file.FullName -NewName $destinationName -ErrorAction Stop
                [void]$Audit.ScriptRenameNotes.Add('Script renamed: sql\' + $file.Name + ' -> sql\' + $destinationName)
            } catch {
                $message = 'Script rename failed (' + $suffix + '): ' + $_.Exception.Message
                [void]$Audit.ScriptRenameNotes.Add($message)
                Add-Issue $Audit $message $sqlRoot
            }
        }
    } catch {
        $message = 'Script renaming failed: ' + $_.Exception.Message
        [void]$Audit.ScriptRenameNotes.Add($message)
        Add-Issue $Audit $message $sqlRoot
    }
}

function Rename-HotfixDocumentation($Audit) {
    $folder = Join-Path $Audit.Root 'documentation'
    try {
        Assert-NoPathLinks $folder
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) { return }
        $documents = @(Get-ChildItem -LiteralPath $folder -File -Force -ErrorAction Stop |
            Where-Object { $_.Extension -ieq '.docx' -and -not $_.Name.StartsWith('~$', [StringComparison]::Ordinal) -and
                -not [string]::Equals($_.Name, 'Hotfix Installation Instructions for V12C.docx', [StringComparison]::OrdinalIgnoreCase) -and
                -not [string]::Equals($_.Name, 'Hotfix Installation Instructions for Nexus.docx', [StringComparison]::OrdinalIgnoreCase) })
        if (-not $documents.Count) { return }
        if ($documents.Count -gt 1) { throw ('Multiple DOCX files found; cannot choose which to rename: ' + (($documents | ForEach-Object { $_.Name }) -join ', ')) }
        $file = $documents[0]
        $destinationName = (Get-HotfixName $Audit.Root) + '.docx'
        if ([string]::Equals($file.Name, $destinationName, [StringComparison]::Ordinal)) { return }
        $destination = Get-NormalPath $destinationName $folder
        if (-not (Test-SamePath ([IO.Path]::GetDirectoryName($file.FullName)) $folder) -or
            -not (Test-SamePath ([IO.Path]::GetDirectoryName($destination)) $folder)) { throw 'Rename must stay directly inside the hotfix documentation folder.' }
        Assert-NoPathLinks $file.FullName
        Assert-NoPathLinks $destination
        if ((Test-Path -LiteralPath $destination) -and -not (Test-SamePath $file.FullName $destination)) { throw ('Destination already exists: ' + $destinationName) }
        Rename-Item -LiteralPath $file.FullName -NewName $destinationName -ErrorAction Stop
        $Audit.DocumentationNote = 'Documentation renamed: documentation\' + $file.Name + ' -> documentation\' + $destinationName
    } catch {
        $Audit.DocumentationNote = 'Documentation rename failed: ' + $_.Exception.Message
        Add-Issue $Audit $Audit.DocumentationNote $folder
    }
}

function Get-NormalPath([string]$Path, [string]$Base = (Get-Location).ProviderPath) {
    if ([string]::IsNullOrWhiteSpace($Path)) { throw 'An empty path is not valid.' }
    $p = $Path.Trim().Trim('"').Replace('/', '\')
    if ($p -match '^\\\\[?.]\\|^\\\?\?\\|[\x00-\x1F]') { throw 'Device namespaces and control characters are not supported in paths.' }
    if ($p -match '^[A-Za-z]:[^\\]' -or $p -match '^[A-Za-z]:$') {
        throw "Drive-relative paths are not supported: $p. Use a full path."
    }
    if (-not [IO.Path]::IsPathRooted($p)) { $p = [IO.Path]::Combine($Base, $p) }
    $p = [IO.Path]::GetFullPath($p)
    # .NET Framework can turn NUL.sql and similar DOS names into device paths.
    if ($p -match '^\\\\[?.]\\|^\\\?\?\\') { throw 'Reserved Windows device names and namespaces are not supported in paths.' }
    $root = [IO.Path]::GetPathRoot($p)
    if (($p -replace '^[A-Za-z]:', '') -match ':') { throw 'Alternate data streams are not supported in paths.' }
    foreach ($part in ($p.Substring($root.Length) -split '\\')) {
        if ($part.TrimEnd(' ', '.') -match '^(?i:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|CLOCK\$|COM[1-9\u00B9\u00B2\u00B3]|LPT[1-9\u00B9\u00B2\u00B3])(?:\.|$)') { throw 'Reserved Windows device names are not supported in paths.' }
    }
    if ($p.Length -gt $root.Length) { $p = $p.TrimEnd('\') }
    return $p
}

function Test-InRoot([string]$Path, [string]$Root) {
    return ($Path.Equals($Root, [StringComparison]::OrdinalIgnoreCase) -or
        $Path.StartsWith($Root.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase))
}

function Get-RelativePath([string]$Path, [string]$Root) {
    if ($Path.Equals($Root, [StringComparison]::OrdinalIgnoreCase)) { return '.' }
    return $Path.Substring($Root.TrimEnd('\').Length + 1)
}

function Test-PathLink($Item) {
    # LinkType/Target are lazy provider properties and can query remote servers.
    # Ordinary files, including hardlinks, cannot redirect directory traversal.
    if (($Item.Attributes -band [IO.FileAttributes]::ReparsePoint) -eq 0) { return $false }
    # OneDrive cloud placeholders also have ReparsePoint; they are not junctions.
    $link = $Item.PSObject.Properties['LinkType']
    $target = $Item.PSObject.Properties['Target']
    if ($null -ne $link -and $link.Value -eq 'HardLink') { return $false }
    return (($null -ne $link -and -not [string]::IsNullOrEmpty([string]$link.Value)) -or
        ($null -ne $target -and @($target.Value | Where-Object { $_ }).Count -gt 0))
}

function Assert-NoPathLinks([string]$Path) {
    $cursor = $Path
    $volumeRoot = [IO.Path]::GetPathRoot($Path).TrimEnd('\')
    while ($cursor) {
        if (Test-Path -LiteralPath $cursor) {
            $item = Get-Item -LiteralPath $cursor -Force
            if (Test-PathLink $item) { throw "Symbolic link or junction in path: $cursor" }
        }
        if ($cursor.TrimEnd('\') -ieq $volumeRoot) { break }
        $parent = [IO.Path]::GetDirectoryName($cursor.TrimEnd('\'))
        if ($parent -eq $cursor) { break }
        $cursor = $parent
    }
}

function Add-Issue($Audit, [string]$Message, [string]$Source = '', [int]$Line = 0, [string]$Text = '') {
    [void]$Audit.Issues.Add([pscustomobject]@{
        SourceFile = $Source; LineNumber = $Line; Message = $Message; SourceText = $Text
    })
}

function Get-Inventory($Audit) {
    $complete = $true
    $pending = New-Object 'System.Collections.Generic.Stack[string]'
    $pending.Push($Audit.Root)
    while ($pending.Count -gt 0) {
        $directory = $pending.Pop()
        Update-AuditProgress $Audit ('Scanning folder: ' + $directory + ' (' + $Audit.Files.Count + ' files found)')
        # Keep partial results if a directory emits a read error.
        $readErrors = @()
        $items = @(Get-ChildItem -LiteralPath $directory -Force -ErrorAction SilentlyContinue -ErrorVariable readErrors)
        foreach ($e in $readErrors) { $complete = $false; Add-Issue $Audit "Directory read error: $e" $directory }
        foreach ($item in $items) {
            if ($Audit.Files.Count % 250 -eq 0) { Update-AuditProgress $Audit ('Indexing hotfix files: ' + $Audit.Files.Count + ' found') }
            $isLink = Test-PathLink $item
            if ($item.PSIsContainer) {
                if ($isLink) { $complete = $false; Add-Issue $Audit 'Directory link skipped; inventory is incomplete.' $item.FullName }
                else { $pending.Push($item.FullName) }
            } else {
                $length = $null
                if (-not $isLink) {
                    try { $length = $item.Length }
                    catch { $complete = $false; Add-Issue $Audit ('File size could not be read: ' + $_.Exception.Message) $item.FullName }
                }
                $file = [pscustomobject]@{
                    FullPath = $item.FullName; RelativePath = (Get-RelativePath $item.FullName $Audit.Root)
                    Name = $item.Name; Extension = $item.Extension.ToLowerInvariant()
                    # Control files are exempt only from uncalled-file coverage.
                    Excluded = ($script:ExcludedExtensions -contains $item.Extension -or $item.Extension -eq '.ctl')
                    ExcludedFromCoverageByName = (Test-CoverageExemptName $item.Name)
                    IsLink = $isLink; Length = $length
                }
                [void]$Audit.Files.Add($file)
                $Audit.ByPath[$file.FullPath] = $file
                if (-not $Audit.ByName.ContainsKey($file.Name)) {
                    $Audit.ByName[$file.Name] = New-Object System.Collections.ArrayList
                }
                [void]$Audit.ByName[$file.Name].Add($file)
                if ($isLink) { $complete = $false; Add-Issue $Audit 'File link inventoried but not followed or matched.' $item.FullName }
            }
        }
    }
    $Audit.InventoryComplete = $complete
}

function Get-CodeLine([string]$Line, $State) {
    # A small lexer: comments only outside quotes, doubled quote escapes, and
    # Oracle q'[...]' (including multiline literals). Keep path quotes intact.
    $startedInLiteral = ($State.Quote -ne '' -or $State.AlternateEnd -ne '')
    # Most ordinary SQL/call lines need no character-by-character lexing.
    # Stateful literals and any quote/comment markers still use the full lexer.
    if (-not $State.Block -and -not $startedInLiteral -and $Line -notmatch '[''"]|--|/\*') {
        $text = if ($Line -match $script:FreeTextCommandPattern) { '' } else { $Line }
        return [pscustomobject]@{ Text = $text; StartedInLiteral = $false }
    }
    $out = New-Object Text.StringBuilder
    $hasToken = $startedInLiteral
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $c = $Line[$i]
        $next = if ($i + 1 -lt $Line.Length) { [string]$Line[$i + 1] } else { '' }
        if ($State.Block) {
            if ($c -eq '*' -and $next -eq '/') { $State.Block = $false; $i++; [void]$out.Append('  ') }
            else { [void]$out.Append(' ') }
            continue
        }
        if ($State.AlternateEnd -ne '') {
            [void]$out.Append($c)
            if ([string]$c -eq $State.AlternateEnd -and $next -eq "'") {
                [void]$out.Append($next); $i++; $State.AlternateEnd = ''
            }
            continue
        }
        if ($State.Quote -ne '') {
            [void]$out.Append($c)
            if ([string]$c -eq $State.Quote) {
                if ($next -eq $State.Quote) { [void]$out.Append($next); $i++ }
                else { $State.Quote = '' }
            }
            continue
        }
        if ($c -eq '-' -and $next -eq '-') { break }
        if ($c -eq '/' -and $next -eq '*') { $State.Block = $true; $State.BlockLine = [int]$State['Line']; [void]$out.Append('  '); $i++; continue }
        if (-not $hasToken -and -not [char]::IsWhiteSpace($c)) {
            $rest = $Line.Substring($i)
            # These SQL*Plus commands contain free text, not SQL string literals.
            if ($rest -match $script:FreeTextCommandPattern) {
                return [pscustomobject]@{ Text = ''; StartedInLiteral = $startedInLiteral }
            }
            # Shell arguments can contain quotes and comment markers unrelated to SQL.
            if ($rest -match $script:ExternalCommandPattern) {
                return [pscustomobject]@{ Text = $rest; StartedInLiteral = $false }
            }
            # SQL*Plus control-command arguments are not multiline SQL literals.
            # Keep SET text for settings analysis without letting prompt/password
            # punctuation consume subsequent START lines.
            if ($rest -match '^(?i:SET)\s+(?i:SQLP(?:R(?:O(?:M(?:P(?:T)?)?)?)?)?|PAU(?:S(?:E)?)?)(?:\s|$)|^(?i:CONN(?:E(?:C(?:T)?)?)?)\s+(?![Bb][Yy](?:\s|$))|^(?i:SHO(?:W)?|WHENEVER|CL(?:E(?:A(?:R)?)?)?|PRI(?:N(?:T)?)?|PASSW(?:O(?:R(?:D)?)?)?|HELP)(?:\s|$)') {
                return [pscustomobject]@{ Text = $out.ToString() + $rest; StartedInLiteral = $startedInLiteral }
            }
            $hasToken = $true
        }
        if (($c -eq 'q' -or $c -eq 'Q') -and $next -eq "'" -and $i + 2 -lt $Line.Length) {
            $delimiter = [string]$Line[$i + 2]
            $pairs = @{ '[' = ']'; '(' = ')'; '{' = '}'; '<' = '>' }
            $State.AlternateEnd = if ($pairs.ContainsKey($delimiter)) { $pairs[$delimiter] } else { $delimiter }
            $State.AlternateLine = [int]$State['Line']
            [void]$out.Append($Line.Substring($i, 3)); $i += 2; continue
        }
        if ($c -eq "'" -or $c -eq '"') { $State.Quote = [string]$c; $State.QuoteLine = [int]$State['Line'] }
        [void]$out.Append($c)
    }
    return [pscustomobject]@{ Text = $out.ToString(); StartedInLiteral = $startedInLiteral }
}

function Read-Target([string]$Operand) {
    $s = $Operand.Trim()
    if (-not $s) { return @{ Target = ''; Arguments = ''; Error = 'Call has no target.' } }
    $target = New-Object Text.StringBuilder
    $i = 0
    if ($s[0] -eq '"' -or $s[0] -eq "'") {
        $quote = $s[0]; $i = 1; $closed = $false
        while ($i -lt $s.Length) {
            if ($s[$i] -eq $quote) {
                if ($i + 1 -lt $s.Length -and $s[$i + 1] -eq $quote) {
                    [void]$target.Append($quote); $i += 2; continue
                }
                $i++; $closed = $true; break
            }
            [void]$target.Append($s[$i]); $i++
        }
        if (-not $closed) { return @{ Target = $target.ToString(); Arguments = ''; Error = 'Unclosed quoted target.' } }
        if ($i -lt $s.Length -and -not [char]::IsWhiteSpace($s[$i]) -and $s[$i] -ne ';') {
            return @{ Target = $target.ToString(); Arguments = $s.Substring($i); Error = 'Constructed target after a quoted path.' }
        }
    } else {
        while ($i -lt $s.Length -and -not [char]::IsWhiteSpace($s[$i])) {
            [void]$target.Append($s[$i]); $i++
        }
    }
    # Default SQLTERMINATOR: remove one trailing semicolon, without damaging a
    # semicolon inside a quoted filename. Non-default terminators are manual review.
    $t = $target.ToString()
    if ($s[0] -ne '"' -and $s[0] -ne "'" -and $t.EndsWith(';')) { $t = $t.Substring(0, $t.Length - 1) }
    $argsText = $s.Substring($i).Trim()
    if ($argsText -eq ';') { $argsText = '' }
    if ($argsText -match '^(?:\|\||\+)') {
        return @{ Target = $t; Arguments = $argsText; Error = 'Possible concatenated filename expression; manual review required.' }
    }
    return @{ Target = $t; Arguments = $argsText; Error = '' }
}

function Read-Script([string]$Path, $Audit = $null, [hashtable]$MasterSnapshot = $null) {
    $calls = New-Object System.Collections.ArrayList
    $issues = New-Object System.Collections.ArrayList
    $suffixUnknown = $false; $syntaxUnknown = $false; $readSucceeded = $false; $errorLine = 0
    $state = @{ Block = $false; Quote = ''; AlternateEnd = ''; Line = 0; BlockLine = 0; QuoteLine = 0; AlternateLine = 0 }
    try {
        Update-AuditProgress $Audit ('Reading script: ' + $Path)
        # Decode the complete byte array: .NET Framework StreamReader can drop
        # an incomplete UTF-8 sequence at EOF without flushing its decoder.
        $bytes = Read-ScriptBytes $Path
        $source = ConvertFrom-ScriptBytes $bytes $ScriptEncoding $Path $Audit
        $text = $source.Text
        $lines = [regex]::Split($text, '\r\n|\n|\r')
        $legacyCandidate = -1
        if ($null -ne $MasterSnapshot) {
            $MasterSnapshot.Bytes = $bytes
            $MasterSnapshot.Source = $source
            $marker = $script:JiraCaseMarker.Match($text)
            $MasterSnapshot.Missing = -not $marker.Success
            if ($marker.Success -and -not $marker.NextMatch().Success) {
                $last = $lines.Length - 1
                while ([string]::IsNullOrWhiteSpace($lines[$last])) { $last-- }
                if ($lines[$last] -cmatch '\APROMPT JIRA HOTFIX CASE is (BUILD-[0-9]+)\z') {
                    $legacyCandidate = $last
                    $MasterSnapshot.LegacyId = $Matches[1]
                }
            }
        }
        $readSucceeded = $true
        for ($n = 0; $n -lt $lines.Length; $n++) {
            if ($n % 256 -eq 0) { Update-AuditProgress $Audit ('Parsing ' + [IO.Path]::GetFileName($Path) + ': line ' + ($n + 1) + ' of ' + $lines.Length) }
            $state.Line = $n + 1
            # SPOOL and PROMPT are free-text commands, discarded by Get-CodeLine.
            # Recognize physical command lines only when the lexer starts in ordinary code.
            if ($null -ne $MasterSnapshot -and -not $state.Block -and -not $state.Quote -and -not $state.AlternateEnd) {
                if ($lines[$n] -match '\A[ \t]*SPOOL[ \t]+OFF[ \t]*;?[ \t]*(?:/\*(?:[^*]|\*(?!/))*\*/[ \t]*)*(?:--.*)?\z') {
                    $MasterSnapshot.SpoolLine = $n
                }
                if ($n -eq $legacyCandidate) { $MasterSnapshot.LegacyLine = $n }
            }
            $code = Get-CodeLine $lines[$n] $state
            if ($code.StartedInLiteral) { continue }
            $line = $code.Text.Trim()
            if (-not $line) { continue }
            $command = ''; $operand = ''; $sourceText = $lines[$n]; $lineNumber = $n + 1
            # Extend invocation detection here; operands are parsed separately.
            if ($line -match '^(@@|@)\s*(.*)$') { $command = $Matches[1]; $operand = $Matches[2] }
            elseif ($line -match '^(?i:START)\s+(?i:WITH)(?:\s|$)') {
                $command = 'UNSUPPORTED'; $operand = $line
            }
            elseif ($line -match '^(?i:STA(?:R(?:T)?)?)(?:\s+(.*)|$)') { $command = 'START'; $operand = $Matches[1] }
            elseif ($line -match $script:ExternalCommandPattern) {
                $command = 'HOST'
                # Keep only known command words. Arguments can contain login details.
                $sourceText = $Matches[0].ToUpperInvariant()
                if (-not $sourceText.StartsWith('SQLPLUS') -and
                    $line.Substring($sourceText.Length) -match '^\s*"?sqlplus(?:\.exe)?"?(?=\s|$)') {
                    $sourceText += ' sqlplus'
                }
                while ($line -match '(?:^|\s)-\s*$' -and $n + 1 -lt $lines.Length) {
                    $n++
                    $line = $lines[$n]
                }
            }
            elseif ($line -match '^(?i:SET)\s+(?i:SUF(?:F(?:I(?:X)?)?)?)(?:\s|$)') {
                $suffixUnknown = $true
                [void]$issues.Add([pscustomobject]@{ SourceFile = $Path; LineNumber = $n + 1;
                    Message = 'SET SUFFIX is not modeled; extensionless targets require manual review.'; SourceText = $lines[$n] })
            }
            elseif ($line -match '^SET\s+(?:DEF(?:I(?:N(?:E)?)?)?\s+(?:ON|OFF)|ESC(?:A(?:P(?:E)?)?)?\s+OFF)\s*;?\s*$') {
                # Disabling escapes or toggling standard DEFINE leaves plain filenames
                # resolvable. Resolve-Call still rejects variables and unknown settings.
                $state.Quote = ''; $state.AlternateEnd = ''
            }
            elseif ($line -match '^(?i:SET)\s+(?i:DEF(?:I(?:N(?:E)?)?)?|CON(?:C(?:A(?:T)?)?)?|ESC(?:A(?:P(?:E)?)?)?|SQLT\w*|CMDS\w*)(?:\s|$)') {
                $syntaxUnknown = $true
                [void]$issues.Add([pscustomobject]@{ SourceFile = $Path; LineNumber = $n + 1;
                    Message = 'Parser/substitution setting is not modeled; supported calls require manual review.'; SourceText = $lines[$n] })
            }
            # EXEC[UTE], CALL and Oracle FUNCTION source do not include script files.
            # Leave their SQL literal state intact, including multiline EXECUTE IMMEDIATE.
            elseif ($line -match '^R(?:U(?:N)?)?\s*;?$|^(?:GET|:R)(?:\s|$)|^#!|^(?:@echo|param\s*\(|function\s+[\w:-]+\s*(?:\([^)]*\)\s*)?\{|Import-Module\s|Write-Host\s)') {
                $command = 'UNSUPPORTED'; $operand = $line
            }
            if ($command) {
                $parts = if ($command -eq 'HOST') {
                    @{ Target = ''; Arguments = ''; Error = $script:ExternalCommandNote }
                } elseif ($command -eq 'UNSUPPORTED') {
                    @{ Target = ''; Arguments = $operand; Error = 'Unsupported invocation form; manual review required.' }
                } else { Read-Target $operand }
                if ($operand -match '(?:^|\s)-\s*$') { $parts.Error = 'Command continuation is not modeled; review this call and the next line.' }
                [void]$calls.Add([pscustomobject]@{ SourceFile = $Path; LineNumber = $lineNumber;
                    SourceText = $sourceText; Command = $command; Target = $parts.Target;
                    Arguments = $parts.Arguments; ParseError = $parts.Error })
                # A malformed command's unmatched quote must not hide later calls.
                $state.Quote = ''; $state.AlternateEnd = ''
            }
        }
        if ($state.Block -or $state.Quote -ne '' -or $state.AlternateEnd -ne '') {
            $kind = if ($state.Block) { 'block comment' } else { 'SQL literal' }
            $errorLine = if ($state.Block) { $state.BlockLine } elseif ($state.AlternateEnd -ne '') { $state.AlternateLine } else { $state.QuoteLine }
            throw ('Unterminated ' + $kind + ' opened at line ' + $errorLine + '; analysis may be incomplete. Source: ' + $lines[$errorLine - 1])
        }
    } catch {
        [void]$issues.Add([pscustomobject]@{ SourceFile = $Path; LineNumber = $errorLine;
            Message = "Script read/parse error: $($_.Exception.Message)"; SourceText = '' })
    }
    return [pscustomobject]@{ Calls = @($calls); Issues = @($issues);
        SuffixUnknown = $suffixUnknown; SyntaxUnknown = $syntaxUnknown; ReadSucceeded = $readSucceeded }
}

function Resolve-Call($Call, $Audit, [string]$Chain, [bool]$Direct) {
    $r = [pscustomobject]@{
        HotfixRoot = $Audit.Root; SelectedMaster = $Audit.Master; SourceFile = $Call.SourceFile
        LineNumber = $Call.LineNumber; SourceText = $Call.SourceText; Command = $Call.Command
        Target = $Call.Target; Arguments = $Call.Arguments; Direct = $Direct
        Status = 'Unresolved'; MatchingMethod = ''; ResolvedPath = ''; Candidates = ''
        CallChain = $Chain; Notes = ''; Cycle = $false
    }
    if ($Call.Command -eq 'HOST' -or $Call.Command -eq 'UNSUPPORTED') {
        $r.Status = 'Unsupported'; $r.Notes = $Call.ParseError; return $r
    }
    if ($Call.ParseError) { $r.Notes = $Call.ParseError; return $r }
    if ($Call.Target -match '^[A-Za-z][A-Za-z0-9+.-]*://') {
        $r.Status = 'OutsideHotfix'; $r.Notes = 'External URL; not fetched or checked.'; return $r
    }
    $target = $Call.Target.Replace('/', '\')
    if (-not $target -or $target -match '[&%$`*?]|\|\||["<>]' -or $target -match '^[A-Za-z]:[^\\]|^[A-Za-z]:$') {
        $r.Notes = 'Empty, dynamic, variable-bearing, invalid, or drive-relative target; not evaluated.'; return $r
    }
    if ($Audit.SyntaxUnknown) { $r.Notes = 'Reachable script changes parser/substitution settings; assumptions cannot safely resolve calls.'; return $r }
    try {
        if ([IO.Path]::GetExtension($target) -eq '') {
            if ($Audit.SuffixUnknown) { $r.Notes = 'Extensionless target with a reachable SET SUFFIX; default extension is unknown.'; return $r }
            $target += '.sql'; $r.Notes = 'Default .sql extension assumed. '
        }
        $base = if ($Call.Command -eq '@@') { [IO.Path]::GetDirectoryName($Call.SourceFile) } else { $Audit.WorkingDirectory }
        $path = Get-NormalPath $target $base
        $explicitPath = ($target -match '[\\/:]')
        if (-not (Test-InRoot $path $Audit.Root)) {
            if ($explicitPath) {
                $r.Status = 'OutsideHotfix'; $r.ResolvedPath = $path
                $r.Notes += 'Outside scanned hotfix; existence elsewhere is not checked.'; return $r
            }
            # A bare filename still permits an explicitly labeled inventory match.
        } elseif ($Audit.ByPath.ContainsKey($path)) {
            $r.ResolvedPath = $path
            $r.MatchingMethod = if ([IO.Path]::IsPathRooted($target)) { 'AbsolutePath' }
                elseif ($Call.Command -eq '@@') { 'CallerRelativePath' } else { 'WorkingDirectoryPath' }
            $r.Status = 'Resolved'
        }
        if ($r.Status -ne 'Resolved') {
            if (-not $explicitPath -and $Audit.ByName.ContainsKey($target)) {
                $candidates = @($Audit.ByName[$target])
                if ($candidates.Count -eq 1) {
                    $r.Status = 'Resolved'; $r.ResolvedPath = $candidates[0].FullPath
                    $r.MatchingMethod = 'UniqueFilename'
                    $r.Notes += 'Inventory filename match only; runtime SQL*Plus lookup is not established.'
                } else {
                    $r.Status = 'Ambiguous'; $r.Candidates = ($candidates.FullPath -join ' | ')
                    $r.Notes += 'Multiple filenames and no matching path context; none counted as called.'
                }
            } else {
                $r.Status = 'MissingInHotfix'; $r.ResolvedPath = $path
                $r.Notes += 'Not found in scanned inventory; explicit paths never use basename fallback.'
            }
        }
        if ($r.Status -eq 'Resolved') {
            $file = $Audit.ByPath[$r.ResolvedPath]
            $r.ResolvedPath = $file.FullPath
            if ($file.IsLink) { $r.Status = 'Unresolved'; $r.Notes += ' File link not followed.' }
            elseif ($file.Excluded) { $r.Notes += ' Target excluded from eligible-file coverage by extension.' }
        }
    } catch { $r.Status = 'Unresolved'; $r.Notes += " Invalid/unsupported path: $($_.Exception.Message)" }
    return $r
}

function Visit-Script($Audit, [string]$Path, [string[]]$Stack, [string]$Chain) {
    if ($Audit.Visited.ContainsKey($Path)) { return }
    if ($Stack.Count -ge 128) { Add-Issue $Audit 'Nested depth limit (128) reached; analysis incomplete.' $Path; return }
    $Audit.Visited[$Path] = $true
    if (-not $Audit.Cache.ContainsKey($Path)) { $Audit.Cache[$Path] = Read-Script $Path $Audit }
    $parsed = $Audit.Cache[$Path]
    foreach ($issue in $parsed.Issues) { [void]$Audit.Issues.Add($issue) }
    if ($parsed.SuffixUnknown -and -not $Audit.SuffixUnknown) {
        $Audit.SuffixUnknown = $true; $Audit.ModelChanged = $true
        foreach ($issue in $parsed.Issues) { [void]$Audit.ModelIssues.Add($issue) }
    }
    if ($parsed.SyntaxUnknown -and -not $Audit.SyntaxUnknown) {
        $Audit.SyntaxUnknown = $true; $Audit.ModelChanged = $true
        foreach ($issue in $parsed.Issues) { [void]$Audit.ModelIssues.Add($issue) }
    }
    $direct = Test-SamePath $Path $Audit.Master
    $stackNow = @($Stack) + @($Path)
    foreach ($call in $parsed.Calls) {
        $edgeTarget = if ($call.Command -eq 'HOST') { $call.SourceText } else { $call.Target }
        $edgeChain = $Chain + ':' + $call.LineNumber + ' -> ' + $edgeTarget
        $primary = Resolve-Call $call $Audit $edgeChain $direct
        if ($direct -and $call.Command -in @('START', '@', '@@') -and -not $call.ParseError) {
            # Check the master's operand once per call, independently of file presence.
            $leaf = ($call.Target -split '[\\/]')[-1]
            if ([string]::Equals($leaf, $script:ProhibitedScriptName, [StringComparison]::OrdinalIgnoreCase)) {
                [void]$Audit.ProhibitedCalls.Add($primary)
            }
        }
        # Only literal master calls with a normalized filesystem target qualify.
        # Dynamic/malformed targets and unsupported invocations still need review.
        if ($primary.Direct -and $primary.Status -in @('MissingInHotfix', 'OutsideHotfix') -and
            $primary.ResolvedPath -and ($script:AllowedMissingCallNames.ContainsKey([IO.Path]::GetFileName($primary.ResolvedPath)) -or
                [string]::Equals([IO.Path]::GetExtension($primary.ResolvedPath), '.vwt', [StringComparison]::OrdinalIgnoreCase))) {
            $primary.Status = 'IgnoredMissing'
            $primary.Notes += ' This direct master-call target may be absent from the hotfix.'
        }
        $references = @($primary)
        # Direct coverage asks whether the filename is called by the master.
        # Bare START/@ names cover every exact basename in the hotfix. Explicit
        # paths and @@ keep path resolution; nested reads use only the primary.
        if ($primary.Direct -and $call.Command -ne '@@' -and $call.Target -notmatch '[\\/:]' -and
            $primary.Status -in @('Resolved', 'Ambiguous')) {
            $name = $call.Target
            if (-not [IO.Path]::GetExtension($name)) { $name += '.sql' }
            $copies = @($Audit.ByName[$name])
            if ($copies.Count -gt 1) {
                $references = foreach ($copy in $copies) {
                    $match = $primary.PSObject.Copy()
                    $match.ResolvedPath = $copy.FullPath
                    $match.Status = if ($copy.IsLink) { 'Unresolved' } else { 'Resolved' }
                    $match.MatchingMethod = 'FilenamePresence'
                    $match.Candidates = $copies.FullPath -join ' | '
                    $match.Notes = 'Exact filename called in the master; multiple hotfix copies match. This does not establish which copy SQL*Plus executes.'
                    $match
                }
                if ($Audit.Nested -and $primary.Status -ne 'Resolved') {
                    Add-Issue $Audit 'Multiple filename copies match; the nested script path is ambiguous and was not read.' $Path $call.LineNumber $call.SourceText
                }
            }
        }
        foreach ($reference in $references) {
            [void]$Audit.References.Add($reference)
            if ($Audit.Nested -and $primary.Status -eq 'Resolved' -and $reference.Status -eq 'Resolved' -and
                (Test-SamePath $reference.ResolvedPath $primary.ResolvedPath)) {
                if (@($stackNow | Where-Object { Test-SamePath $_ $reference.ResolvedPath }).Count) {
                    $reference.Cycle = $true; $reference.Notes += ' Cycle detected; traversal stopped at this edge.'
                } else {
                    # SQL*Plus can read any extension. Recognize foreign languages
                    # conservatively and report them rather than parsing them as SQL.
                    $extension = [IO.Path]::GetExtension($reference.ResolvedPath)
                    if ($script:ExcludedExtensions -contains $extension -or
                        @('.bat', '.cmd', '.ps1', '.exe', '.dll', '.png', '.jpg', '.pdf', '.sh', '.py') -contains $extension) {
                        Add-Issue $Audit 'Reached content type is unsupported for nested SQL*Plus parsing.' $reference.ResolvedPath
                    } else {
                        $childChain = $Chain + ':' + $call.LineNumber + ' -> ' + (Get-RelativePath $reference.ResolvedPath $Audit.Root)
                        Visit-Script $Audit $reference.ResolvedPath $stackNow $childChain
                    }
                }
            }
        }
    }
}

function Get-MasterCallChecks($Audit) {
    # FilenamePresence can create several file matches for a single source line.
    # Count each master call once, including repeated calls on different lines.
    # Generic unsupported-command diagnostics have no file target and belong in
    # the detailed audit, not in the master file-call counts.
    foreach ($group in @($Audit.References | Where-Object { $_.Direct -and $_.Command -in @('START', '@', '@@') } | Group-Object LineNumber | Sort-Object { [int]$_.Name })) {
        $refs = @($group.Group)
        $status = if (@($refs | Where-Object { $_.Status -eq 'IgnoredMissing' }).Count) { 'IgnoredMissing' }
            elseif (@($refs | Where-Object { $_.Status -in @('MissingInHotfix', 'OutsideHotfix') }).Count) { 'Missing' }
            elseif (@($refs | Where-Object { $_.Status -ne 'Resolved' }).Count) { 'Review' }
            else { 'Present' }
        [pscustomobject]@{ Target = $refs[0].Target; LineNumber = $refs[0].LineNumber; SourceText = $refs[0].SourceText; PresenceStatus = $status }
    }
}

function New-Audit([string]$Root, [string]$Master, [string]$Working, [bool]$Nested) {
    return [pscustomobject]@{
        Root = $Root; Master = $Master; WorkingDirectory = $Working; Nested = $Nested
        ExecutedBy = [Environment]::UserName
        Encoding = $ScriptEncoding
        Files = (New-Object System.Collections.ArrayList); ByPath = (New-PathMap); ByName = (New-PathMap)
        References = (New-Object System.Collections.ArrayList); Issues = (New-Object System.Collections.ArrayList)
        ProhibitedCalls = (New-Object System.Collections.ArrayList)
        Rows = @(); MasterCalls = @(); Cache = (New-PathMap); Visited = (New-PathMap); ModelIssues = (New-Object System.Collections.ArrayList)
        SuffixUnknown = $false; SyntaxUnknown = $false; ModelChanged = $false
        ExitCode = 2; Counts = @{}; Summary = ''; ReportPaths = @(); Repeated = @(); MasterReadable = $false
        InputError = ''; NormalizedRoot = $true
        ShowProgress = $false; ProgressWatch = [Diagnostics.Stopwatch]::StartNew()
        EncodingFallbacks = [ordered]@{}
        MasterCorrectionNote = ''; PrerequisiteNote = ''; MasterCorrectionFailed = $false; AnalysisExitCode = 2
        MasterWriteUnverified = $false; JiraFinding = ''; Interactive = $false
        MasterChanges = [Collections.Generic.List[string]]::new()
        InstallerStatus = 'NotChecked'; InstallerNote = ''; InstallerCanRetry = $true
        RecoveryDirectory = (Join-Path $PSScriptRoot 'reports\recovery')
        ScriptRenameNotes = (New-Object System.Collections.ArrayList)
        DocumentationNote = ''; ZeroByteFiles = @(); InventoryComplete = $false
    }
}

function Invoke-Audit($Audit) {
    try {
        if ($Audit.InputError) { throw $Audit.InputError }
        Update-AuditProgress $Audit 'Validating hotfix and master paths...' -Force
        Assert-NoPathLinks $Audit.Root
        if (-not (Test-Path -LiteralPath $Audit.Root -PathType Container)) { throw 'Hotfix directory does not exist or is inaccessible.' }
        if (-not (Test-InRoot $Audit.Master $Audit.Root)) { throw 'Selected master must be within this hotfix.' }
        if ([IO.Path]::GetExtension($Audit.Master) -ine '.sql') { throw 'Selected master must be a .sql file.' }
        Assert-NoPathLinks $Audit.Master
        if (-not (Test-Path -LiteralPath $Audit.Master -PathType Leaf)) { throw 'Selected master does not exist or is inaccessible.' }
        if (-not (Test-Path -LiteralPath $Audit.WorkingDirectory -PathType Container)) { throw 'Assumed working directory does not exist or is inaccessible.' }
        Assert-NoPathLinks $Audit.WorkingDirectory
        Update-MasterHotfixId $Audit
        if (-not $Audit.MasterWriteUnverified) { Update-MasterJiraCase $Audit }
        Rename-HotfixScripts $Audit
        Rename-HotfixDocumentation $Audit
        Update-AuditProgress $Audit 'Scanning hotfix folders...' -Force
        Get-Inventory $Audit
        Update-AuditProgress $Audit ('Inventory complete: ' + $Audit.Files.Count + ' files found.') -Force
        if (-not $Audit.ByPath.ContainsKey($Audit.Master)) { throw 'Selected master was not accessible in the inventory.' }
        $inventoryIssues = @($Audit.Issues)
        Update-AuditProgress $Audit ('Reading master and checking calls: ' + $Audit.Master) -Force
        # Settings changed by nested scripts persist in SQL*Plus. Rebuild the graph
        # conservatively when a reached setting invalidates default assumptions.
        do {
            $Audit.ModelChanged = $false; $Audit.Visited = New-PathMap
            $Audit.References.Clear(); $Audit.Issues.Clear(); $Audit.ProhibitedCalls.Clear()
            foreach ($issue in $inventoryIssues) { [void]$Audit.Issues.Add($issue) }
            Visit-Script $Audit $Audit.Master @() (Get-RelativePath $Audit.Master $Audit.Root)
        } while ($Audit.ModelChanged)
        $Audit.MasterReadable = $Audit.Cache.ContainsKey($Audit.Master) -and $Audit.Cache[$Audit.Master].ReadSucceeded
        foreach ($issue in $Audit.ModelIssues) {
            if (-not @($Audit.Issues | Where-Object { (Test-SamePath $_.SourceFile $issue.SourceFile) -and $_.LineNumber -eq $issue.LineNumber -and $_.Message -eq $issue.Message }).Count) {
                [void]$Audit.Issues.Add($issue)
            }
        }
        if ($Audit.MasterReadable) { Update-HotfixInstaller $Audit }
    } catch { Add-Issue $Audit $_.Exception.Message $Audit.Root }
    Update-AuditProgress $Audit 'Preparing coverage results...' -Force
    $matchesByPath = New-PathMap; $ambiguitiesByPath = New-PathMap
    foreach ($reference in $Audit.References) {
        if ($reference.Status -eq 'Resolved') {
            if (-not $matchesByPath.ContainsKey($reference.ResolvedPath)) { $matchesByPath[$reference.ResolvedPath] = New-Object System.Collections.ArrayList }
            [void]$matchesByPath[$reference.ResolvedPath].Add($reference)
        } elseif ($reference.Status -eq 'Ambiguous') {
            foreach ($candidate in ($reference.Candidates -split ' \| ')) {
                if (-not $ambiguitiesByPath.ContainsKey($candidate)) { $ambiguitiesByPath[$candidate] = New-Object System.Collections.ArrayList }
                [void]$ambiguitiesByPath[$candidate].Add($reference)
            }
        }
    }
    $rows = foreach ($file in @($Audit.Files | Sort-Object RelativePath)) {
        if ($file.Excluded -or $file.ExcludedFromCoverageByName -or (Test-SamePath $file.FullPath $Audit.Master) -or
            $file.RelativePath.StartsWith('media\java\', [StringComparison]::OrdinalIgnoreCase) -or
            $file.RelativePath.StartsWith('uig\java\', [StringComparison]::OrdinalIgnoreCase)) { continue }
        $matched = @(); if ($matchesByPath.ContainsKey($file.FullPath)) { $matched = @($matchesByPath[$file.FullPath]) }
        $direct = @($matched | Where-Object { $_.Direct })
        $indirect = @($matched | Where-Object { -not $_.Direct })
        $ambiguous = @(); if ($ambiguitiesByPath.ContainsKey($file.FullPath)) { $ambiguous = @($ambiguitiesByPath[$file.FullPath]) }
        $notes = @($matched | ForEach-Object { $_.Notes } | Where-Object { $_ })
        if ($ambiguous.Count) { $notes += 'Candidate for ambiguous call(s): ' + (($ambiguous | ForEach-Object { $_.SourceFile + ':' + $_.LineNumber }) -join ' | ') }
        if ($file.IsLink) { $notes += 'File link skipped; review manually.' }
        [pscustomobject]@{
            HotfixRoot = $Audit.Root; SelectedMaster = $Audit.Master; RelativeFilePath = $file.RelativePath
            Extension = $(if ($file.Extension) { $file.Extension } else { '(none)' })
            DirectReferenceStatus = $(if ($direct.Count) { 'DirectlyReferenced' } elseif (@($ambiguous | Where-Object { $_.Direct }).Count) { 'Ambiguous' } else { 'NoDirectReferenceFound' })
            IndirectReferenceStatus = $(if (-not $Audit.Nested) { 'NotChecked' } elseif ($indirect.Count) { 'IndirectlyReferenced' } elseif (@($ambiguous | Where-Object { -not $_.Direct }).Count) { 'Ambiguous' } else { 'NoIndirectReferenceFound' })
            MatchingMethod = (($matched | ForEach-Object { $_.MatchingMethod } | Sort-Object -Unique) -join ' | ')
            ReferenceSourceFile = (($matched | ForEach-Object { $_.SourceFile + ':' + $_.LineNumber }) -join ' | ')
            SourceLineNumbers = (($matched | ForEach-Object { $_.LineNumber }) -join ' | ')
            NumberOfDetectedCalls = $matched.Count; DirectCallCount = $direct.Count; IndirectCallCount = $indirect.Count
            CallChains = (($matched | ForEach-Object { $_.CallChain } | Sort-Object -Unique) -join ' | ')
            Notes = (($notes | Sort-Object -Unique) -join ' | ')
        }
    }
    $Audit.Rows = @($rows)
    $Audit.Repeated = @($matchesByPath.GetEnumerator() | Where-Object { $_.Value.Count -gt 1 } | ForEach-Object {
        [pscustomobject]@{ Name = $_.Key; Count = $_.Value.Count; Group = @($_.Value) }
    })
    $Audit.MasterCalls = @(Get-MasterCallChecks $Audit)
    $Audit.ZeroByteFiles = @($Audit.Files | Where-Object {
        -not $_.IsLink -and $null -ne $_.Length -and $_.Length -eq 0 -and $script:ZeroByteIgnoredExtensions -notcontains $_.Extension
    } | Sort-Object RelativePath)
    $Audit.Counts = Get-AuditCounts $Audit
    $incomplete = ($Audit.Issues.Count -gt 0 -or $Audit.Counts['Master calls requiring review'] -gt 0 -or
        @($Audit.References | Where-Object { $_.Status -in $script:IncompleteReferenceStatuses }).Count -gt 0)
    $findings = ($Audit.ProhibitedCalls.Count -gt 0 -or $Audit.ZeroByteFiles.Count -gt 0 -or @($Audit.Rows | Where-Object { $_.DirectReferenceStatus -ne 'DirectlyReferenced' }).Count -gt 0 -or
        @($Audit.References | Where-Object { $_.Status -notin @('Resolved', 'IgnoredMissing') -or $_.Cycle }).Count -gt 0 -or $Audit.Repeated.Count -gt 0)
    $Audit.AnalysisExitCode = if ($incomplete) { 2 } elseif ($findings) { 1 } else { 0 }
    $Audit.ExitCode = if ($Audit.MasterCorrectionFailed) { 2 } else { [Math]::Max($Audit.AnalysisExitCode, [int][bool]$Audit.JiraFinding) }
    foreach ($row in $Audit.Rows) {
        $row | Add-Member -NotePropertyName AuditStatus -NotePropertyValue $(if ($Audit.ExitCode -eq 2) { 'Incomplete' } else { 'Completed' })
    }
}

function Get-AuditCounts($Audit) {
    $direct = @($Audit.Rows | Where-Object { $_.DirectReferenceStatus -eq 'DirectlyReferenced' }).Count
    $counts = [ordered]@{
        'Total files discovered' = $Audit.Files.Count
        'Files excluded by extension' = @($Audit.Files | Where-Object { $_.Excluded }).Count
        'Eligible files checked' = $Audit.Rows.Count
        'Files directly referenced' = $direct; 'Files not directly referenced' = $Audit.Rows.Count - $direct
        'Files referenced only indirectly' = @($Audit.Rows | Where-Object { $_.DirectReferenceStatus -ne 'DirectlyReferenced' -and $_.IndirectReferenceStatus -eq 'IndirectlyReferenced' }).Count
    }
    foreach ($entry in @(@('Ambiguous references', 'Ambiguous'), @('Unresolved references', 'Unresolved'),
        @('Unsupported invocations', 'Unsupported'), @('Call targets not found within scanned hotfix', 'MissingInHotfix'), @('References outside scanned hotfix', 'OutsideHotfix'))) {
        $counts[$entry[0]] = @($Audit.References | Where-Object { $_.Status -eq $entry[1] }).Count
    }
    $counts['Master calls checked'] = $Audit.MasterCalls.Count
    foreach ($entry in @(@('Calls with files present', 'Present'), @('Allowed missing calls ignored', 'IgnoredMissing'),
        @('Required calls missing files', 'Missing'), @('Master calls requiring review', 'Review'))) {
        $counts[$entry[0]] = @($Audit.MasterCalls | Where-Object { $_.PresenceStatus -eq $entry[1] }).Count
    }
    $counts['Repeated targets'] = $Audit.Repeated.Count
    $counts['0KB files found'] = $Audit.ZeroByteFiles.Count
    $counts['Master ID corrections incomplete'] = [int]$Audit.MasterCorrectionFailed
    $counts['Prohibited script calls detected'] = $Audit.ProhibitedCalls.Count
    $counts['Files excluded from coverage by name'] = @($Audit.Files | Where-Object { $_.ExcludedFromCoverageByName }).Count
    $counts['Cycles'] = @($Audit.References | Where-Object { $_.Cycle }).Count
    $counts['Read errors / other incomplete-analysis reasons'] = $Audit.Issues.Count
    return $counts
}

function Add-ReportHeading($Lines, $Colors, [string]$Title, [string]$Color) {
    $Lines.Add('')
    if ($Color) { $Colors[$Lines.Count] = $Color }
    $Lines.Add($Title)
}

function Add-ReferenceDetails($Lines, $Audit) {
    $Lines.Add('')
    $Lines.Add('Analysis details')
    $Lines.Add('  Executed by: ' + $Audit.ExecutedBy)
    $Lines.Add('  Hotfix: ' + $Audit.Root)
    $Lines.Add('  Assumed working directory (START/@): ' + $Audit.WorkingDirectory)
    $Lines.Add('  Mode: ' + $(if ($Audit.Nested) { 'Direct and reachable nested calls' } else { 'Direct master calls only' }))
    $Lines.Add('  Script encoding without BOM: ' + $Audit.Encoding)
    foreach ($entry in $Audit.Counts.GetEnumerator()) {
        if ($entry.Key -eq 'Files excluded from coverage by name') { continue }
        if (-not $Audit.Nested -and $entry.Key -eq 'Files referenced only indirectly') { continue }
        $Lines.Add('  ' + $entry.Key + ': ' + $entry.Value)
    }
    foreach ($section in @(
        @{ Title = 'Ambiguous references'; Status = @('Ambiguous') },
        @{ Title = 'Unresolved / manual review'; Status = @('Unresolved', 'Unsupported') },
        @{ Title = 'Call targets not found within scanned hotfix'; Status = @('MissingInHotfix') },
        @{ Title = 'References outside scanned hotfix'; Status = @('OutsideHotfix') }
    )) {
        $refs = @($Audit.References | Where-Object { $_.Status -in $section.Status })
        if (-not $refs.Count) { continue }
        $Lines.Add(''); $Lines.Add($section.Title)
        foreach ($r in $refs) {
            $Lines.Add('  ' + $r.SourceFile + ':' + $r.LineNumber + ' [' + $r.Status + '] ' + $r.SourceText)
            if ($r.Command -ne 'HOST') { $Lines.Add('    ' + $r.Notes) }
            if ($r.ResolvedPath) { $Lines.Add('    Normalized target: ' + $r.ResolvedPath) }
            if ($r.Candidates) { $Lines.Add('    Candidates: ' + $r.Candidates) }
            $Lines.Add('    Chain: ' + $r.CallChain)
        }
    }
    $resolved = @($Audit.References | Where-Object { $_.Status -eq 'Resolved' })
    if ($resolved.Count) {
        $Lines.Add(''); $Lines.Add('Detected resolved calls')
        foreach ($r in $resolved) {
            $Lines.Add('  ' + $r.SourceFile + ':' + $r.LineNumber + ' -> ' + $r.ResolvedPath + ' [' + $r.MatchingMethod + ']')
            $Lines.Add('    Chain: ' + $r.CallChain)
            if ($r.Notes) { $Lines.Add('    ' + $r.Notes) }
        }
    }
    if ($Audit.Repeated.Count) {
        $Lines.Add(''); $Lines.Add('Repeated calls')
        foreach ($g in $Audit.Repeated) {
            $Lines.Add('  ' + $g.Name + ': ' + $g.Count + ' call sites - ' + (($g.Group | ForEach-Object { $_.SourceFile + ':' + $_.LineNumber }) -join ' | '))
        }
    }
}

function Get-Summary($Audit, [switch]$Detailed, [string]$ReportPath, [hashtable]$Colors = @{}) {
    $s = [Collections.Generic.List[string]]::new()
    $s.Add('HOTFIX CHECKER')
    $Colors[$s.Count] = 'Cyan'
    $s.Add((Get-HotfixName $Audit.Root -SkipLookup:(-not $Audit.NormalizedRoot)))
    $master = $Audit.Master
    if (Test-InRoot $master $Audit.Root) { $master = Get-RelativePath $master $Audit.Root }
    $s.Add('Master  ' + $master)

    $uncalled = @($Audit.Rows | Where-Object { $Audit.MasterReadable -and $_.DirectReferenceStatus -ne 'DirectlyReferenced' } | Sort-Object RelativeFilePath)
    $missing = @($Audit.MasterCalls | Where-Object { $Audit.MasterReadable -and $_.PresenceStatus -eq 'Missing' })
    $optional = $uncalled.Count + $missing.Count
    $status = if ($Audit.ExitCode -eq 2) { 'Check incomplete.' } else { 'Check complete.' }
    if ($optional) {
        $unit = if ($optional -eq 1) { 'item' } else { 'items' }
        $status += " $optional $unit for optional review."
    } elseif ($Audit.ExitCode -eq 0) { $status += ' No findings.' }
    $color = if ($Audit.ExitCode -eq 2) { 'Red' } elseif ($optional) { 'Blue' }
    Add-ReportHeading $s $Colors $status $color

    if ($Audit.ProhibitedCalls.Count) {
        Add-ReportHeading $s $Colors 'PROHIBITED HOTFIX SCRIPT CALL' 'Red'
        foreach ($call in $Audit.ProhibitedCalls) {
            $s.Add('  Source: ' + (Get-RelativePath $call.SourceFile $Audit.Root) + ' (line ' + $call.LineNumber + ')')
            $s.Add('  Detected call: ' + $call.SourceText.Trim())
        }
        if ($Audit.ProhibitedCalls.Count -eq 1) { $s.Add('  Remove the detected call before deployment.') }
        else { $s.Add('  Remove all detected calls listed above before deployment.') }
    }
    if ($Audit.ExitCode -eq 2) {
        Add-ReportHeading $s $Colors 'Incomplete checks' 'Red'
        if ($Audit.MasterCorrectionNote) { $s.Add('  ' + $Audit.MasterCorrectionNote) }
        if (-not $Audit.MasterReadable) { $s.Add('  The hotfix or selected master could not be read.') }
        if (-not $Audit.InventoryComplete) { $s.Add('  The inventory is incomplete. Results cover only accessible files.') }
        $shown = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $hasExternalCommand = $false
        $referenceIssues = @($Audit.References | Where-Object { $_.Status -in $script:IncompleteReferenceStatuses } |
            Select-Object SourceFile, LineNumber, SourceText, @{ Name = 'Message'; Expression = { $_.Notes } })
        foreach ($issue in (@($Audit.Issues) + $referenceIssues)) {
            if ($issue.Message -eq $script:ExternalCommandNote) { $hasExternalCommand = $true }
            $location = $issue.SourceFile
            if (Test-InRoot $location $Audit.Root) { $location = Get-RelativePath $location $Audit.Root }
            if ($issue.LineNumber) { $location += ':' + $issue.LineNumber }
            $line = '  ' + $location + ' - ' + $issue.Message
            if ($shown.Add($line)) {
                $s.Add($line)
                if ($issue.SourceText) { $s.Add('    ' + $issue.SourceText.Trim()) }
            }
        }
        if ($hasExternalCommand) { $s.Add('  Static analysis cannot determine which scripts an external command would reach.') }
    }
    if ($Audit.JiraFinding) { Add-ReportHeading $s $Colors $Audit.JiraFinding }
    if ($Audit.ZeroByteFiles.Count) {
        Add-ReportHeading $s $Colors ('Zero-byte files (' + $Audit.ZeroByteFiles.Count + ')')
        foreach ($file in $Audit.ZeroByteFiles) { $s.Add('  ' + $file.RelativePath) }
    }
    if ($uncalled.Count) {
        Add-ReportHeading $s $Colors ('Files with no matching call in the master (' + $uncalled.Count + ')') 'Blue'
        foreach ($row in $uncalled) { $s.Add('  ' + $row.RelativeFilePath) }
    }
    if ($missing.Count) {
        Add-ReportHeading $s $Colors ('Master calls with no matching file (' + $missing.Count + ')') 'Blue'
        foreach ($call in $missing) {
            $s.Add('  ' + $call.Target + ' (master script line ' + $call.LineNumber + ')')
        }
    }
    $changes = @($Audit.MasterChanges)
    if ($Audit.InstallerStatus -eq 'Updated') { $changes += $Audit.InstallerNote }
    $changes += @($Audit.ScriptRenameNotes | Where-Object { $_.StartsWith('Script renamed:') })
    if ($Audit.DocumentationNote.StartsWith('Documentation renamed:')) { $changes += $Audit.DocumentationNote }
    if ($changes.Count) {
        Add-ReportHeading $s $Colors 'Local file changes' 'Green'
        foreach ($change in $changes) {
            $Colors[$s.Count] = 'Green'
            $s.Add('  ' + $change)
        }
    }
    $notes = [Collections.Generic.List[string]]::new()
    if ($Audit.PrerequisiteNote) { $notes.Add($Audit.PrerequisiteNote) }
    foreach ($choice in $Audit.EncodingFallbacks.GetEnumerator()) {
        $notes.Add('Encoding fallback: ' + (Get-RelativePath $choice.Key $Audit.Root) + ' read as ' + $choice.Value + ' after invalid UTF-8.')
    }
    if (@($Audit.References | Where-Object { $_.MatchingMethod -eq 'FilenamePresence' }).Count) {
        $notes.Add('Matching: Bare filenames called in the master cover all exact-name copies across hotfix folders; runtime path selection is not verified.')
    }
    if ($notes.Count) {
        Add-ReportHeading $s $Colors 'Analysis notes'
        foreach ($note in $notes) { $s.Add('  ' + $note) }
    }
    if ($Detailed) {
        Add-ReferenceDetails $s $Audit
        if ($Audit.ReportPaths.Count -gt 1) {
            Add-ReportHeading $s $Colors 'Detailed CSV files'
            foreach ($path in ($Audit.ReportPaths | Select-Object -Skip 1)) { $s.Add('  ' + $path) }
        }
    }
    if ($ReportPath) {
        Add-ReportHeading $s $Colors 'Saved report'
        $s.Add('  ' + $ReportPath)
    }
    # Escape each data line before joining so input cannot create a new heading.
    return (($s | ForEach-Object { ConvertTo-SafeText $_ }) -join [Environment]::NewLine)
}

function Write-ReportCsv([object[]]$Rows, [string[]]$Columns, [string]$Path) {
    $lines = if ($Rows.Count) {
        foreach ($row in $Rows) {
            $safe = [ordered]@{}
            foreach ($column in $Columns) {
                $value = ConvertTo-SafeText ([string]$row.$column)
                # A visible text prefix survives spreadsheet save/reopen, unlike
                # relying on removable CSV quote/apostrophe escaping alone.
                if ($value -match '^[\s\p{Cf}]*[=+\-@\uFF1D\uFF0B\uFF0D\uFF20]') { $value = 'text:' + $value }
                $safe[$column] = $value
            }
            [pscustomobject]$safe
        }
    }
    if ($Rows.Count) { Write-ReportText $Path @($lines | ConvertTo-Csv -NoTypeInformation) }
    else { Write-ReportText $Path @(($Columns | ForEach-Object { '"' + $_ + '"' }) -join ',') }
}

function Select-Master([string]$Root) {
    $folderName = [IO.Path]::GetFileName($Root.TrimEnd('\'))
    $detectedMaster = ''
    if ($folderName) {
        $expectedMaster = Join-Path (Join-Path $Root 'sql') ($folderName + '.sql')
        try {
            Assert-NoPathLinks $expectedMaster
            if (Test-Path -LiteralPath $expectedMaster -PathType Leaf) {
                $detectedMaster = (Get-Item -LiteralPath $expectedMaster -Force).FullName
            }
        } catch { Write-Console ('Master detection warning: ' + $_.Exception.Message) }
    }
    if ($detectedMaster) {
        Write-Console $detectedMaster 'Cyan' -Label "`nDetected master: "
        while ($true) {
            Write-Console ('Is ' + [IO.Path]::GetFileName($detectedMaster) + ' the master script for this hotfix? (Y/N)')
            $confirmation = (Read-Host 'Y/N').Trim()
            if ($confirmation -ieq 'Y' -or $confirmation -ieq 'YES') { return $detectedMaster }
            if ($confirmation -ieq 'N' -or $confirmation -ieq 'NO') { break }
            Write-Console 'Please enter Y or N.'
        }
        Write-Console 'Select the master manually.'
    } else {
        Write-Console ("`nNo master matching the hotfix folder name was found. Select the master manually.")
    }
    $sqlRoot = Join-Path $Root 'sql'
    $sqlFiles = @()
    if (Test-Path -LiteralPath $sqlRoot -PathType Container) {
        # Use the same bounded inventory logic; never traverse directory links.
        $menuAudit = New-Audit $sqlRoot '' '' $false
        try {
            Assert-NoPathLinks $sqlRoot
            Get-Inventory $menuAudit
            $sqlFiles = @($menuAudit.Files | Where-Object { $_.Extension -eq '.sql' -and -not $_.IsLink } | Sort-Object RelativePath)
        } catch { Write-Console ('Menu warning: ' + $_.Exception.Message) }
        foreach ($issue in $menuAudit.Issues) { Write-Console ('Menu warning: ' + $issue.Message + ' ' + $issue.SourceFile) }
    }
    Write-Console "`nSelect the master for: $Root"
    for ($i = 0; $i -lt $sqlFiles.Count; $i++) { Write-Console ('  {0}. {1}' -f ($i + 1), $sqlFiles[$i].FullPath) }
    Write-Console '  M. Enter a master .sql path manually (relative to hotfix or absolute)'
    while ($true) {
        $choice = Read-Host 'Master number, M, or a file path'
        $index = 0
        if ([int]::TryParse($choice, [ref]$index) -and $index -ge 1 -and $index -le $sqlFiles.Count) { return $sqlFiles[$index - 1].FullPath }
        if ($choice -ieq 'M') { $choice = Read-Host 'Master .sql path' }
        try {
            $master = Get-NormalPath $choice $Root
            if (-not (Test-InRoot $master $Root) -or [IO.Path]::GetExtension($master) -ine '.sql') { throw 'Choose a .sql file inside this hotfix.' }
            Assert-NoPathLinks $master
            if (-not (Test-Path -LiteralPath $master -PathType Leaf)) { throw 'File does not exist or is inaccessible.' }
            return $master
        } catch { Write-Console ('Invalid master: ' + $_.Exception.Message) }
    }
}

function Invoke-Checker {
    if ($Help) {
        Write-Console 'Hotfix Checker - Windows PowerShell 5.1'
        Write-Console 'No arguments: hotfix paths, automatic master detection and Y/N confirmation.'
        Write-Console 'Parameters: -HotfixPath <paths> -MasterPath <paths> [-WorkingDirectory <paths>]'
        Write-Console '            [-IncludeNested] [-ReportDirectory <path>] [-NonInteractive]'
        Write-Console '            [-DetailedReport] (optional CSVs and full call details)'
        Write-Console '            [-NoPause] (disable the final wait in an interactive script run)'
        Write-Console '            [-ScriptEncoding Auto|UTF8|Default|Windows1252|Unicode|BigEndianUnicode] [-MaxScriptSizeMB 64]'
        Write-Console 'Alternative batch input: -InputCsv <csv> with HotfixPath,MasterPath,WorkingDirectory columns.'
        Write-Console 'See README.md for examples and exit codes (0 / 1 / 2).'
        return 0
    }
    $jobs = New-Object System.Collections.ArrayList
    if ($InputCsv) {
        if ($HotfixPath -or $MasterPath -or $WorkingDirectory) { throw 'InputCsv cannot be combined with HotfixPath, MasterPath, or WorkingDirectory.' }
        $records = @(Import-Csv -LiteralPath $InputCsv)
        if (-not $records.Count) { throw 'Input CSV has no hotfix rows.' }
        foreach ($record in $records) {
            if (-not $record.PSObject.Properties['HotfixPath'] -or -not $record.PSObject.Properties['MasterPath']) { throw 'CSV requires HotfixPath and MasterPath columns.' }
            $wd = if ($record.PSObject.Properties['WorkingDirectory']) { $record.WorkingDirectory } else { '' }
            [void]$jobs.Add(@{ Hotfix = $record.HotfixPath; Master = $record.MasterPath; Working = $wd })
        }
    } elseif ($HotfixPath -or $MasterPath -or $NonInteractive) {
        if (-not $HotfixPath -or -not $MasterPath -or $HotfixPath.Count -ne $MasterPath.Count) { throw 'Supply one MasterPath for each HotfixPath; no prompts are used when paths are supplied.' }
        if ($WorkingDirectory -and $WorkingDirectory.Count -ne 1 -and $WorkingDirectory.Count -ne $HotfixPath.Count) { throw 'WorkingDirectory must have one value, or one per hotfix.' }
        for ($i = 0; $i -lt $HotfixPath.Count; $i++) {
            $wd = if (-not $WorkingDirectory) { '' } elseif ($WorkingDirectory.Count -eq 1) { $WorkingDirectory[0] } else { $WorkingDirectory[$i] }
            [void]$jobs.Add(@{ Hotfix = $HotfixPath[$i]; Master = $MasterPath[$i]; Working = $wd })
        }
    } else {
        Write-Console 'HOTFIX CHECKER' 'Cyan'
        Write-Console 'Enter hotfix folders one per line; submit a blank line when finished.'
        while ($true) {
            $prompt = if ($jobs.Count) { 'Another hotfix folder (press Enter to choose masters)' } else { 'Hotfix folder' }
            $entered = Read-Host $prompt
            if ([string]::IsNullOrWhiteSpace($entered)) { break }
            try {
                $root = Get-NormalPath $entered
                Assert-NoPathLinks $root
                if (-not (Test-Path -LiteralPath $root -PathType Container)) { throw 'Directory does not exist or is inaccessible.' }
                if (Test-InRoot $PSScriptRoot $root) { throw 'The utility must be outside the hotfix folder.' }
                if (@($jobs | Where-Object { Test-SamePath $_.Hotfix $root }).Count) {
                    Write-Console ('Already added: ' + $root)
                    Write-Console 'Press Enter on the empty prompt to continue to master selection, or enter a different hotfix folder.'
                    continue
                }
                [void]$jobs.Add(@{ Hotfix = $root; Master = ''; Working = '' })
                Write-Console ('Added hotfix: ' + $root)
                Write-Console 'Press Enter on the empty prompt to continue to master selection, or enter another hotfix folder.'
            } catch { Write-Console ('Invalid hotfix: ' + $_.Exception.Message) }
        }
        if (-not $jobs.Count) { Write-Console 'No hotfixes selected.'; return 2 }
        Write-Console 'Hotfixes selected: Next, confirm or select a master for each hotfix.'
        if ($WorkingDirectory -and $WorkingDirectory.Count -ne 1 -and $WorkingDirectory.Count -ne $jobs.Count) { throw 'WorkingDirectory must have one value, or one per hotfix.' }
        for ($i = 0; $i -lt $jobs.Count; $i++) {
            $jobs[$i].Master = Select-Master $jobs[$i].Hotfix
            if ($WorkingDirectory) { $jobs[$i].Working = if ($WorkingDirectory.Count -eq 1) { $WorkingDirectory[0] } else { $WorkingDirectory[$i] } }
        }
    }
    $audits = New-Object System.Collections.ArrayList
    foreach ($job in $jobs) {
        $root = [string]$job.Hotfix; $master = [string]$job.Master; $wd = [string]$job.Working
        $inputError = ''; $normalizedRoot = $false
        try {
            $root = Get-NormalPath $job.Hotfix; $normalizedRoot = $true
            $master = Get-NormalPath $job.Master $root
            $wd = if ($job.Working) { Get-NormalPath $job.Working $root } else { [IO.Path]::GetDirectoryName($master) }
        } catch { $inputError = 'Invalid hotfix/master/working path: ' + $_.Exception.Message }
        if ($normalizedRoot -and (Test-LocationInRoot $PSScriptRoot $root)) { throw "Move the utility outside the scanned hotfix: $root" }
        $audit = New-Audit $root $master $wd ([bool]$IncludeNested)
        $audit.InputError = $inputError; $audit.NormalizedRoot = $normalizedRoot
        [void]$audits.Add($audit)
    }
    if (-not $ReportDirectory) { $ReportDirectory = Join-Path $PSScriptRoot 'reports' }
    $reportRoot = Get-NormalPath $ReportDirectory
    $script:ReportAudits = @($audits)
    Assert-ReportLocation $reportRoot
    $timestamp = Get-ReportTimestamp
    $fileColumns = @('HotfixRoot', 'SelectedMaster', 'RelativeFilePath', 'Extension', 'DirectReferenceStatus', 'IndirectReferenceStatus', 'MatchingMethod', 'ReferenceSourceFile', 'SourceLineNumbers', 'NumberOfDetectedCalls', 'DirectCallCount', 'IndirectCallCount', 'CallChains', 'Notes', 'AuditStatus')
    $refColumns = @('HotfixRoot', 'SelectedMaster', 'SourceFile', 'LineNumber', 'SourceText', 'Command', 'Target', 'Arguments', 'Direct', 'Status', 'MatchingMethod', 'ResolvedPath', 'Candidates', 'CallChain', 'Notes', 'Cycle')
    $overall = 0; $index = 0
    if ($audits.Count -gt 1) { Write-Console ('Hotfixes checked: ' + $audits.Count) }
    foreach ($audit in $audits) {
        $index++
        $name = Get-ReportName (Get-HotfixName $audit.Root -SkipLookup:(-not $audit.NormalizedRoot))
        $runFolder = New-ReportFolder $reportRoot $timestamp $name
        $script:LastRunFolder = $runFolder
        $summaryPath = Join-Path $runFolder ('summary_' + $name + '.txt')
        $audit.Interactive = (-not $NonInteractive -and -not $HotfixPath -and -not $MasterPath -and -not $InputCsv)
        $labelColor = if ($audit.Interactive) { 'Cyan' }
        Write-Console (ConvertTo-SafeText $audit.Root) $labelColor -Label "`nChecking hotfix: "
        if ($DetailedReport) { Write-Console ('Selected master: ' + (ConvertTo-SafeText $audit.Master)) }
        $audit.ShowProgress = $true
        $audit.RecoveryDirectory = $runFolder
        Invoke-Audit $audit
        if (-not $DetailedReport -and $audit.ExitCode -ne 2) {
            # Repeated calls and cycles remain detailed-report findings.
            $audit.ExitCode = if ($audit.JiraFinding -or $audit.ProhibitedCalls.Count -or $audit.Counts['Files not directly referenced'] -or $audit.Counts['Required calls missing files'] -or $audit.ZeroByteFiles.Count) { 1 } else { 0 }
        }
        $audit.ReportPaths = @($summaryPath)
        if ($DetailedReport) {
            $stem = '{0:D2}_{1}' -f $index, ($name -replace '[^a-zA-Z0-9._-]', '_')
            $csv = Join-Path $runFolder ($stem + '_files.csv')
            $refsCsv = Join-Path $runFolder ($stem + '_references.csv')
            $audit.ReportPaths += @($csv, $refsCsv)
        }
        $colors = @{}
        $audit.Summary = Get-Summary $audit -Detailed:$DetailedReport -ReportPath $summaryPath -Colors $colors
        Update-AuditProgress $audit 'Saving summary...' -Force
        Write-ReportText $summaryPath @($audit.Summary)
        if ($DetailedReport) {
            Write-ReportCsv @($audit.Rows) $fileColumns $csv
            Write-ReportCsv @($audit.References) $refColumns $refsCsv
        }
        Write-Console ''
        if ([Console]::IsOutputRedirected) {
            Write-Console $audit.Summary
        } else {
            $lineNumber = 0
            foreach ($line in ($audit.Summary -split '\r?\n')) {
                Write-Console $line $colors[$lineNumber]
                $lineNumber++
            }
        }
        if ($audit.ExitCode -gt $overall) { $overall = $audit.ExitCode }
    }
    if (-not $DetailedReport) { return $overall }
    $totals = @('HOTFIX CHECKER - combined totals',
        ('Executed by: ' + (ConvertTo-SafeText $audits[0].ExecutedBy)), ('Hotfixes reviewed: ' + $audits.Count))
    foreach ($label in $audits[0].Counts.Keys) {
        if ($label -eq 'Files excluded from coverage by name') { continue }
        $value = ($audits | ForEach-Object { $_.Counts[$label] } | Measure-Object -Sum).Sum
        if ($label -eq 'Files referenced only indirectly' -and -not $IncludeNested) { $value = 'Not checked (direct-only mode)' }
        if ($label -eq 'Unresolved references') {
            $value += ($audits | ForEach-Object { $_.Counts['Unsupported invocations'] } | Measure-Object -Sum).Sum
            $displayLabel = 'Unresolved / unsupported references'
        } elseif ($label -eq 'Unsupported invocations') { continue }
        else { $displayLabel = $label.Replace('scanned hotfix', 'scanned hotfixes') }
        $totals += $displayLabel + ': ' + $value
    }
    $totals += 'Incomplete / failed hotfixes: ' + @($audits | Where-Object { $_.ExitCode -eq 2 }).Count
    $totals += 'Overall exit code: ' + $overall
    if ($audits.Count -gt 1) {
        $runFolder = New-ReportFolder $reportRoot $timestamp 'Combined'
        $script:LastRunFolder = $runFolder
    }
    $combined = Join-Path $runFolder 'combined_summary.txt'
    $totals = ($totals + @('', 'Saved report', ('  ' + $combined))) -join [Environment]::NewLine
    Write-ReportText $combined @($totals)
    Write-Console "`n$totals"
    return $overall
}

# Dot sourcing exposes the functions to the built-in regression harness only.
if ($MyInvocation.InvocationName -ne '.') {
    $interactiveRun = (-not $HotfixPath -and -not $MasterPath -and -not $InputCsv -and -not $NonInteractive -and -not $Help)
    $script:LastRunFolder = ''
    $code = 2
    $previousEncoding = $null
    try {
        # An OEM code page can lose the build arrow and characters in SQL or paths.
        if ([Console]::IsOutputRedirected -and [Console]::OutputEncoding.CodePage -ne 65001) {
            $previousEncoding = [Console]::OutputEncoding
            [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
        }
        $code = Invoke-Checker
    }
    catch {
        $failure = $_
        Write-Console ('Check incomplete. ' + (ConvertTo-SafeText $failure.Exception.Message)) 'Red'
        # LastRunFolder is set only after the report destination passes all guards.
        # Preserve diagnostics there if an unexpected failure follows.
        if ($script:LastRunFolder) {
            try {
                $errorReport = Join-Path $script:LastRunFolder 'checker_error.txt'
                Write-ReportText $errorReport @(
                    ('INCOMPLETE / FAILED: ' + (ConvertTo-SafeText $failure.Exception.Message)),
                    $failure.ScriptStackTrace, 'Exit code: 2'
                )
                Write-Console ('Error details: ' + $errorReport)
            } catch { Write-Console ('Unable to save error details: ' + $_.Exception.Message) }
        }
    }
    finally {
        if ($interactiveRun -and -not $NoPause) {
            Write-Console "`nPress Enter to close this window."
            try { [void](Read-Host) } catch { Write-Console ('Unable to wait for input: ' + $_.Exception.Message) }
        }
        if ($previousEncoding) { [Console]::OutputEncoding = $previousEncoding }
    }
    exit $code
}
