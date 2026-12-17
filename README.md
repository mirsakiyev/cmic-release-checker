# Hotfix Checker

Checks which files in a hotfix folder are directly called by a selected SQL
master, then checks whether the files called by that master are present in the
hotfix folder. Before checking calls, it corrects the generated hotfix ID in the
selected master SQL script. It also synchronizes the installer's `my $hotfix` value with the
hotfix folder name and renames the five supported Perl/undeploy scripts inside
`sql` to match that name. It also checks for zero-byte files and renames the
hotfix DOCX in `documentation`, preserving the V12C and Nexus installation guides.
The BAT launcher starts the adjacent checker in Windows PowerShell. Interactive,
command-line, and CSV selections all use the same file audit. It reads SQL,
PL/SQL, hooks, and deployment scripts as data. It never runs them, launches a
database client, or connects to a database. **Local file changes** records edits
on disk, including changes to SQL text that a separate deployment might later use.

Every run checks the selected master for direct calls to
`create_z_audit_columns_trap_delete.pb`. A detected call prints
**PROHIBITED HOTFIX SCRIPT CALL** in the console and saved summary.

## Use

Extract `Hotfix-Checker.zip` to the folder where you want to keep the utility.
Keep `Hotfix-Checker.bat` and `Hotfix-Checker.ps1` together outside your hotfixes.
Double-click **Hotfix-Checker.bat**:

1. Enter a hotfix folder. Press Enter at the next empty prompt to continue.
   You can also enter more hotfix folders before the blank line.
2. The checker detects `sql\<hotfix folder name>.sql` and asks whether it is the
   master for this hotfix. Enter `Y` to use it. Enter `N` to choose another master
   by number or use `M` to enter its path. If no matching file exists, the manual
   selection menu appears automatically. Names are matched ignoring case.
3. If the selected master needs a JIRA hotfix case and has a closing `SPOOL OFF`,
   enter the JIRA build number for this hotfix or press Enter to skip it.
4. Read the result for each hotfix. Prohibited calls, incomplete checks, and
   zero-byte files appear before routine observations. The saved report path
   appears on the last line of each hotfix summary.

Encoding is automatic by default: Unicode BOMs take precedence; otherwise the
checker tries strict UTF-8, then Windows-1252 if UTF-8 decoding fails. It does
not ask an encoding question. Each fallback appears in the summary and applies
only to that file, so UTF-8 child scripts retain their decoding. The selected
master uses this same encoding for corrections. Use `-ScriptEncoding UTF8` to
require strict UTF-8.

The same summary appears in the CMD window and in a named file beside the utility:

```text
reports\DATE_TIME_HOTFIX\summary_HOTFIX.txt
reports\20261015_1215PM_V12-020-2-02N-HF-AMI-16\summary_V12-020-2-02N-HF-AMI-16.txt
```

`DATE` is `yyyyMMdd`; `TIME` is `hhmmAM`/`hhmmPM` using the current time in
America/Toronto, including daylight saving time. `HOTFIX` is the selected hotfix
folder name. Each selected hotfix gets its own folder and summary, including
multi-hotfix runs. If the folder already exists, `_2`, `_3`, and so on are added
to the folder name to preserve earlier reports. The window stays open so you can
read the result.

The console and TXT use the same wording and section order. In the terminal,
the hotfix ID is cyan, optional-review headings and totals are blue, and
prohibited or incomplete headings are red. The entire **Local file changes**
section is green, including both paths on each rename row. During interactive
startup, the title and the **Detected master** and **Checking hotfix** labels
are cyan. Their paths use the default foreground. The missing-JIRA notice is
yellow. Input prompts, instructions, and routine progress use the default foreground.
Redirected console output is plain
UTF-8. TXT and CSV files also contain plain text. Progress messages appear only in the console.

The optional-review total adds the number of uncalled files and the number of
unmatched master call sites. Each unmatched call has one row with its target
and master script line number. Repeated calls appear in source order.
A completed clean run says
`Check complete. No findings.` Empty sections are omitted. Local file changes
list only edits applied during this run. Detailed reports also include the
Windows username, reference evidence, and audit counts.

Example of a completed run with three items for optional review

```text
HOTFIX CHECKER
V12-023-2-02-HF-SPH-14
Master  sql\V12-023-2-02-HF-SPH-14.sql

Check complete. 3 items for optional review.

Files with no matching call in the master (2)
  jspsql\review_step.sql
  sql\review_alias.syn

Master calls with no matching file (1)
  example_patch_step.sql (master script line 87)

Local file changes
  Master SQL: updated 8 hotfix ID references
  Release banner: SPH UIG HOT FIX 14
  Release banner: Based on/Requires V12-023-2-HF-02
  SYS_CUSTOM_HOTFIX_CODE: set to V12-023-2-02-HF-SPH-14

Saved report
  C:\HotfixAudits\20261204_0300PM_V12-023-2-02-HF-SPH-14\summary_V12-023-2-02-HF-SPH-14.txt
```

## From CMD

```bat
Hotfix-Checker.bat -HotfixPath "D:\testing\V12-024-2-02-HF-ALC-03" -MasterPath "sql\V12-024-2-02-HF-ALC-03.sql" -NonInteractive
```

Use `-ReportDirectory "C:\HotfixAudits"` to change where the summary is saved.
Reports must be outside every selected hotfix. Existing reports are preserved.
Windows PowerShell 5.1 is required; no additional tools or modules are needed.

## What counts as called

- Only active `START` (`STA`/`STAR`), `@`, and `@@` calls in the selected master
  count. Comments, quoted SQL literals, and output commands do not count.
- Names match case-insensitively as whole filenames/paths, including quoted paths
  with spaces. A bare `START`/`@` filename in the master covers every exact-name
  copy across hotfix folders: `START aperror.dat` covers both `sql\aperror.dat`
  and `uig\sql\aperror.dat`. The summary notes this filename-presence match;
  it does not establish which copy SQL*Plus executes. Extensionless calls assume
  `.sql`.
- Direct-call coverage excludes the selected master, every copy of the prohibited
  script, the filenames and directories described below, and files
  ending in `.ear`, `.java`, `.war`, `.bc`, `.zip`, `.docx`, `.wft`, `.perl`, `.pl`,
  `.txt`, `.cmd`, `.sh`, `.bat`, `.undeploy`, `.properties`, `.jar`, `.deploy`, `.bundle`, or `.ctl`. These exclusions ignore case.
- Calls with explicit paths use exact path matching. `START`/`@` paths use the
  master folder by default; `@@` uses the calling script's folder.
  `-WorkingDirectory` overrides the `START`/`@` base. An explicit wrong path never
  falls back to a matching filename. Nested reads follow the resolved primary
  path; extra filename copies are not read by guessing their runtime location.
- Multiline SQL and `EXECUTE IMMEDIATE` literals stay within the SQL parser's
  quote state. START-looking text inside them never counts, and active calls
  after the closing quote remain visible. SQL*Plus prompts and control text
  cannot leave an open SQL literal that hides later calls.
- Oracle procedure calls (`EXEC`, `EXECUTE`, `CALL`), `FUNCTION` declarations,
  and PL/SQL variables such as `r number;` do not invoke script files.
  Standalone SQL*Plus `R` and `RUN` operate on the statement buffer and still
  require review. `SET ESCAPE OFF` permits subsequent literal calls to resolve,
  including in child scripts. Variable-built targets still require review.
- An external invocation such as `HOST sqlplus` in the selected master appears
  with its source file and line. In helpers, this diagnostic applies only with
  `-IncludeNested`. The checker omits its arguments from console, TXT, and CSV evidence.
  Static analysis cannot establish its downstream calls, so the result is
  incomplete even when all ordinary files match.
- Variables, ambiguous filenames, unsupported calls, read errors, and skipped
  links can leave the check incomplete. The summary gives the reason and
  available source evidence above routine observations.

### Expected version scripts

Version scripts can ship without a direct master call. The checker matches the
whole filename in any hotfix subfolder, ignoring case. The three SQL formats end with an
underscore, one or more revision digits, an optional single `c` or `s`, and `.sql`.

| Format | Approved prefixes | Examples |
| --- | --- | --- |
| DA prefix, hyphen, then one or more digits | `DA_BI`, `DA_CAM`, `DA_CB`, `DA_CF`, `DA_ECMDEV`, `DA_FCST`, `DA_FIN`, `DA_GCS1`, `DA_GG`, `DA_HCM`, `DA_INFRA`, `DA_JBJCPC`, `DA_NTGRTN`, `DA_PC`, `DA_TOOL`, `DA_WKF` | `DA_BI-888_1.sql`, `DA_CAM-10098_1c.sql`, `DA_TOOL-7006_1s.sql` |
| Optional single `DAR_` or `OWKF_`, then a two-digit prefix and one or more additional digits | `06`, `11`, or `13` through `25` | `0612345_2.sql`, `DAR_2486594_4.sql`, `OWKF_135_12s.sql` |
| Prefix, module, hyphen, then one or more digits | `DAR_`, `OWKF_` followed by a module starting with a letter and containing only letters and digits | `OWKF_ECMDEV-15974_1c.sql`, `DAR_CF-38207_1.sql` |

UIG updates use the same 16 modules as the DA prefixes above. The filename
takes the form `UIG_<module>_<id>.upd` or `UIG_<module>_<id>_<revision>.upd`.
The ID and revision each contain one or more digits. Examples include
`UIG_GG_13155.upd`, `UIG_ECMDEV_13155_1.upd`, and `uig_tool_42_12.UPD`.

These files stay in the inventory. The checker still reports an empty version
script or a missing version script called by the master. With `-IncludeNested`,
it follows resolved references in version scripts normally. Names such as `1286594_4.sql`,
`2686594_4.sql`, `DA_OTHER-123_1.sql`, and `2486594.sql` still require a
direct master call.

### Other files that can ship without a master call

`$script:CoverageExemptBaseNames` in `Hotfix-Checker.ps1` contains 430 base
filenames. Each qualifies as written or with one leading `DAR_` or `OWKF_`.
The checker compares the entire leaf filename in any subfolder, ignoring case.
Examples include `ai.syn`, `DAR_ai#.vw`, `OWKF_JSR_JC.vw`, and
`DAR_dbdefine_verify_HF2.sql`. Names such as `OWKF_JSR_NEW.vw`,
`DAR_ai_custom.tab`, and `DAR_OWKF_ai.syn` still need a direct master call.

The checker also skips the following when looking for uncalled files. All
comparisons ignore case.

- The exact filenames `arcon.sql`, `aridx.sql`, `sddata_hcm_lovs.sql`, `jccon.sql`,
  `apidx.sql`, `jcidx.sql`, `scidx.sql`, `CMIC_DUMMY_ROW_TN.tab`, and `cmic_client_license_pool_tn.tab`.
- Filenames ending in `-NN_cf.sql`, `-NN_cmic_bi.sql`, `-NN_cmic_wf.sql`,
  `-NN_jsd.sql`, `-NN_jsr.sql`, or `-NN_uig.sql`, with `NN` from `01` through `09`.
- Files anywhere under the hotfix root's `media\java\` and `uig\java\`
  directories. Sibling directories such as `media\javascript\` retain normal coverage.

These exemptions apply only to direct-call coverage. The inventory, zero-byte
check, and nested traversal use the actual filenames. A call to `DAR_ai.syn`
still counts as missing if the package contains only `ai.syn` or `OWKF_ai.syn`.

## Master calls missing from the hotfix

The second check uses the same active-call parser and path matching rules as the
coverage check. It checks direct calls in the selected master against the entire
recursive hotfix inventory, including targets whose extensions are excluded from
the first check. Each call line counts once, even if its filename matches several
copies. Missing required calls include the target and master line number.
Explicit paths must match their path within the hotfix; targets outside the
hotfix also count as absent from it. External locations are never searched.

For direct `START`, `@`, and `@@` master calls, an absent target may have the
extension `.vwt` or an exact filename in `$script:AllowedMissingCallTargets`,
including `uig_grants_to_jss.sql`, `img_debug_configuration.trg`, `ue_maintain.pb`,
and `ue_maintain.ps`. The checker compares the normalized target
ignoring case, including for path-qualified calls. Extensionless calls such as
`ptfcompx` assume `.sql`. Allowed absences contribute to the detailed **Allowed
missing calls ignored** count and stay out of optional review. A supplied file
still follows the ordinary uncalled-file rules.

Comments, output text, and SQL string literals do not count as calls. Dynamic or
malformed targets, unsupported invocations, and unknown suffixes still require
review; the exception list does not turn an uncertain call into a pass. A read
error or incomplete inventory makes the presence result provisional.
Unresolved calls and unreadable scripts appear under **Incomplete checks** with
the source location and available evidence. Detailed reference CSVs also
retain the `IgnoredMissing` status for allowed absences.
`-IncludeNested` retains its existing nested diagnostics; the new section and
its exceptions apply only to calls in the selected master.

## Prohibited hotfix script call

Remove any direct call to `create_z_audit_columns_trap_delete.pb` from the
selected master before deployment. The checker matches the complete filename
ignoring case in active SQL*Plus `START`, `STA`, `STAR`, `@`, and `@@` calls.
Quoted paths, arguments and the compiler's trailing semicolon are supported.
The warning applies even when the target is absent or its absence is allowed.
An uncalled copy can ship in the package. Comments, `PROMPT` output, SQL string
literals and similar filenames do not trigger the warning.

The console and saved TXT identify the hotfix, master's relative path, line
number and detected call. Each selected master is checked independently.
A confirmed direct call gives exit 1 in an otherwise complete run. If another
check is incomplete, the warning stays visible and exit 2 takes precedence.

By default the checker resolves the master's calls against the inventory.
Only `-IncludeNested` opens resolved helpers for general script-call analysis.
A helper's reference can appear in detailed nested results without triggering
the prohibited-call warning. A helper's `HOST` command can make the nested
analysis incomplete. It has no effect on a direct-only run.

## Optional details and automation

`-DetailedReport` enables the previous full text reports, files/reference CSVs,
and combined totals. Detailed summaries also use `summary_HOTFIX.txt` inside
each hotfix's named folder. Multi-hotfix detailed runs save combined totals in
a separate `DATE_TIME_Combined` folder. These details are optional; normal runs
save only one summary TXT per hotfix. `-IncludeNested` adds nested reference diagnostics to coverage, but files called only
indirectly still have no direct call in the master.

For multiple hotfixes from CMD, use `-InputCsv inputs.csv` with columns
`HotfixPath,MasterPath,WorkingDirectory` (the last column is optional).
PowerShell callers can pass paired arrays to `-HotfixPath` and `-MasterPath`.
Detailed output CSVs identify the checked folder with the `HotfixRoot` column;
missing/external targets use the `MissingInHotfix` and `OutsideHotfix` statuses.
Use `-ScriptEncoding Default` for legacy Windows ANSI scripts using the laptop's
active code page. Use `-ScriptEncoding Windows1252` when the source is known to
use Western Windows-1252, regardless of the laptop's locale. The default
`-ScriptEncoding Auto` uses the per-file UTF-8/Windows-1252 fallback above in
both interactive and automated runs. Explicit encoding options apply to every
no-BOM script; they disable fallback. Unicode BOMs always take precedence, and
malformed BOM-declared Unicode remains an error.
`-NoPause` disables the final wait when
running the PowerShell script interactively. `-Help` lists parameters.

If a mapped drive is slow, use `Hotfix-Checker.bat -Verbose` to show each folder
being scanned and each script being read. The last message identifies the
operation waiting on Windows or the server. Ordinary files are checked without
querying PowerShell's extra link metadata; junctions and symbolic links still
retain their safety checks. A disconnected or unresponsive share can still wait
for Windows network timeouts.

## Security and limits

The checker treats hotfix scripts as data. It never evaluates variables or runs
their commands. Report locations are checked against Windows filesystem paths,
including short-name aliases, and checked again before each write. Reports use
fresh folders and refuse to overwrite existing files or hardlinks.

Terminal controls and invisible direction markers are shown as `\uXXXX` escapes.
Formula-like values in detailed CSVs receive a visible `text:` prefix; downstream
CSV consumers must account for that prefix. The checker can update the selected
master and installer, and rename the supported hooks and hotfix document.

## 0KB files

The checker scans the whole hotfix recursively for files with an exact size of
zero bytes. Only `.pl`, `.perl`, `.undeploy`, and `.txt` extensions are ignored,
without regard to case. The separate master-call coverage exclusions do not
apply to this check: empty ZIP, DOCX, Java, bundle, and other files still count.
The selected master is also checked. Nonempty files smaller than 1KB do not count.

Both summary modes list each zero-byte file by its relative path under
**Zero-byte files**. This section appears only when findings exist. They return
exit code `1`, even when both master-call checks pass. If part of the folder
cannot be scanned, the summary identifies the result as incomplete instead of
claiming that no zero-byte files exist. This check does not modify any files.

## Documentation filename

The checker looks directly inside `HOTFIX\documentation`. It skips these exact
filenames, ignoring case, even when both guides are present.

- `Hotfix Installation Instructions for V12C.docx`
- `Hotfix Installation Instructions for Nexus.docx`

Both guides keep their names, contents, and modification times. The checker also
skips Office `~$` lock files and documents in subfolders.

If one eligible DOCX remains, the checker renames it using the full hotfix folder
name and lowercase `.docx`. For example, an older document in
`V12-024-2-02-HF-MCC-05b\documentation` becomes `V12-024-2-02-HF-MCC-05b.docx`.
The rename preserves contents and modification time. An exact match, a folder
containing only guides, or a missing documentation folder produces no rename or
local file change entry.

If multiple candidates remain, the incomplete-check warning lists those filenames
and the run returns exit code `2`. A destination conflict also produces an
incomplete result. The checker skips symbolic links and junctions. Renaming
happens before inventory, so the file checks see the final name. Empty DOCX
files, including either guide, still count in the separate 0KB check.

## Hotfix script filenames

Before scanning the hotfix, the checker looks directly inside its `sql` folder
for files beginning with `V12-` (ignoring case) and ending with one of these suffixes:

- `.aftercopy.perl`
- `.beforecopy.perl`
- `.beforedeploy.perl`
- `.last.perl`
- `.undeploy`

Each matching file is renamed to `HOTFIX` plus its suffix. For example,
`v12-023-2-02-hf-ama-01.aftercopy.perl` becomes
`V12-023-2-02-HF-AMA-21.aftercopy.perl` when the hotfix folder is
`V12-023-2-02-HF-AMA-21`. The hotfix name uses the hotfix folder's casing, and
the suffixes use the lowercase spelling above. Case-only differences are fixed.

File contents and modification times are preserved. Already matching names and
absent suffixes are skipped. Other suffixes, `.pl` files, backups, unrelated
prefixes, and files in subfolders are left alone. Renames appear in the summary
only when a name actually changes. The audit checks the corrected master
against the final filenames.

If more than one file matches a suffix, or its destination already exists, those
files are preserved and the run reports an incomplete result with the reason.
Other unambiguous suffixes can still be renamed. Symbolic links and junctions
are not followed for renames.

## Selected master hotfix ID

Rename the folder and its master SQL file to the intended hotfix ID before
running the checker. For example, select `sql\V12-023-2-02-HF-SPH-14.sql` in
the `V12-023-2-02-HF-SPH-14` folder. The final build token accepts one or more
digits followed by an optional ASCII letter. The checker uses the folder's exact
spelling, including leading zeros and letter case (for example, `05b` or `10B`).
The master's filename must match that ID ignoring case. Only the selected
master is edited, even with `-IncludeNested`.

The checker prepares the following changes together:

- In each active `SPOOL` command writing a TXT log named for the same hotfix
  family, replace the filename's final build with the folder's exact build.
  For example, `SPOOL "logs/V12-024-2-02-HF-ALC-02.TxT" APPEND` becomes
  `SPOOL "logs/V12-024-2-02-HF-ALC-10b.TxT" APPEND` for build `10b`.
  The directory and the rest of the filename keep their original spelling.
- Elsewhere in the master, replace every complete ID with the same family
  prefix, ignoring case. For `V12-023-2-02-HF-AMA-23`, builds `01`, `02`, `22`,
  `01b` and `100` all become `23`, even in the same file. This includes
  TIMESTAMPER statements, messages, SQL literals, upgrade descriptions and
  final output instructions. Other customers, releases, standard hotfix IDs,
  partial identifiers such as `AMA-22-extra` and standalone numbers stay intact.
- Set the single literal `SYS_CUSTOM_HOTFIX_CODE` in the SET list of an active
  `UPDATE da.sysopt` to the full target ID, even if the literal is empty.
  Comments, quoted examples and WHERE predicates cannot supply this assignment.
- If a UIG HOT FIX release banner is present, take the customer and build
  from the folder. Keep the CMiC release text and adjust horizontal padding
  to align the right border. Tabs use eight-column stops. An unusually narrow
  row can expand to fit the label. A missing banner is left out.

For example, the folder `V12-023-2-02-HF-AMA-23` supplies `AMA` and `23`.
The checker reads the prerequisite separately from the active declaration in
`v12hotfixinstall\v12hotfixinstall.pl`, relative to the hotfix folder.

```perl
my $standardHotfixHasToBeInstalled = "v12-023-2-hf-02";
```

The checker accepts either quote style and displays the literal in uppercase.
It updates an existing prerequisite, fills an empty row just below the release
or inserts a row there, preserving other banner content.

```sql
PROMPT -- ==========================================================================
PROMPT -- ==========================================================================
PROMPT -- ==                                                                      ==
PROMPT -- ==  CMiC Software Release v12-023-2                 AMA UIG HOT FIX 23  ==
PROMPT -- ==                                   Based on/Requires V12-023-2-HF-02  ==
PROMPT -- ==========================================================================
PROMPT -- ==========================================================================
```

If the installer is absent or unreadable, or the declaration is missing,
ambiguous, invalid or unsafe to parse statically, the checker keeps any
existing prerequisite and explains why under **Analysis notes**. It never
guesses a prerequisite or executes Perl. Validated master corrections still
proceed. This note alone does not change the exit code. The separate
[installer hotfix name](#installer-hotfix-name) check still applies.

**Local file changes** lists only edits made during this run. Each changed
ID counts once, including a matching stale ID in `SYS_CUSTOM_HOTFIX_CODE`.
The assignment and each changed banner row also show their new values.
A master name mismatch, unrecognized build, or missing or ambiguous required
SQL assignment prevents the ID correction and makes the run incomplete
(exit `2`). Other checks still run. This also applies to manually selected
masters and CSV input.

After validation, the checker applies the ID changes in one protected update
before inventory and call analysis. It preserves the encoding, BOM, line
endings and final newline state. An already correct file keeps its timestamp.
The same exclusive write, SHA-256 verification and rollback used for the
installer protect the master. If restoration fails, the report identifies the
`master-original-*.bak` recovery file outside the hotfix.

## JIRA hotfix case in the selected master

The checker searches the complete original text of each master line for
`JIRA HOTFIX CASE is BUILD-`, ignoring case and allowing spaces or tabs between
words. Comments and `PROMPT` lines count, including markers after `EXIT`.
The suffix may contain anything or be empty. Comments, alternative formatting,
duplicates and placeholders such as `BUILD-XXXXX` count as recorded cases.
A bare `BUILD-12312` or a marker in a helper cannot satisfy the master check.

When the marker is missing and the master has an active `SPOOL OFF`, the
interactive launcher identifies the hotfix and displays the following prompt.

```text
JIRA hotfix case is missing from the master script.
Enter the JIRA build number (e.g. 12312 or BUILD-12312), or press Enter to skip:
```

Enter digits or a `BUILD-` prefix followed by digits. The checker inserts the
marker directly above the last active `SPOOL OFF`. For example, entering
`build-00123` produces these lines in a master that ends with `EXIT`.

```sql
PROMPT JIRA HOTFIX CASE is BUILD-00123
SPOOL OFF
EXIT
```

The command can use mixed case, indentation, spaces or tabs. Occurrences in
comments, `PROMPT` output and SQL literals are ignored. If the marker is missing
and there is no active command, the checker skips the prompt and reports
`JIRA marker could not be inserted: no SPOOL OFF found in the master script`.
Pressing Enter or ending input skips insertion. Supplied paths, CSV input and
`-NonInteractive` runs report a missing case without prompting. A missing case
alone gives exit `1` and is separate from the optional-review count.

All modes automatically move a marker left at EOF by the previous checker
when it is the only marker, is the last nonblank line, and exactly matches
`PROMPT JIRA HOTFIX CASE is BUILD-` followed by digits after the last active
`SPOOL OFF`. The move keeps the recorded number, including leading zeros.

Both edits use the master after ID correction and preserve the spool command,
subsequent lines, encoding, BOM, blank lines and final-newline convention.
The marker takes the spool line's ending, using the preceding separator if the
spool line ends at EOF. The protected writer verifies the edit before
**Local file changes** reports it as inserted or moved. A read or write failure
gives exit `2`.

## Installer hotfix name

When a readable master is checked, the checker looks for
`HOTFIX\v12hotfixinstall\v12hotfixinstall.pl`. If present, it updates only the
value of the active literal assignment to match the hotfix folder name:

```perl
my $hotfix = "V12-020-2-02N-HF-AMI-16";
```

An already matching value leaves the file's bytes and modification time unchanged.
A missing installer is skipped. Comments, other variables, whitespace, line
endings, the encoding, and any byte-order mark are preserved. The checker does
not execute the Perl file. An actual edit is noted in the summary.

Installer updates create no temporary, backup, or staging files anywhere inside
the hotfix. The checker opens the existing installer for exclusive read/write
access, checks that its original bytes still match, and saves a flushed,
SHA-256-verified recovery copy in the run's report folder **outside all scanned
hotfixes**. It then writes and verifies the new content through the same open
handle. This avoids `File.Replace` and its additional delete/rename and ACL-merge
permission requirements on mapped/network drives. File permissions are preserved;
read-only attributes and access controls are not changed.

If writing fails, the checker automatically restores and verifies the original
bytes before releasing the handle. Recovery copies are deleted after success or
verified restoration. If restoration also fails, the original recovery copy stays
in the report folder and its exact path is reported; restore it before running
the update again. A forcibly stopped process, power loss, or disconnected share
can interrupt writing before restoration; the external recovery copy is retained
in that situation. No recovery artifact is written in the hotfix folder.

In the interactive workflow (including double-clicking the BAT), a failed update
shows the reason and asks `Retry only the installer update step? (Y/N)`. Close any
process holding the file open or resolve its write permissions, then enter `Y`.
Another failure offers the same choice again. `N` continues with an incomplete
installer result; a successful retry clears the earlier installer failure. The
inventory, master checks, and filename changes are not rerun. Supplied paths,
CSV input, and `-NonInteractive` runs remain prompt-free and return exit `2` on
failure. Failed restoration or recovery-copy cleanup requires reviewing the
reported recovery path instead of an automatic retry.

If the installer cannot be updated, or the checker cannot find exactly one
literal `my $hotfix` assignment, the run reports the reason and exits with `2`.
It does not guess which assignment to change or write through symbolic links,
junctions, or hardlinks. Installer decoding recognizes
Unicode BOMs, otherwise UTF-8 with a Windows-1252 fallback, independently of
the SQL `-ScriptEncoding` setting.

Assignments inside ordinary comments, POD documentation, multiline quoted
strings, and `__DATA__`/`__END__` sections are not active assignments. Escaped
quotes in the value are supported. Complete one-line imports of literal symbol
names and tags, such as `use Fcntl qw(:DEFAULT :flock);`, are recognized without
loading the Perl module. The import list must use parentheses and contain only
letters, digits, underscores, colons, spaces or tabs; a trailing comment is
allowed. The guard does not skip arbitrary `use` statements or extra code.

The edit guard is conservative: if other complex
Perl syntax such as a regex, quote operator, heredoc or format occurs before a
potential assignment and cannot be safely classified, it leaves the installer
unchanged and reports the source line/column and that a manual update is needed.
This is a static check,
not a full Perl parser. Only context through the last potential assignment
needs inspection; ordinary code after it does not prevent an update.

Installer values, renamed hook/DOCX files, and report names use the hotfix
folder's stored spelling, even if its input path uses different capitalization.

Each parsed script is limited to 64 MB by default. Use `-MaxScriptSizeMB 128` for
larger legitimate scripts. Exceeding the limit produces an incomplete result.
Detailed reports include source lines and arguments: keep them in a folder you
control. See [SECURITY-AUDIT.md](SECURITY-AUDIT.md) for the review and remaining
limitations, including concurrent filesystem changes and large directory trees.

Default exit `0` means the master contains a JIRA marker and the file and call
checks have no findings. A missing marker, prohibited direct call, reportable
zero-byte file, or ordinary coverage finding gives exit `1`. An incomplete or
failed check takes precedence with exit `2`. An allowed absence excuses only the
missing file. The highest code wins for multiple hotfixes. In detailed mode,
nested missing targets, repetitions, and cycles can also produce `1`.

## Verification

```bat
powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Test-Checker.ps1
```

Tests cover parsing, direct versus indirect calls, exclusions, safe reports,
matching CMD/TXT summaries, separate reports for multiple hotfixes, error handling, and
keeping the interactive window open. They also cover missing master targets,
the allowed-missing rules, exact filename matching, and independent results for
the two checks, report naming/collisions, installer edits with encoding,
line-ending, and no-op preservation, and hook renames with case normalization,
content preservation, and conflict handling. Further cases verify recursive
zero-byte results, the four ignored extensions, and DOCX renames that preserve
the V12C and Nexus installation guides. See `tests\README.md`. Generated test
reports stay under `tests\.work`, outside the fixture hotfixes.
