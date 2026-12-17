# Test fixtures and expected results

Run `powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Test-Checker.ps1`
from the utility folder. Tests need Windows PowerShell 5.1, but no Pester or external
dependencies. They retain generated cases and reports outside fixture hotfixes in
`tests\.work`. Do not execute any fixture scripts yourself.

| Fixture | Mode | Discovered | Excluded | Eligible | Direct | Not direct | Indirect only | Analysis exit |
| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Hotfix one | Direct | 36 | 8 | 27 | 16 | 11 | Not checked | 2 |
| Hotfix one | Nested | 36 | 8 | 27 | 16 | 11 | 1 | 2 |
| Hotfix two | Direct | 2 | 1 | 0 | 0 | 0 | Not checked | 1 |
| Clean | Either | 2 | 0 | 1 | 1 | 0 | 0 if nested | 0 |
| Settings | Direct | 4 | 0 | 3 | 2 | 1 | Not checked | 1 |
| Settings | Nested | 4 | 0 | 3 | 1 | 2 | 0 | 2 |

The table describes call analysis. The generic fixture names also produce an
incomplete master ID correction (overall exit 2). Tests with matching folder
and master names exercise overall exits 0 and 1, both launchers, master SQL
edits, encoding preservation, no-op reruns and recovery from a partial write.
`Test-MasterCorrection.ps1` compares the full bytes of a master with mixed
SPOOL builds and quoted paths and verifies its hash and timestamp on a second run.

`Test-ReleaseBanner.ps1` reconstructs the AMA-23 regression with 206 correct
SPOOL filenames and 16 scattered AMA-22 references. It compares the corrected
master, the console and the detailed TXT, then checks SHA-256 and modification
time after a second BAT run. Smaller fixtures vary the stale builds, customer
lengths, banner rows, installer quotes, encodings and line endings. They also
cover misleading Perl text, inaccessible installers, invalid or ambiguous
declarations and green change reporting.

`Test-JiraCase.ps1` checks raw marker text, interactive input, prompt-free
reports, per-hotfix answers and a second run through the BAT launcher. It
compares bytes across encodings and line endings for placement above the last
active `SPOOL OFF`. It covers misleading commands, missing insertion points,
migration of old EOF markers, concurrent changes, rollback and a combined
ID correction and JIRA insertion.

`Test-ProhibitedCalls.ps1` exercises the BAT launcher and compares its console
output with the saved TXT. It covers direct calls in the selected master,
helper-only calls in both traversal modes, exact filename matching, missing
and allowed-missing targets, uncalled copies, cycles, and per-hotfix attribution.

`Test-VersionScriptCoverage.ps1` exercises all 31 approved version-script
prefixes with plain, `c`, and `s` revisions, including numeric IDs of different
lengths with a single DAR or OWKF prefix. For each of the 16 DA modules, it
also checks UIG update filenames with and without a revision. Its mixed fixture checks that the
console, TXT, and detailed coverage CSV identify only `jspsql\review_step.sql`.
Removing that file from the fixture must give zero uncalled files and exit 0.

`Test-CoverageExemptNames.ps1` verifies the supplied 430-name set and exercises
all 1,290 plain and prefixed forms through the recursive inventory. It also
checks DAR/OWKF version names, near misses, missing calls, zero-byte files,
and optional traversal of reachable exempt scripts. Its mixed launcher fixture
lists only `sql\review_me.sql` and passes once that file is removed.

`Test-CoverageDirections.ps1` checks exact names, all six build suffixes for
`01` through `09`, control files, UIG updates, and root-relative Java directories. It compares real
console, TXT and CSV output for allowed missing calls, supplied files and
near misses, and verifies traversal, zero-byte and prohibited-call checks.
Mixed-case `scidx.sql` is exempt only from the uncalled list. Missing calls,
supplied file resolution, zero-byte checks and lookalikes are tested separately.

`Test-OracleSource.ps1` uses disposable Oracle source and an inert client
stand-in. It checks procedure calls, function declarations, variable statements,
standalone buffer commands, and nested literal calls after `SET ESCAPE OFF`.
It records the paths passed to `Read-Script` in both traversal modes. A helper's
`HOST sqlplus` at line 82 must leave the default run clean and make the nested
run incomplete. The launcher tests check its location, omitted connection
arguments, and the absence of client or shell marker files.

`expected-hotfix-one.csv` specifies the exact eligible file rows, direct status,
nested status, matching method, and counts. Hotfix one's two missing calls are
`wrong\py_post.pb` and `missing.sql`; `dup.pb` covers both exact-name copies;
`&hotfix_script` is unresolved. `py_post.pb` and `same.sql` each have two direct
call sites. Nested mode adds two indirect call sites for `indirect.sql`, one cycle
back to the master, and a fourth repeated target. There are 22 direct file-match
records and 25 records with nesting. Multiple copies are separate matches to
the same source line; they do not imply execution of every copy. Commented,
output-only, SQL literal-only,
substring lookalikes, and unrelated scripts never contribute coverage.

Hotfix two must not match `py_post.pb` from Hotfix one. In Settings, nested
`SET SUFFIX` makes the extensionless master call unresolved and prevents guessing
between `.sql` and `.pb`. Direct-only mode does not inspect the child and uses its
documented default suffix assumption.

The harness also generates isolated cases for distinct `@`/`@@` path bases,
absolute/external paths, UNC targets, URLs, continuation and quoting errors,
unsupported content, malformed encodings, read locks, and junctions. It exercises
real child PowerShell/CMD processes for reports, combined totals, safe destinations,
master validation, master menus/manual entry, and interactive pause behavior.
It also selects master number 20 in a real child PowerShell process, checks that
the process stays alive after results or errors, and sends a separate Enter to
close it. Standard `SET DEFINE ON`/`OFF` must not erase literal file matches.
Folder-name master detection is checked with spaces and mixed case: Y must use
the detected file, N must allow a manually entered master, and blank/invalid
confirmation answers must re-prompt. A missing candidate keeps the numbered menu.

Normal runs must save exactly one `summary_HOTFIX.txt` per hotfix, with the same
summary displayed in CMD. Each hotfix gets its own `DATE_TIME_HOTFIX` folder.
`Test-ReportLayout.ps1` compares the complete mixed-fixture TXT against the
redirected BAT output. It checks optional-review counts, correction details,
warning priority, heading colors, and the report path. A second run retains
the observations and omits past corrections.
The harness verifies complete and incomplete counts, the full plain list
of uncalled files, separate multi-hotfix reports, unreadable masters, and
the absence of call traces/CSV files by default. Missing required master targets
produce exit 1 in normal mode, independently of folder-to-master coverage.
Repeated present targets alone still pass normal mode. Detailed-report
checks explicitly pass `-DetailedReport` and retain their original expectations.

The master call file check follows the existing coverage section in both report
modes. Cases cover all 97 allowed-missing entries, the VWT extension, case-insensitive whole
filenames, default `.sql` suffixes, `START`/`@`/`@@`, quoted arguments, explicit
paths inside and outside the hotfix, and targets with excluded extensions.
Multiple inventory copies count as one call per source line. Comments, SQL
literals, and output text never create missing calls. Supplied exception files
retain normal coverage; lookalikes, variables, and unknown suffixes cannot gain
an exception. Nested calls retain their existing diagnostics. Real CMD runs
verify exit codes, identical console/TXT sections, and `IgnoredMissing` evidence
in detailed reference CSVs. Read failures must never report successful presence.
Allowed absences stay out of optional review. Incomplete runs retain source
locations and reasons in the console and saved TXT.

Report naming cases cover the exact supplied hotfix name, Toronto daylight and
standard time, 12-hour AM/PM formatting, and numbered collisions that preserve
earlier reports. Installer cases preserve all bytes outside the active
`my $hotfix` value, including other variables, commented assignments, trailing
comments, UTF-8/Windows-1252, all supported Unicode BOMs, and LF/CRLF endings.
An already matching installer must retain its hash and modification time, even
when read-only. Missing or duplicate assignments must remain unchanged and
produce an incomplete result. Existing SQL fixture hashes must still match.
Additional security cases reject assignment examples in POD, data sections,
multiline strings and backticks; complex heredoc, regex, quote-operator and
format contexts must fail without modifying bytes. Unambiguous assignments
around documentation, strings, data markers, and CR-only line endings still
update correctly. Escaped quote/interpolation characters must round-trip and
already matching values remain unchanged. A competing read handle must block
writing, preserve the original bytes, and allow a successful retry after closing.
Success, failure, and retries must add no files inside the hotfix. Differently
cased input paths must retain the stored hotfix-folder spelling in installer
values and renamed files. Quote operators with word or next-line delimiters are
also rejected.

Fault injection truncates the installer during writing and verifies automatic
restoration of the original bytes and timestamp. A persistent write/restore
failure must retain a verified original copy outside the hotfix, report its path,
and return exit 2. An actual Windows ACL case denies creating sibling files and
deleting the installer while still allowing an update through the existing file.
An unsafe recovery location must be rejected before creating any directory or
writing installer bytes. These tests do not simulate physical disk failure or
connect to a live SMB server.

Installer retry tests cover invalid answers, repeated failures with Y then N,
success after releasing a lock, no duplicate final issues, and no repeated
inventory. Real interactive PowerShell checks Y/N prompt wiring, one final report,
and console/TXT agreement. A real noninteractive CMD run must return exit 2
without asking for input.

Installer import regressions use the supplied module/header declarations,
including `use Fcntl qw(:DEFAULT :flock);`, in the encoding/BOM cases and a real
CMD run. Only the `my $hotfix` value may change; patch settings, imports and the
remaining installer body stay byte-identical. CMD/TXT output must agree, no
staging/backup files remain on success, and reruns must preserve the hash and
timestamp. Namespaced modules, empty literal lists, whitespace and trailing
comments are supported. Multiline/malformed import lists and an import followed
by additional code are not blindly skipped; rejected syntax includes its source
line and column. Installer content is only read as text and is never executed.

Hotfix filename cases cover all five `.perl`/`.undeploy` suffixes, case-only
renames on Windows, unchanged bytes and modification times, and already matching
names. The inventory must see final names before resolving master calls. Backups,
`.pl` files, unrelated prefixes/suffixes, and nested files keep their names.
Duplicate suffixes and existing destination directories must not overwrite
anything; unrelated unambiguous suffixes can still be renamed. A `sql` junction
must not rename an external file. Real CMD runs verify all five resulting names,
matching console/TXT rename notes and quiet reruns.

Zero-byte checks include recursive paths, the selected master, ZIP/DOCX/bundle
and other extensions excluded from call coverage, and mixed-case `.pl`/`.perl`/
`.undeploy`/`.txt` exclusions. Nonempty files smaller than 1KB must not count.
Findings must return exit 1 even when master coverage passes. A complete clean
scan omits the zero-byte section. A skipped directory must be identified. Original file hashes must remain unchanged by this check.

Documentation cases pair the Nexus guide with matching MCC-05b and CLD-03
hotfix documents. Both runs must skip the rename without a documentation
warning or local file change. With both V12C and Nexus guides present, only a
misnamed hotfix DOCX is renamed. The tests compare filenames, bytes and
modification times and check that the second run makes no changes. An ambiguity
warning must list both eligible documents, including a similarly named Nexus
addendum. Tests also cover case-only renames, older hotfix
numbers, already matching names, Office lock files, nested documents, multiple
candidates, destination directories, and junctions. Empty renamed DOCX files
must appear in zero-byte output under their final name. Real CMD and detailed
runs verify zero-byte exit codes, saved/console summaries, and combined totals.

Security cases cover Unicode filename collisions, master/source identity, CSV
formula prefixes and quote/separator payloads, terminal escape and direction
controls, invalid-input result-line spoofing, report overwrite/hardlink prevention,
short-name report destinations, reserved devices before/after path normalization
and alternate streams, explicit size limits, and all five
supported Unicode BOMs. Fixture paths and hashes must remain unchanged.
The short-name boundary test queries Windows for the fixture's actual alias;
it does not assume an alias derived from the directory's old name. Filesystems
without a distinct short alias report that case as skipped.

Mapped-drive regressions verify that ordinary file/directory entries never
evaluate lazy LinkType/Target getters, while junction and cloud-placeholder
behavior is preserved. Long ordinary SQL lines retain subsequent calls, PROMPT
text remains ignored, and a real CMD run shows each checking stage without
changing its saved summary. These cases model metadata access; they do not
connect to a live SMB server.

Encoding regressions include a no-BOM Windows-1252 master with byte A0 near the
reported failure position and an accented target filename. Explicit strict
UTF-8 fails with a useful rerun command; automatic or explicit Windows1252
finds calls before and after
the offending byte. BOM overrides, source hashes, binary rejection, and actual
CMD argument forwarding are also checked.

Real interactive PowerShell, automated, and double-click CMD runs use per-file
Windows-1252 fallback without an encoding question. This preserves calls around
byte A0, source hashes, the final pause, and identical console/TXT summaries.
A no-BOM UTF-8 child retains its accented target and indirect call after its
ANSI master uses fallback. Explicit strict UTF-8 and malformed BOM-declared
Unicode still fail without changing encoding. The harness reads
the child process's console encoding so redirected accented output is decoded
correctly.

Parser regressions use the supplied TOR master pattern: multiline `EXECUTE
IMMEDIATE` SQL followed by package, UIG data, and JSR calls. Calls inside dynamic
SQL, UPDATE literals, alternate literals, and comments must never count; active
calls after these constructs must remain visible. Genuine unclosed literals or
comments report their opening line and source. SQL*Plus control/prompt text with
apostrophes cannot consume later calls. Exact duplicate basenames cover all
hotfix copies for bare master START/@ calls; explicit paths, @@ paths, substring
lookalikes, and nested path selection retain their separate expectations.
