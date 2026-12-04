# Hotfix Checker security review

Reviewed October 15, 2026, on Windows PowerShell 5.1.19041.7802.
Scope: `Hotfix-Checker.ps1`, the CMD launcher, report generation, permitted
hotfix changes, the regression harness/fixtures, and the distributable ZIP.
The utility, documentation, prompts, input/output schemas and test fixtures use
Hotfix Checker naming. Validation runs the renamed BAT/PowerShell pair with
`HotfixPath` inputs, `HotfixRoot` output columns and the updated status names.
This replaces the October 12 review, whose GUID report names and read-only
hotfix behavior no longer described the current utility.

This was a local source review and regression assessment. No critical or
high-severity issue was identified in the reviewed code. This is not a security
certification, a database deployment test, or an audit of hotfix SQL/Perl code.
Actual customer hotfixes and a live SMB server were not exercised in this review.

October 20 implementation follow-up: installer updates now use an exclusive
read/write handle on the existing file and a verified recovery copy in the
report folder outside every hotfix. This removes sibling staging files and the
`File.Replace` operation involved in reported mapped-drive access errors.
Interactive failures support retrying only this step with Y/N. The updated
regressions cover restricted create/delete permissions, partial-write recovery,
and retry behavior; this follow-up is not a new independent security audit.

## Findings addressed in this review

| Finding | Impact and evidence | Updated behavior |
| --- | --- | --- |
| Installer examples mistaken for active code | Medium integrity risk. Four isolated reproductions put the only apparent `my $hotfix` assignment inside POD, a data section, a multiline string, or a heredoc. The previous updater modified each example and reported `Updated`. | Ordinary comments, POD, multiline quoted strings/backticks, and data/end sections do not count as active assignments. Complex contexts such as heredocs, regexes, quote operators and format bodies before a potential assignment cause an explicit failure without rewriting bytes. Exactly one supported active literal assignment is required. Escaped quote delimiters are supported. |
| Installer write interrupted | In-place writes can expose partial content if execution or storage fails. No physical disk failure was simulated. | Before writing, acquire exclusive read/write access, recheck SHA-256/length, and flush and verify an original recovery copy outside all hotfixes. Write and verify through the same handle. A caught write failure automatically restores and verifies the original; failed restoration preserves the external recovery copy and reports its path. No sibling files or delete/ACL-merge permissions are required in the hotfix. Abrupt termination can still leave partial content requiring manual recovery. |
| Input capitalization used as hotfix name | Functional correctness issue. A lowercased path to a mixed-case folder generated a lowercased hotfix name. Windows Get-Item.Name also echoed that input casing. | Resolve the stored folder spelling through a metadata handle and use it for installer values, hook/DOCX filenames, and report names. The regression checks all three mutations through a differently cased input path. |

Follow-up compatibility correction: the initial context guard also rejected the
valid `use Fcntl qw(:DEFAULT :flock);` import in the supplied installer header.
It now recognizes complete one-line `use Module qw(...)` statements containing
only literal symbol/tag names. The whole statement must match; malformed or
multiline lists and trailing executable code do not gain an exception. Imports
are never loaded or evaluated. Other rejected constructs now identify the source
line and column. The supplied header is covered by encoding/BOM tests and a real
CMD update/rerun that verifies only the hotfix value changes.

The installer context guard deliberately supports a limited static subset of
Perl. It is not a Perl compiler, does not determine runtime reachability, and
cannot prove the behavior of arbitrary Perl. Complex or unusual installers
should be reviewed manually when the guard reports that it cannot safely edit
them. Ordinary code after the last potential assignment does not block editing.

## Controls verified

- **Hotfix content stays data.** No SQL, Perl, shell commands, substitution
  variables, or expressions from a hotfix are executed. Unsupported/dynamic
  calls remain unresolved instead of being evaluated. Add-Type compiles only
  fixed application-owned C# for Windows path metadata.
- **Bounded reads and conservative analysis.** Script bytes are size-checked
  before allocation (64 MB by default, configurable up to 1024 MB), read while
  denying writers, decoded strictly with explicit BOM handling, and checked for
  NUL/binary content. Auto mode has the documented per-file Windows-1252
  fallback. Nested traversal stops at cycles and depth 128. Unknown settings or
  incomplete parsing produce exit 2 instead of an unqualified clean result.
- **Filesystem boundaries.** Reports and the utility must stay outside every
  hotfix, with physical Windows path checks covering short-name aliases.
  Paths reject device namespaces/reserved names, alternate data streams,
  drive-relative forms and controls. Junction/symbolic-link paths are rejected
  for mutations and reports; linked hotfix entries are not followed for
  coverage. OneDrive placeholders retain their existing supported behavior.
- **Write protection.** New reports use exclusive CreateNew, refuse overwrite
  and existing hardlinks, and recheck locations before writing. Named report
  folder collisions get numbered suffixes. Installer edits refuse hardlinks,
  do not touch already matching files, and report read-only/sharing failures.
  Script/DOCX renames preserve contents and modification times, refuse name
  collisions/ambiguous candidates, and stay in their direct target directories.
- **Report safety.** Terminal escape/direction controls are displayed as
  `\uXXXX`. CSV data is quoted and formula-like values receive `text:` prefixes.
  Structured fields cannot inject extra summary result lines. The parser drops
  external-command operands before creating references, including credentials
  supplied to `HOST sqlplus`. Other reported script calls can include source
  text and arguments. Reports inherit the report directory's access controls.
- **External targets.** Calls outside a hotfix are recorded without reading or
  fetching their targets. Explicitly supplied UNC hotfix/report locations
  still use Windows network filesystem access with the current user's rights.
  The CMD launcher starts the installed Windows PowerShell with NoProfile and a
  process-local execution-policy argument; it does not change machine policy.

## Functional verification

The updated regression harness passed **1,137 assertions** on October 20 on
Windows PowerShell 5.1. This includes real child CMD/PowerShell processes, not only
function-level checks. It exercises:

- Both coverage directions, all 93 supplied allowed-missing entries (92 unique
  normalized filenames), exact/case-insensitive matching, duplicated basenames,
  explicit paths, direct/nested modes, unsupported calls and line diagnostics.
- Separate DATE_TIME_HOTFIX folders and summary_HOTFIX.txt files, collision
  preservation, Toronto AM/PM dates, Executed by, boxed headings, console/TXT
  agreement, detailed CSVs and combined totals. Default output omits ignored
  filenames and the removed manual-review listing.
- Installer changes across UTF-8/Windows-1252 and Unicode BOMs, unchanged
  surrounding bytes/line endings, no-op timestamps, escaped quotes, embedded
  examples, ambiguous content, word/next-line quote delimiters, read-only/linked
  files, blocked writing, restricted create/delete permissions, partial-write
  restoration and external recovery, and interactive step-only retries.
- All five hook renames, final inventory names, case-only renames, ambiguity,
  destination conflicts, byte/timestamp preservation and junction rejection.
- DOCX renaming while preserving installation instructions, Office lock files
  and nested documents; exact zero-byte detection with only the four requested
  exclusions; incomplete scans; normal/detailed exit codes and combined totals.
- Malformed encodings, locked/oversized files, Unicode comparison collisions,
  malicious report data, path aliases/devices/streams, overwrite/hardlink
  protection, interactive master selection/confirmation, pauses and error exits.

Fixture paths and SHA-256 hashes are checked before and after the suite.
The security, installer-import, and installer recovery/retry cases add 147
assertions to the 990-assertion baseline, including 32 for import compatibility.
AST inspection found no syntax errors, dynamic invocation operators, dynamic
command names, or commands for expression execution, downloads, remote sessions,
process launching or persistent policy changes in the PowerShell checker.
A limited scan of the checker, launcher and README found no common private-key,
GitHub token, AWS access-key or OpenAI secret-key patterns; this is not exhaustive
secret detection. The fixed native API and all file mutation sites were also
reviewed manually.

The distributable ZIP is rebuilt from the source/docs/tests/fixtures. Every entry
is compared with its source by SHA-256 before publishing the archive. Generated
reports, test scratch data, and actual hotfixes are excluded.

## Remaining limits

- Path checks and operations are separate. A hostile process with permission to
  replace files or parent directories can still race them. The installer denies
  competing read/write/delete handles during its final check and write, but
  this does not lock the whole directory tree. Run on
  folders and report locations you control and avoid concurrent modifications.
- Inventory, parsing and renaming are not one filesystem transaction. Results
  describe the accessible snapshot. Successful permitted mutations are retained
  if another check later fails. Exit 2 requires reviewing the reported reason.
- Installer updates require exclusive read/write access and an accessible
  recovery destination outside every hotfix. Tests cover local success,
  sharing/read-only failures, denied sibling creation/deletion, and injected
  partial-write/restore failures, not power loss, disk exhaustion, every network
  server, or all filesystem drivers. Caught write failures attempt restoration;
  abrupt termination or storage disconnection may leave partial installer bytes
  and an external recovery copy. Recovery is manual if restoration cannot run
  or fails. No extra files are created inside the hotfix, and no disk-durability
  guarantee is claimed. Artifacts from older checker versions are not deleted
  automatically because they may contain an unrecovered original.
- Per-script/depth limits do not set a total CPU/memory/inventory budget. Large
  trees, CSV inputs, long lines and detailed reports can consume resources.
  SMB operations can wait for Windows network timeouts. ACLs, ownership, and
  arbitrary reparse providers are not an operating-system sandbox.
- Static filename coverage does not prove which duplicate SQL*Plus executes,
  runtime SQLPATH/substitution behavior, deployment success, SQL correctness,
  database authorization, or the safety of the deployed scripts themselves.

## Primary references

- [Microsoft File.Replace](https://learn.microsoft.com/dotnet/api/system.io.file.replace)
  and [ReplaceFileW](https://learn.microsoft.com/windows/win32/api/winbase/nf-winbase-replacefilew)
  describe replacement, metadata and filesystem failure conditions.
- [Perl syntax](https://perldoc.perl.org/perlsyn) and
  [Perl quoting operators](https://perldoc.perl.org/perlop#Quote-and-Quote-like-Operators)
  describe comments, embedded documentation, strings and heredocs.
