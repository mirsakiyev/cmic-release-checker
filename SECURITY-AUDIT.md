# Hotfix Checker security review

Reviewed December 15, 2026 at commit `5d040b3d6e90e045e6d3a9a503949539241da509` on Windows PowerShell 5.1.19041.7940. The previous full review was October 15. The October 20 follow-up covered installer recovery. This review includes the December changes to master SQL edits, JIRA marker handling, reference parsing, reports, and coverage exceptions.

## Findings

| Priority | Finding | Status |
| --- | --- | --- |
| Medium | Standard reports can disclose script arguments or comments | Confirmed in source and an existing regression test |
| Medium | Other package files can change after master recovery fails | Confirmed in the audit control flow |
| Medium on case-sensitive storage | The master write boundary assumes case-insensitive paths | Conditional finding from source review |
| Low | The local distribution ZIP contains an older operator guide | Confirmed by comparing every archive member |

### Standard reports can disclose script arguments or comments

The checker retains the original source line for ordinary file calls. When a prohibited call is found, the default console and saved TXT print the whole line, including any arguments or trailing comment. An unterminated SQL literal or comment can also put its opening line into the default error message. Someone with access to a shared report could therefore see a credential or connection detail that an author included on such a line. The external-command redaction covers a different code path. The existing prohibited-call regression explicitly checks that an argument survives in the summary. The operator guidance on sensitive report contents currently singles out detailed reports. This review found the disclosure path and did not examine customer reports for exposed credentials. [Call capture](./Hotfix-Checker.ps1#L1224) · [Parse diagnostic](./Hotfix-Checker.ps1#L1281) · [Default summary](./Hotfix-Checker.ps1#L1679) · [Regression](./tests/Test-ProhibitedCalls.ps1#L72) · [Report handling guidance](./README.md#L516)

**Recommended change.** In the standard report, keep the source filename, line number, command and normalized target. For a parse error, keep the location and reason. Apply the same rule to console and TXT output. If detailed reports retain raw source, document their audience and verify with a harmless test marker that the marker stays out of standard output. [OWASP logging guidance](https://cheatsheetseries.owasp.org/cheatsheets/Logging_Cheat_Sheet.html#data-to-exclude)

### Other package files can change after master recovery fails

When a master ID update and its restoration both fail, the writer preserves a recovery copy and records that the master's contents could not be verified. That state suppresses the JIRA step. Hook and documentation renames still run, and an installer update can follow if the remaining master bytes are readable. The JIRA write failure handler also records an issue without propagating the same unverified state. The run reports an incomplete check, but recovery can now involve other package changes as well as the original master. The persistent-failure regression checks the exit code and backup. It does not assert that the other package files retain their original names and contents. [Recovery writer](./Hotfix-Checker.ps1#L512) · [Master ID failure](./Hotfix-Checker.ps1#L790) · [JIRA failure](./Hotfix-Checker.ps1#L868) · [Mutation order](./Hotfix-Checker.ps1#L1491) · [Installer gate](./Hotfix-Checker.ps1#L1515) · [Regression](./tests/Test-MasterCorrection.ps1#L240)

**Recommended change.** Propagate an unverified write from either master-edit path to one per-hotfix stop condition. Preserve the backup and issue the recovery report, then skip further mutations for that hotfix. Extend the existing recovery test to check hook names, documentation names, and installer bytes for both failure paths.

### The master write boundary assumes case-insensitive paths

The selected-master containment check compares path strings using `OrdinalIgnoreCase`. It runs before master editing, while inventory membership is checked afterwards. On storage that can distinguish names differing only by case, the comparison can conflate distinct directories. If a selected master resolves to a different directory and the operator can write there, the checker could modify a file outside the intended hotfix. This is a conditional finding. The checkout directory reported case sensitivity disabled. The review did not exercise this condition or observe an out-of-root write. [Path comparison](./Hotfix-Checker.ps1#L988) · [Master validation and write order](./Hotfix-Checker.ps1#L1485) · [Microsoft documentation on per-directory case sensitivity](https://learn.microsoft.com/en-us/windows/wsl/case-sensitivity)

**Recommended change.** Before the first mutation, establish that the opened master belongs to the intended physical root under the filesystem's actual comparison rules. An alternative is to reject unsupported case-sensitive locations before writing. Keep case-insensitive matching for the report's filename rules separate from authorization to modify a file.

### The local distribution ZIP contains an older operator guide

Before editing this report, the review compared all 60 file entries in the local `Hotfix-Checker.zip` against the checkout by SHA-256. The checker, launcher, tests, fixtures, README and then-current audit matched. Only `Hotfix-Checker-Guide.docx` differed. The archive passed its CRC check and contained no duplicate member names or unexpected files. This finding applies to the local archive reviewed here. Its SHA-256 was `9d960e44c013b8cd477c1c33e42642270c5b74a01efa089e5ff618c351def365`. The ZIP is ignored by Git. [Distribution instructions](./README.md#L22) · [Git ignore rules](./.gitignore)

**Recommended change.** Rebuild the ZIP from the intended release revision after the guide and audit are finalized. Compare its entries against a manifest for that revision before distribution.

## Verification

- **Regression suite.** The repository suite passed **3,202 assertions** with exit code 0, including real BAT and PowerShell launcher runs, rollback and recovery, JIRA placement, and external-command redaction. The final assertion verified the original fixture paths and hashes. Windows did not provide a distinct 8.3 short-name alias for the fixture, so that one alias check was skipped. Run the suite with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tests\Test-Checker.ps1`. [Regression harness](./tests/Test-Checker.ps1#L1530)
- **Execution boundary.** Windows PowerShell's parser found zero syntax errors and zero dynamic command names or invocation operators in the production script. Manual review of the launcher, fixed C# interop, method calls, and SQL text parser found no path that executes hotfix-supplied SQL, Perl, or shell commands. The BAT starts Windows PowerShell with a process-scoped execution policy. [Launcher](./Hotfix-Checker.bat#L5) · [Native path lookup](./Hotfix-Checker.ps1#L287) · [Microsoft execution policy documentation](https://learn.microsoft.com/en-us/powershell/module/microsoft.powershell.core/about/about_execution_policies?view=powershell-5.1)
- **Writes and recovery.** Master and installer updates open the existing file with exclusive sharing, compare the original bytes, create and verify a recovery copy outside the hotfix, and verify the replacement. The writer attempts restoration after a caught failure. Reports use create-new semantics. Directory races, unexpected termination, and storage loss remain relevant because the operation spans multiple files. [Protected writer](./Hotfix-Checker.ps1#L470) · [Report creation](./Hotfix-Checker.ps1#L331) · [Microsoft file-sharing semantics](https://learn.microsoft.com/en-us/dotnet/api/system.io.fileshare)
- **Release inputs.** A limited signature check across 17 tracked PowerShell, BAT, Markdown and CSV files found no matching private-key headers or common GitHub, AWS access-key ID or OpenAI key formats. The checked-in DOCX had no VBA project, embedded-object parts, or external package relationships. These checks have narrower coverage than a full secret-history or malware scan.

## Scope and remaining limits

This was a local defensive review of the working checkout and local ZIP. Runtime evidence comes from disposable fixtures. Live SMB shares, customer hotfixes, database deployment, case-sensitive storage, and power-loss recovery were outside the tested scope. Per-script size and nesting-depth limits still leave total inventory, parser memory, and report size unbounded across a run. No critical or high-severity finding was identified within this scope. The findings above remain open.

The October audit and its installer follow-up are preserved in Git at `cff289b:SECURITY-AUDIT.md`.
