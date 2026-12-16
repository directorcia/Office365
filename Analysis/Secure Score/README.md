# Microsoft 365 Secure Score extract

`o365-secure-score-extract.ps1` reads Microsoft 365 security posture through Microsoft Graph and writes it to local UTF-8 JSON for review or AI analysis. It does not change the tenant.

Full guide: [Extract Microsoft 365 Secure Score information](https://github.com/directorcia/Office365/wiki/Extract-Microsoft-365-Secure-Score-information). Run `Get-Help ./o365-secure-score-extract.ps1 -Full` for the complete parameter help.

## Files

| File | Purpose |
| --- | --- |
| `o365-secure-score-extract.ps1` | The extract script. |
| `prompt-short.txt` | Short AI prompt: quick summary of the export. |
| `prompt-long.txt` | Long AI prompt: detailed analysis and remediation plan. |
| `prompt-asd.txt` | AI prompt: compare against the ASD Blueprint for Secure Cloud. |
| `prompt-e8.txt` | AI prompt: compare against the ASD Essential Eight. |
| `../../tests/o365-secure-score-extract.Tests.ps1` | Offline Pester 5 tests. |

Each prompt starts with the same data notes: use the members-only MFA figures, treat `Degraded`, `Skipped` or `NoData` stages as missing data, respect `ConditionalAccessTruncated` and `Unknown`, and read `ResolvedRoles` and `Redacted` correctly.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7+.
- `Microsoft.Graph.Authentication` (`Install-Module Microsoft.Graph.Authentication -Scope CurrentUser`).
- Microsoft Graph permissions, delegated or (for certificate sign-in) application with admin consent:

| Permission | Used for |
| --- | --- |
| `SecurityEvents.Read.All` | Secure Score and control profiles |
| `Policy.Read.All` | Conditional Access and Security Defaults |
| `Reports.Read.All` | MFA registration activity and registration details |
| `Directory.Read.All` | Tenant and verified-domain lookup |
| `AuditLog.Read.All` | Per-user MFA adoption (`userRegistrationDetails`) |

## Sign-in

- **Interactive** (default). An existing Graph session is reused when a verified domain or the tenant GUID matches and the scopes are consented. `-ForceReconnect` forces a new sign-in.
- **Device code**: `-UseDeviceCode` for SSH, Linux, containers or any host without a browser.
- **App-only certificate**: `-ClientId` with `-CertificateThumbprint` or `-CertificateName`. The delegated-only MFA activity report is skipped (`StageStatus` `Skipped`); MFA adoption still runs.
- **National clouds**: `-Environment Global|USGov|USGovDoD|China|Germany`.

## Examples

```powershell
# Full export to a timestamped file in the current folder
.\o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com'

# Headless: device code, compact file, smaller full file, user identifiers redacted
./o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -UseDeviceCode -Compact -ExcludeNotApplicable -Redact -DataFile '~/reports/contoso.json'

# Unattended app-only run
./o365-secure-score-extract.ps1 -TenantDomain 'contoso.onmicrosoft.com' -ClientId '00000000-0000-0000-0000-000000000000' -CertificateThumbprint 'A1B2C3D4E5F60718293A4B5C6D7E8F9012345678' -Compact

# Several tenants, with a transcript
'tenant1.onmicrosoft.com', 'tenant2.onmicrosoft.com' | .\o365-secure-score-extract.ps1 -Compact -TranscriptPath 'C:\Logs\extract.log'

# US Government cloud, exit 2 if any stage is degraded or empty
.\o365-secure-score-extract.ps1 -TenantDomain 'contoso.us' -Environment USGov -FailOnDegraded
```

## Parameters

| Parameter | Default | Description |
| --- | --- | --- |
| `-TenantDomain` | required | Verified domain or tenant GUID. Accepts pipeline input. Aliases `Tenant`, `Domain`, `TenantId`. |
| `-DataFile` | timestamped | Full JSON path, or a folder. `~` is expanded. Default name is `<tenant>_ss_<yyyyMMdd_HHmmss>.json`. Aliases `OutputPath`, `OutFile`. |
| `-ScoreHistoryCount` | `5` | Secure Score snapshots to keep (1 to 90). |
| `-Compact` | off | Also write `*_compact.json`. |
| `-CompactConditionalAccessLimit` | `50` | Conditional Access policies in the compact file (0 to 1000, 0 = no limit). |
| `-ExcludeNotApplicable` | off | Leave not-applicable profiles out of `SecureScoreControls.All` in the full file. |
| `-Redact` | off | Redact user identifiers. See [Redaction](#redaction). |
| `-Environment` | none (Global) | National cloud for `Connect-MgGraph`; selects the default Graph host. |
| `-GraphBaseUri` | `https://graph.microsoft.com` | Bare `https://<host>`. Only `graph.microsoft.com`, `graph.microsoft.us`, `dod-graph.microsoft.us`, `microsoftgraph.chinacloudapi.cn` and `graph.microsoft.de` are accepted. |
| `-UseDeviceCode` | off | Device-code sign-in. Not with certificate parameters. |
| `-ClientId` | none | App registration (client) ID. Required for certificate sign-in. |
| `-CertificateThumbprint` | none | Certificate store thumbprint (40 hex characters). App-only. |
| `-CertificateName` | none | Certificate subject name. App-only. |
| `-ForceReconnect` | off | Disconnect and sign in again. |
| `-MaxRetries` | `3` | Retries for HTTP 408, 429, 500, 502, 503 and 504 (0 to 10). |
| `-InitialBackoffMs` | `1000` | First backoff delay when there is no `Retry-After` (100 to 60000). `Retry-After` can be seconds or an HTTP date. |
| `-TranscriptPath` | none | Transcript file. `-Debug` also starts one in the current folder. Alias `LogPath`. |
| `-FailOnDegraded` | off | Exit code 2 when a stage was `Degraded` or `NoData`. |

`-WhatIf`, `-Confirm`, `-Verbose` and `-Debug` are supported. `-WhatIf` previews the connection and file writes without connecting.

## What it collects

| Stage | Graph call | If it fails |
| --- | --- | --- |
| 1. Secure Score | `GET /beta/security/secureScores` | Tenant fails; `*_partial.json` is kept. No snapshots = `NoData`. |
| 2. Control profiles | `GET /beta/security/secureScoreControlProfiles` | Tenant fails; `*_partial.json` is kept. |
| 3. Conditional Access | `GET /v1.0/identity/conditionalAccess/policies` | `Degraded` |
| 4. Security Defaults | `GET /v1.0/policies/identitySecurityDefaultsEnforcementPolicy` | `Degraded` |
| 5. MFA registration activity (30 days of events) | `GET /beta/reports/authenticationMethods/userRegistrationActivity(period='d30')` | `Degraded`; `Skipped` for app-only |
| 6. MFA adoption (current per-user status, counts only) | `GET /beta/reports/authenticationMethods/userRegistrationDetails` | `Degraded` |

`StageStatus` records `Succeeded`, `Degraded`, `Skipped` or `NoData` per stage, with the error or reason. `DataQuality` summarises it: `Complete` (false when any stage is `Degraded` or `NoData`), `DegradedStages`, `NoDataStages`, `SkippedStages` and `Note`. A missing stage is unknown data, not "nothing configured".

## How controls are classified

- Each profile is joined to the latest snapshot's `controlScores` (`controlName` equals the profile `id`). Profiles with no score entry are not applicable (`NotApplicableCount`).
- `pointsAvailable` is the profile `maxScore` (or the score entry's) minus the current score, floored at 0.
- Only the newest `controlStateUpdates` entry counts, by `updatedDateTime` (a later array position breaks ties). Graph keeps the whole history, so a control set back to `Default` is open again.
- `Ignored`, `ThirdParty` and `Reviewed` are addressed. `Default`, or no state, is open. The legacy names `completed`, `riskAccepted` and `alternativeMitigation` are still treated as addressed. Names are compared ignoring case, spaces and punctuation. The state used is stored as `effectiveState` and `effectiveStateUpdatedDateTime`.
- **Open**: scored, points available, not addressed. **Addressed with points remaining**: addressed but still below full marks (counted separately, not open). **Fully achieved**: no points available.
- **Unknown**: scored, but no maximum score is known (for example no matching profile). Listed in `Unknown` and counted in `UnknownMaxCount`; neither open nor achieved.
- `TopOpen` is the 25 open controls with the most points available, then by rank (0 or missing last). `TotalPointsAvailable` includes addressed gaps.

## Output

### Full file (`<name>.json`)

| Property | Contents |
| --- | --- |
| `Tenant`, `TenantId`, `CollectionDate`, `CollectedBy` | Run metadata. App-only runs show `<AppName> (<ClientId>) [AppOnly]`. |
| `SecureScore` | `Latest`, `History` (newest first) and `HistoryOrdering`. |
| `SecureScoreControls` | `All`, `TotalProfileCount`, `Open`, `TopOpen`, `Unknown`, `ScoredControlCount`, `OpenControlCount`, `FullyAchievedCount`, `AddressedWithPointsRemaining`, `NotApplicableCount`, `UnknownMaxCount`, `TotalPointsAvailable`. |
| `ConditionalAccess` | All policies. Each has `ResolvedRoles`: `IncludeRoles` and `ExcludeRoles` as `Id`/`Name` pairs from a table of 139 built-in Entra roles; others are `Unknown or custom role`. |
| `SecurityDefaults` | Security Defaults enforcement. |
| `MfaRegistrationSummary` | 30-day registration activity events, not current status (see `MfaRegistrationSummaryDescription`). |
| `MfaAdoptionSummary` | Current counts: all users (`TotalUsers`, `MfaRegisteredPercent`, `MfaCapablePercent`, passwordless, SSPR, admins, methods) and members only (`MemberUserCount`, `MemberMfaRegisteredPercent`, `MemberMfaCapablePercent`, `MemberAdminWithoutMfaCount`, ...) with `GuestUserCount`. Use the member figures: guests skew the all-users percentages. Disabled accounts are still counted. |
| `StageStatus`, `DataQuality` | Per-stage result and run summary. |
| `Redacted`, `ExportOptions` | Whether `-Redact` was used; `ExportOptions` holds `Redacted`, `ExcludeNotApplicable` and `GraphEnvironment`. |

`-ExcludeNotApplicable` typically makes the full file about 45% smaller. The counts, including `TotalProfileCount` and `NotApplicableCount`, do not change.

### Compact file (`<name>_compact.json`, with `-Compact`)

Sized for AI tools. It keeps the latest score, a history summary (count, oldest and newest date), the control counts (`TotalCount` is the full catalog), `TopOpen`, `Unknown`, the first `-CompactConditionalAccessLimit` Conditional Access policies (with `ConditionalAccessTotalCount` and `ConditionalAccessTruncated`), Security Defaults, both MFA summaries, `StageStatus`, `DataQuality`, `Redacted` and `ExportOptions`. The generic per-control `description` in `SecureScore.Latest.controlScores` is dropped and listed in `ExportOptions.CompactTrimmedFields`. `implementationCost` and `userImpact` are normalised to `Low`, `Moderate`, `High` or `Unknown` (`Medium` becomes `Moderate`).

### Recovery file

`<name>_partial.json` is written after each stage and removed on success. If a core stage fails it is kept.

### Summary object

One object per tenant on the pipeline: file paths and sizes, score, control counts, `StagesSucceeded`, `StagesDegraded`, `StagesSkipped`, `StagesNoData`, `StageErrors`, MFA counts (`MfaMember*`, `MfaGuestUserCount`), `Redacted` and `ElapsedSeconds`.

## Exit codes

| `$LASTEXITCODE` | Meaning |
| --- | --- |
| `0` | Every tenant extracted. |
| `1` | At least one tenant failed. The other piped tenants still run; a terminating error lists the failures at the end. |
| `2` | Only with `-FailOnDegraded`: every tenant extracted, but a stage was `Degraded` or `NoData`. `Skipped` does not count. |

## Redaction

`-Redact` changes the data before anything is written:

- Conditional Access `includeUsers` and `excludeUsers` GUIDs become stable placeholders (`[redacted-user-1]`, ...). `All`, `None` and `GuestsOrExternalUsers` stay.
- `controlStateUpdates` `updatedBy` and `comment` become `[redacted]`. The state and date stay, so classification is unchanged.
- The user part of `CollectedBy` is replaced (`[redacted]@contoso.com`).
- `Redacted` is `true` in both files.

Not redacted: group, role, application and location IDs; tenant domain and ID; file names; Conditional Access policy names; console and transcript output, which can show the signed-in account. MFA adoption only ever holds counts.

## Tests

`tests/o365-secure-score-extract.Tests.ps1` has 109 offline Pester 5 tests. All Graph and `Microsoft.Graph.Authentication` calls are mocked, so no tenant or sign-in is needed.

```powershell
Invoke-Pester -Path ./tests/o365-secure-score-extract.Tests.ps1
```

## Notes

- Secure Score, control profiles and both MFA reports use beta Graph endpoints, so their shape can change.
- `Microsoft.Graph.Authentication` 2.x retries 429 and 5xx responses itself; `-MaxRetries` adds capped, jittered backoff on top.
- The JSON stays on disk. Treat it as customer data.
