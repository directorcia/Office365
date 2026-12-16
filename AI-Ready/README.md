# Microsoft 365 AI readiness export

`m365-ai-ready-export.ps1` (script version 1.5.1) reads Microsoft 365 configuration and writes one local JSON file. It is an assessment export for a customer or MSP review. It does not change the tenant.

## Purpose

The script collects tenant posture that matters before a Copilot or other Microsoft 365 AI rollout: identity, conditional access, labels and DLP, sharing, Teams, search connectors, Secure Score, app grants, devices, and adoption counts. It then adds readiness flags, a score, and discussion prompts.

The score and the `Recommendations` text are there to start a conversation. `OverallReadiness` is `strong` (75 or above), `moderate` (50 to 74), `foundational` (below 50), or `unknown` when the score was not collected. `TopRisks` and `QuickWins` describe what the numbers show. They are not a verdict on earlier advice.

### Comparing scores

`OverallScore` in `ReadinessEvidence` is the readiness score. The console prints it as "Overall AI readiness score", and `OverallReadiness` is based on that number.

A `-CoreOnly` score is not comparable to a full run. `-CoreOnly` skips the eight advanced collectors. Each skipped section is stored with `Status` `skipped` and without the fields the score reads, so those inputs are `not collected`. The same omission applies to any collector left out by `-IncludeCollector` or `-ExcludeCollector`.

A `not collected` value is omitted. It adds neither points nor weight, so `OverallScore` does not treat it as a failed check. Each domain score is the points earned on the checks that returned a value, divided by the weight of those checks. A domain with no measured check is dropped from the average. `OverallScore` is the average of the domains that remain. With fewer checks in that average, the number is a different measurement.

These advanced inputs are part of `OverallScore`. `-CoreOnly` omits them:

- Phishing-resistant MFA coverage from `IdentityAccessAdvanced`. Core `Identity` can already hold that coverage. The score reads the advanced section.
- Enforced DLP count and enabled retention count from `DataProtectionAdvanced`. Core `DataGovernance` holds the policy lists. The score reads the advanced counts.
- Anyone-link site count from `SharePointExposureAdvanced`. When that collector is skipped and `SharePointOneDrive.ExternalSharingLevel` is `ExternalUserAndGuestSharing`, the anyone-links check stays in the content score and is scored as present, which earns zero points on that weight. Completeness then counts half of that weight. For any other sharing level, a skipped `SharePointExposureAdvanced` leaves the anyone-links check out.
- Adoption trend from `AdoptionAdvanced`, included only when `TrendSignal` is `reported`.
- Device compliance percent from `EndpointAppAdvanced`. That input is the whole endpoint domain, so skipping the collector removes the domain from the average.

`TeamsAdvanced`, `SearchSemanticAdvanced`, and `AppGovernanceAdvanced` are not inputs to `OverallScore`. App governance remains a risk note.

`ConfidenceAdjustedScore` is `OverallScore` multiplied by `DataCompleteness.CompletenessPercent`. Omitted checks lower that adjusted figure because less of the model weight was measured. The printed readiness score is `OverallScore`.

On one tenant, a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs that use the same collector set: full with full, `-CoreOnly` with `-CoreOnly`, or the same `-IncludeCollector` and `-ExcludeCollector` choices. Use a full run for the baseline and for any score you show a customer.

`-Anonymize` and `-SiteCountsOnly` rewrite the JSON after scoring. They do not change the score.

## Read-only guarantee

The script does not create, update, or remove tenant configuration.

- Microsoft Graph calls used to collect data are HTTP GET.
- The script does not call `Set-`, `New-`, `Remove-`, `Add-`, `Enable-`, or `Disable-` cmdlets against Microsoft 365, Exchange, SharePoint, Teams, or Purview.
- Sign-in posts only to the Microsoft identity token endpoint (`login.microsoftonline.com`). That is how a token is acquired. It does not change directory objects.
- `Connect-*` and `Disconnect-*` open and close local PowerShell sessions.
- The only file written is the local JSON report, and only after PowerShell's `-WhatIf` / confirmation check (`SupportsShouldProcess`).

A default sign-in can still *receive* a token that already has write permissions. See [Permissions](#permissions). Passing `-ClientId` for your own app registration avoids that for delegated sign-in.

## What is not read

The script does not read email bodies, file contents, or chat messages.

It does read configuration and aggregate usage:

- Directory objects needed for counts (users are queried; user principal names are not written, except the signed-in account in `Metadata.ExecutingAdmin`).
- Usage-report rows, including the Copilot user-detail report when the summary report is unavailable. The JSON keeps counts (`ActiveUsers`, `RecordCount`), not the per-user rows.
- SharePoint and OneDrive site metadata (URL, quota, sharing capability, last modified). Not file contents.
- Sensitivity label names and DLP or retention policy names, when Purview is connected.
- OAuth grant scope strings and application permission role names. Not mailbox or file content those grants could reach.

## Output

One JSON file on the machine that ran the script. Nothing is uploaded.

The default path is `.\AIReadiness_yyyyMMdd_HHmmss.json` in the current directory. `-OutputPath` must name a filesystem file. The exporter rejects directories and file-as-parent conflicts before sign-in. Missing folders are created only after write approval. `-WhatIf` still runs collection but does not write the report.

The console also prints a short summary object: `OutputPath`, `ReportWritten`, `OverallScore`, `OverallReadiness`, `ProcessedSections`, `PartialSections`, `SkippedSections`, `FailedCollectors`, and `ExitCode`.

Exit codes:

| Code | Meaning |
| --- | --- |
| 0 | The run finished. Collector errors stay in `FailedCollectors` unless `-FailOnCollectorError` is set. |
| 1 | A fatal error stopped the run. |
| 2 | `FailedCollectors` is greater than zero and no section was processed. |
| 3 | `-FailOnCollectorError` was set, at least one section was processed, and `FailedCollectors` is greater than zero. |

## Collectors

Each collector writes one top-level JSON section. A skipped collector is still present, with `Status` `skipped` and a `Reason`. Those skips are also listed on `Metadata.SkippedCollectors` and `Metadata.CollectorSelection`.

Summary sections always run after the collectors: `ReadinessFlags`, `ReadinessEvidence`, `Recommendations`, and `PrerequisitesAndGaps`.

### Core collectors

These run unless `-IncludeCollector` or `-ExcludeCollector` removes them. `-CoreOnly` runs this list and skips the advanced collectors. The score from that run is not comparable to a full run. See [Comparing scores](#comparing-scores).

#### Metadata

Tenant name, tenant ID, default domain, country code, script version, run time, executing admin, granted and missing Graph permissions, authentication mode, and user counts (total, member, guest).

Graph:

- `GET /v1.0/organization`
- `GET /v1.0/users` with `id`, `userPrincipalName`, `userType`, `accountEnabled`, `assignedPlans`, `mail` (counts only are stored)

#### Licensing

Subscribed SKUs, whether a Copilot SKU is present, and how many enabled member users have the workload plans the script treats as a prerequisite (Exchange, SharePoint, Teams, and Office).

Graph:

- `GET /v1.0/subscribedSkus`
- `GET /v1.0/users` (the same cached user query)

#### Identity

MFA registration and capability, passwordless counts, phishing-resistant method coverage for enabled members, guest count, stale sign-in count (90 days), activated admin role membership counts, and security defaults.

Graph:

- `GET /v1.0/reports/authenticationMethods/userRegistrationDetails`
- `GET /v1.0/reports/authenticationMethods/usersRegisteredByFeature`
- `GET /v1.0/directoryRoles`
- `GET /v1.0/directoryRoles/{id}/members` (`$select=id`)
- `GET /v1.0/users` with `signInActivity` (AuditLog.Read.All is required for that property)
- `GET /v1.0/policies/identitySecurityDefaultsEnforcementPolicy`

Admin counts are activated directory roles only. Eligible PIM assignments are not included here.

#### ConditionalAccess

Policy counts and boolean coverage flags: MFA grant, legacy-auth block heuristic, compliant-device grant, sign-in risk, and whether any enabled policy has exclusions. Policy documents and user exception lists are not written.

Graph:

- `GET /v1.0/identity/conditionalAccess/policies`

#### DataGovernance

Sensitivity labels from Graph, then Purview label, auto-labelling, DLP, and retention policy summaries when a compliance session is connected. Stored policy fields are name, enabled, mode, state, and workloads.

Graph:

- `GET /v1.0/informationProtection/policy/labels`

Not Graph (needs a Purview session, not the Graph permission list):

- `Get-Label`
- `Get-LabelPolicy`
- `Get-AutoSensitivityLabelPolicy`
- `Get-DlpCompliancePolicy`
- `Get-RetentionCompliancePolicy`

#### SharePointOneDrive

Tenant sharing capability, default sharing link type, and a site list. Each site row has URL, storage quota, storage used, sharing capability, whether anyone links are allowed by that capability, and last content modified. `RestrictedSearchEnabled` stays `not collected` because `Get-PnPTenant` does not return `RestrictedSharePointSearch`.

Without `-IncludeSampling`, every site returned by `Get-PnPTenantSite -IncludeOneDriveSites` is listed, including OneDrive personal sites. `-IncludeSampling` keeps at most `-SampleSize` sites (default 200, maximum 5000) and sets `Truncated` when the inventory was longer. This is the only site-list sample. The default is the full list.

Not Graph:

- `Get-PnPTenant`
- `Get-PnPTenantSite -IncludeOneDriveSites`

Graph fallback, used only when the PnP collection did not return a sharing level:

- `GET /v1.0/admin/sharepoint/settings`

The customer app requests `SharePointTenantSettings.Read.All` for this call. With that permission granted, the fallback returns tenant sharing settings. It still does not return site URLs, so per-site rows stay uncollected until PnP runs. A 403 means that permission was not consented.

#### Exchange

Mailbox counts from Exchange Online when a session exists: total, user and shared, archive, litigation hold. If Exchange is unavailable and directory read works, the mailbox count is estimated from users who have a mail address. Shared, archive, and litigation counts stay `not collected` on that path.

Not Graph:

- `Get-EXOMailbox -ResultSize Unlimited`

#### Teams

Team counts (total, private, public, stale after 180 days) from groups that are teams. Meeting recording and transcription come from the Teams meeting policy when a Teams session exists.

Graph:

- `GET /v1.0/groups` filtered to `resourceProvisioningOptions` containing `Team`, selecting `id`, `displayName`, `visibility`, `renewedDateTime` (display names are not written)

Not Graph:

- `Get-CsTeamsMeetingPolicy`

#### SearchIndex

Count of Microsoft Search external connections and how many look ready. Connector names and content are not stored.

Graph:

- `GET /v1.0/external/connections`

`RestrictedSearchEnabled` and `SearchSchemaCustomization` in this section are placeholders. See [Fields left as "not collected"](#fields-left-as-not-collected).

#### Apps

Whether the Microsoft 365 Apps user-count report returned rows. Browser and other endpoint signals in this section are placeholders.

Graph:

- `GET /v1.0/reports/getM365AppUserCounts(period='D30')`

#### SecureScore

Current Secure Score, a short history (5 points, or 10 with `-IncludeDetailedData`), control gaps joined to the latest control scores, and control-profile summaries. Full control profiles are included only with `-IncludeDetailedData`.

Controls are classified with the same rule as `Analysis/Secure Score/o365-secure-score-extract.ps1`:

- Each entry in the latest score's `controlScores` is joined to the control profile whose `id` equals its `controlName`. Profiles with no score entry are not applicable (`NotApplicableCount`) and are never open.
- Points available is the maximum score (from the profile, else the score entry, else 0) minus the current score, floored at 0.
- Only the newest `controlStateUpdates` entry counts, by `updatedDateTime`. A later array position breaks ties and orders entries with no timestamp. Graph keeps the whole history, so a control set to `Ignored` and later back to `Default` is open again.
- `Ignored`, `ThirdParty`, and `Reviewed` (the Graph state names) are addressed. `Default`, or no state, is open. The legacy names `completed`, `riskAccepted`, and `alternativeMitigation` are still treated as addressed. Names are compared ignoring case, spaces, and punctuation.
- `GapClassification` is `open` (points available, not addressed), `addressed-with-points-remaining` (points available, addressed), or `fully-achieved` (no points available). `AddressedState` is the latest state as Graph reported it, or empty when the control is open.
- A scored control with no matching profile is never addressed. Its profile fields are `not collected`, and it counts as fully achieved unless the score entry has a maximum score above the current score.

`ControlProfilesSummary` holds `OpenProfiles` (open controls only), `ScoredControlCount`, `FullyAchievedCount`, `AddressedWithPointsRemaining`, `NotApplicableCount`, and `TotalPointsAvailable` (includes addressed gaps). `ControlScoresSummary.TopControlGaps` and `ControlProfilesSummary.TopOpenProfiles` list the 10 largest gaps by points available, then rank (0 or missing last). Both include addressed controls that still have points, so check `GapClassification` before calling a row open.

Graph:

- `GET /v1.0/security/secureScores`
- `GET /v1.0/security/secureScoreControlProfiles`

#### AdoptionSignals

Office 365 active-user counts for the last 30 days (Exchange, SharePoint, OneDrive, Teams, and the Office 365 total) and a Copilot active-user count for the same period. Blank report cells stay unknown rather than zero.

Graph:

- `GET /v1.0/reports/getOffice365ServicesUserCounts(period='D30')`
- Copilot, tried in order until one returns rows. Only the aggregate count is stored:
  - `GET /v1.0/copilot/reports/getMicrosoft365CopilotUsageUserDetail(period='D30')`
  - `GET /beta/copilot/reports/getMicrosoft365CopilotUsageUserDetail(period='D30')`
  - `GET /v1.0/copilot/reports/getMicrosoft365CopilotUserCountSummary(period='D30')`
  - `GET /beta/copilot/reports/getMicrosoft365CopilotUserCountSummary(period='D30')`
  - `GET /beta/reports/getMicrosoft365CopilotUsageUserDetail(period='D30')`
  - `GET /beta/reports/getMicrosoft365CopilotUserCountSummary(period='D30')`

`getOffice365ActiveUserCounts` is not used for the adoption count. Its latest row often has an empty Office 365 cell.

### Advanced collectors

`-CoreOnly` skips all eight. The score from that run is not comparable to a full run. See [Comparing scores](#comparing-scores). Each one is also a valid `-IncludeCollector` or `-ExcludeCollector` name.

#### IdentityAccessAdvanced

Builds on `Identity`. Repeats MFA and phishing-resistant coverage, and reads Privileged Identity Management signals: eligible assignments, how many of those are privileged roles, active assignment schedules, and permanent privileged role assignments.

Graph (only the PIM calls are extra; registration details are re-read only if Identity did not already return phishing-resistant coverage):

- `GET /v1.0/reports/authenticationMethods/userRegistrationDetails`
- `GET /v1.0/roleManagement/directory/roleEligibilitySchedules`
- `GET /v1.0/roleManagement/directory/roleAssignmentSchedules`
- `GET /v1.0/roleManagement/directory/roleAssignments`

`Directory.Read.All` covers `roleAssignments`. `RoleManagement.Read.Directory` covers the eligibility and active-assignment schedule reads. The consent check also treats that permission as granted when the token has both `RoleEligibilitySchedule.Read.Directory` and `RoleAssignmentSchedule.Read.Directory`, or when it has `RoleManagement.Read.All` or `RoleManagement.ReadWrite.Directory`. `Directory.Read.All` still covers `Group.Read.All` and `Organization.Read.All` when the token does not name those two. With the PIM read granted, a `not collected` PIM schedule means the call failed for another reason, usually that the tenant does not have Entra ID P2. It does not mean the customer app omitted the permission.

#### DataProtectionAdvanced

Counts from `DataGovernance`: published sensitivity labels, label policies, enforced DLP policies, and enabled retention policies. It does not call Graph itself.

Placeholders: `eDiscoverySignal`, `InsiderRiskSignal`.

#### SharePointExposureAdvanced

Counts from the `SharePointOneDrive` site list already collected: sites in the list, sites whose sharing capability allows external users, sites whose capability allows anyone links, and sites with no content change for 180 days. It does not call Graph or PnP again.

If `-IncludeSampling` truncated the list, these counts follow that sample. Otherwise they follow the full inventory. The recommendation text says which.

Placeholders: `UnlabeledContentSignal`. Per-site anyone-link *counters* (as opposed to the sharing-capability flag) stay `not collected` unless the PnP site object happens to expose them. Standard `Get-PnPTenantSite` output usually does not.

#### TeamsAdvanced

Copies team total, public, and stale counts from `Teams`. It does not call Graph again.

Placeholders: `GuestAccessPolicySignal`, `ExternalAccessPolicySignal`, `OwnerlessTeamsSignal`.

#### SearchSemanticAdvanced

Copies external-connection counts from `SearchIndex`. It does not call Graph again.

Placeholder: `SharePointIndexabilitySignal`.

#### EndpointAppAdvanced

Managed-device counts (total, compliant, Windows, compliance percent) and whether the Microsoft 365 Apps report returned rows.

Graph:

- `GET /v1.0/deviceManagement/managedDevices` (`$select=id,complianceState,operatingSystem`)
- `GET /v1.0/reports/getM365AppUserCounts(period='D30')`

Placeholder: `BrowserReadinessSignal`.

#### AdoptionAdvanced

Office 365 active-user counts for 7, 30, and 90 days, plus Copilot active-user counts for the same three periods. Same report endpoints as `AdoptionSignals`, with `period` `D7`, `D30`, and `D90`. Copilot uses the same candidate URL list as above.

#### AppGovernanceAdvanced

Service principal count, delegated OAuth grant count, how many grants include `Mail.ReadWrite`, `Files.ReadWrite.All`, `Sites.FullControl.All`, or `Directory.ReadWrite.All`, and Microsoft Graph application-permission assignments that match a broader high-privilege set (`Mail.ReadWrite`, `Mail.Send`, `Files.ReadWrite.All`, `Files.Read.All`, `Sites.FullControl.All`, `Sites.ReadWrite.All`, `Directory.ReadWrite.All`). Principal display names are selected from the API and are not written. Counts and permission names are.

Graph:

- `GET /v1.0/servicePrincipals` (`$select=id,appId,displayName,accountEnabled`)
- `GET /v1.0/oauth2PermissionGrants`
- `GET /v1.0/servicePrincipals` filtered to the Microsoft Graph app id, including `appRoles`
- `GET /v1.0/servicePrincipals/{graph-service-principal-id}/appRoleAssignedTo`

Placeholders: `StaleGrantSignal`, `OwnerlessAppSignal`.

### Other Graph calls

These are not collectors. They support sign-in and consent reporting, and they are also GET:

- `GET /v1.0/organization` (SharePoint admin URL host)
- `GET /v1.0/servicePrincipals` filtered by app id (the client app, and the Graph resource app)
- `GET /beta/oauth2PermissionGrants` filtered to the client and Graph resource (consent is reported, never granted)

## Permissions

Delegated sign-in with `-ClientId` or `-GraphClientId` set to your app (anything other than the Microsoft public client) requests only these Graph permissions:

| Permission | Used for |
| --- | --- |
| `AuditLog.Read.All` | `userRegistrationDetails`, `usersRegisteredByFeature`, and `signInActivity` on users |
| `DeviceManagementManagedDevices.Read.All` | `deviceManagement/managedDevices` |
| `Directory.Read.All` | Users, directory roles and members, service principals, OAuth grants, app role assignments, `roleAssignments`. Also satisfies narrower reads the script checks (`Organization.Read.All`, `Group.Read.All`, `User.Read.All`, `GroupMember.Read.All`, `Application.Read.All`) |
| `ExternalConnection.Read.All` | `external/connections` |
| `Group.Read.All` | Team groups |
| `InformationProtectionPolicy.Read.All` | Sensitivity labels |
| `Organization.Read.All` | Organization and subscribed SKUs |
| `Policy.Read.All` | Conditional Access policies and security defaults |
| `Reports.Read.All` | Office 365, Microsoft 365 Apps, and Copilot usage reports |
| `RoleManagement.Read.Directory` | PIM eligibility schedules and active assignment schedules. Read-only. `Directory.Read.All` does not cover those two calls. Permanent `roleAssignments` stay on `Directory.Read.All`. |
| `SecurityEvents.Read.All` | `secureScores` and `secureScoreControlProfiles` |
| `SharePointTenantSettings.Read.All` | `GET /admin/sharepoint/settings`, the tenant sharing fallback when PnP did not return a sharing level. Read-only. It does not return site URLs. |

Do not pass `-GraphScopes` unless you intend to replace that list. If `-GraphScopes` contains a write-style permission, the script warns and still requests what you passed.

### Permission coverage

These twelve permissions cover the Graph GET calls the collectors make, including the SharePoint settings fallback and the PIM schedule counts. When they are granted:

- `GET /v1.0/admin/sharepoint/settings` returns tenant sharing settings. Per-site rows still come from PnP, not from this call.
- `GET /v1.0/roleManagement/directory/roleEligibilitySchedules` and `GET /v1.0/roleManagement/directory/roleAssignmentSchedules` return PIM schedule counts. `RoleManagement.Read.Directory` is the read permission Microsoft documents as sufficient for both. The same two calls are also covered by `RoleEligibilitySchedule.Read.Directory` plus `RoleAssignmentSchedule.Read.Directory`. A remaining `not collected` result is the Graph error, commonly a tenant without Entra ID P2, not a permission the script left out.

These collectors are not Graph. The twelve permissions do not authorize them. They are still read-only cmdlets, and they need their own sign-in (interactive, or the certificate parameters for that workload):

| Collector | Cmdlets |
| --- | --- |
| SharePointOneDrive | `Get-PnPTenant`, `Get-PnPTenantSite` |
| Exchange | `Get-EXOMailbox` |
| DataGovernance | `Get-Label`, `Get-LabelPolicy`, `Get-AutoSensitivityLabelPolicy`, `Get-DlpCompliancePolicy`, `Get-RetentionCompliancePolicy` |
| Teams | `Get-CsTeamsMeetingPolicy` |

### Default sign-in

If `-ClientId` / `-GraphClientId` is omitted, the script uses the Microsoft Azure CLI public client `04b07795-8ddb-461a-bbee-02f9e1bf7b46` and the scope `https://graph.microsoft.com/.default`.

That public client cannot request a tenant-specific scope list (it fails with AADSTS65002). `.default` means "the delegated permissions this client already has in the tenant." If someone previously consented write permissions to that client, the token can include them. The script still only sends GET requests. Prefer `-ClientId` when a reviewer wants the token limited to the read list.

`-RequestRequiredGraphScopesUpFront` on the public client does not change that. The script falls back to `.default` and says so.

### App-only certificate sign-in

`-GraphCertificateThumbprint` or `-GraphCertificatePath` uses the OAuth client-credentials flow. That flow can only request `https://graph.microsoft.com/.default`. The token then contains **every application permission already granted** to the app registration. Grant only the twelve read permissions as *application* permissions, and do not also grant write application permissions, or the token will carry them.

The PFX password is not a parameter. Put it in an environment variable and pass the variable's name to `-GraphCertificatePasswordEnvironmentVariable`.

`-TenantId` is required for certificate sign-in. The public client cannot use a certificate.

`-NonInteractive` and `-Headless` are the same switch. They refuse device-code sign-in. Use a certificate or an existing `Connect-MgGraph` session.

### Customer app registration

Do this in the customer's tenant, in Microsoft Entra admin center, with an account that can register applications and grant admin consent. Two setups are below. Use one.

#### Delegated device code (a person signs in)

1. Go to **Identity > Applications > App registrations > New registration**.
2. Name the app (for example `M365 AI readiness export`). Supported account types: **Accounts in this organizational directory only**. Register. You do not need a redirect URI.
3. Open the app. Copy the **Application (client) ID**. That value is `-ClientId`. Copy the **Directory (tenant) ID**. That value is `-TenantId`.
4. Open **Authentication**. Set **Allow public client flows** to **Yes**. Save. Device code needs this. Leave it off if you use the certificate path instead.
5. Open **API permissions > Add a permission > Microsoft Graph > Delegated permissions**. Add the twelve permissions in the table above, including `SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory`. Do not add write permissions.
6. Select **Grant admin consent**.
7. Run:

```powershell
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 -ClientId '<application-id>' -TenantId '<tenant-id-or-domain>'
```

The script prints a device code and opens the Microsoft login page. The token's `scp` claim should be only those read scopes (plus any standard identity scopes Microsoft adds, such as `openid` or `profile`, if the endpoint adds them).

#### App-only certificate (no person signs in)

1. Create the app registration as above, but do **not** enable public client flows.
2. Create or choose a certificate. Upload the public key under **Certificates & secrets > Certificates**.
3. Open **API permissions > Microsoft Graph > Application permissions**. Add the same twelve permissions. Grant admin consent. Do not add application permissions that can change the tenant.
4. Run with the certificate thumbprint (certificate must be in `CurrentUser\My` or `LocalMachine\My`):

```powershell
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 `
  -ClientId '<application-id>' `
  -TenantId '<tenant-id>' `
  -GraphCertificateThumbprint '<thumbprint>'
```

Or with a PFX:

```powershell
$env:GRAPH_CERT_PASSWORD = '<pfx-password>'
pwsh -File .\AI-Ready\m365-ai-ready-export.ps1 `
  -ClientId '<application-id>' `
  -TenantId '<tenant-id>' `
  -GraphCertificatePath .\app.pfx `
  -GraphCertificatePasswordEnvironmentVariable GRAPH_CERT_PASSWORD
```

Exchange, Purview, Teams, and PnP certificate parameters are separate (`-Exchange*`, `-Ipps*`, `-Teams*`, `-PnP*`). They are optional. If they are omitted in non-interactive mode, those workloads fall back to the Graph certificate and client id where the connector supports it. Their permissions are the workload's own application roles, not the Graph list.

An existing `Connect-MgGraph` session is reused when it is app-only, when the script is non-interactive, or when its token is still valid and the script is not about to request `.default`. `AuthenticationMode` is then `ExistingSession`.

## Anonymize and site counts

`-Anonymize` changes the written JSON only. Collection and scoring still see the original values.

- `Metadata.ExecutingAdmin` becomes `admin:sha256:` plus 16 hex characters.
- A SharePoint site `Url` becomes `sharepoint-url:sha256:...`.
- A OneDrive URL (`/personal/` in the path) becomes `onedrive-url:sha256:...`.
- The same replacement is applied to SharePoint or OneDrive URLs and email addresses inside other strings, such as error text.

The hash is SHA-256 of the original value, truncated, with no salt. The same URL hashes the same way on a later run, so two exports can be compared without showing the name. Someone who already knows the URL can confirm a match. Tenant name, tenant ID, and default domain are kept so the file still identifies the tenant.

Not hashed, and worth knowing before you send the file:

- Sensitivity label names, DLP policy names, and retention policy names.
- Secure Score control titles, remediation text, and action URLs (those URLs are Microsoft documentation links, not site URLs, unless a string also contains `sharepoint.com`).
- User counts and device counts.
- Copilot and Office report aggregates. Per-user report rows are not in the file.

`-SiteCountsOnly` writes `SharePointOneDrive.Sites` as an empty array without copying individual rows into the export. It records `OmittedSiteRowCount` (zero for a null inventory), `SiteInventoryDetail` `counts-only`, and a note. Totals already computed (`TotalSiteCount`, OneDrive counts, `SharePointExposureAdvanced` counts) stay. Scoring has already used the collected rows, so `-SiteCountsOnly` does not change the score or reduce collection time. It can be combined with `-Anonymize`.

`Metadata.Anonymized` and `Metadata.SiteInventoryDetail` (`full` or `counts-only`) record what was applied.

## Collector selection

| Parameter | Effect |
| --- | --- |
| *(none)* | All 12 core and all 8 advanced collectors. |
| `-CoreOnly` | Core collectors only. The 8 advanced collectors are `skipped`. |
| `-IncludeCollector` | Only the named collectors. Names must be real section names. |
| `-ExcludeCollector` | Skips the named collectors. |

`-ExcludeCollector` and `-CoreOnly` win when they overlap `-IncludeCollector`. Each skipped section has `Status` `skipped` and a reason that names the switch. `Metadata.SkippedCollectors` repeats that list. Summary sections still run.

A `-CoreOnly` score is not comparable to a full run. The eight advanced collectors are skipped, so the fields they would have supplied are `not collected`. A `not collected` value is omitted from `OverallScore`: it adds neither points nor weight, and it is not treated as a failed check. Each domain score uses only the checks that returned a value. A domain with no measured check is dropped from the average. The score is calculated over less data, so the number is a different measurement. The same rule applies to `-IncludeCollector` and `-ExcludeCollector`.

`OverallScore` reads these advanced inputs, and `-CoreOnly` omits them:

- Phishing-resistant MFA coverage from `IdentityAccessAdvanced`. Core `Identity` can already hold that coverage. The score reads the advanced section.
- Enforced DLP count and enabled retention count from `DataProtectionAdvanced`. Core `DataGovernance` holds the policy lists. The score reads the advanced counts.
- Anyone-link site count from `SharePointExposureAdvanced`. When that collector is skipped and `SharePointOneDrive.ExternalSharingLevel` is `ExternalUserAndGuestSharing`, the anyone-links check stays in the content score and is scored as present, which earns zero points on that weight. Completeness then counts half of that weight. For any other sharing level, a skipped `SharePointExposureAdvanced` leaves the anyone-links check out.
- Adoption trend from `AdoptionAdvanced`, included only when `TrendSignal` is `reported`.
- Device compliance percent from `EndpointAppAdvanced`. That input is the whole endpoint domain, so skipping the collector removes the domain from the average.

`TeamsAdvanced`, `SearchSemanticAdvanced`, and `AppGovernanceAdvanced` are not inputs to `OverallScore`. App governance remains a risk note. `ConfidenceAdjustedScore` is `OverallScore` multiplied by `DataCompleteness.CompletenessPercent`, so omitted checks lower that adjusted figure. The printed readiness score is `OverallScore`.

On one tenant, a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs that use the same collector set: full with full, `-CoreOnly` with `-CoreOnly`, or the same `-IncludeCollector` and `-ExcludeCollector` choices. Use a full run for the baseline and for any score you show a customer. `-Anonymize` and `-SiteCountsOnly` do not change the score.

Validated names: `Metadata`, `Licensing`, `Identity`, `ConditionalAccess`, `DataGovernance`, `SharePointOneDrive`, `Exchange`, `Teams`, `SearchIndex`, `Apps`, `SecureScore`, `AdoptionSignals`, `IdentityAccessAdvanced`, `DataProtectionAdvanced`, `SharePointExposureAdvanced`, `TeamsAdvanced`, `SearchSemanticAdvanced`, `EndpointAppAdvanced`, `AdoptionAdvanced`, `AppGovernanceAdvanced`.

## Parameters

| Parameter | Description |
| --- | --- |
| `-TenantId` | Tenant ID or domain for sign-in. Required for certificate auth. |
| `-OutputPath` | JSON path. Default is a timestamped file in the current directory. |
| `-GraphClientId` | App registration client ID. Alias: `-ClientId`. Default is the Microsoft public client `04b07795-8ddb-461a-bbee-02f9e1bf7b46`. |
| `-ClientId` | Alias of `-GraphClientId`. |
| `-PnPClientId` | Client ID for PnP. If omitted, the script checks `ENTRAID_APP_ID`, `ENTRAID_CLIENT_ID`, and `PNP_CLIENT_ID`. |
| `-GraphScopes` | Replaces the delegated scope list. Omit it to request only the read permissions. |
| `-RequestRequiredGraphScopesUpFront` | Asks for the read scope list before collection. On the public client this still falls back to `.default`. |
| `-ForceInteractiveTeamsPnPLogin` | Forces a new Teams sign-in instead of reusing one. |
| `-SharePointCollectionChild` | Internal. The parent starts a second process with this switch. Do not set it yourself. |
| `-SharePointAdminUrl` | Internal. Required with `-SharePointCollectionChild`. |
| `-IncludeSampling` | Limits the SharePoint and OneDrive site list to `-SampleSize`. Off by default, and the default lists every site, including OneDrive. |
| `-IncludeDiagnostics` | Keeps `CollectorTimings` in the JSON. |
| `-IncludeDetailedData` | Adds full Secure Score control profiles and a longer score history. |
| `-FailOnCollectorError` | Exit 3 when the run finished but at least one collector failed. |
| `-CoreOnly` | Skips the eight advanced collectors. That `OverallScore` is not comparable to a full run. See [Comparing scores](#comparing-scores). |
| `-IncludeCollector` | Runs only these collectors. Validated against the names above. |
| `-ExcludeCollector` | Skips these collectors. Validated against the names above. |
| `-Anonymize` | Hashes `ExecutingAdmin` and SharePoint or OneDrive URLs in the written file. Does not change the score. |
| `-SiteCountsOnly` | Omits per-site rows and keeps aggregate counts. Does not change the score. |
| `-SampleSize` | Site cap when `-IncludeSampling` is set. 1 to 5000. Default 200. |
| `-NonInteractive` | No browser, clipboard, prompt, or device code. |
| `-Headless` | Same as `-NonInteractive`. |
| `-GraphCertificateThumbprint` | Certificate in `CurrentUser\My` or `LocalMachine\My` for app-only Graph. |
| `-GraphCertificatePath` | PFX path for app-only Graph. |
| `-GraphCertificatePasswordEnvironmentVariable` | Name of the environment variable that holds the PFX password. Not the password. |
| `-ExchangeAppId` | App id for `Connect-ExchangeOnline` certificate auth. In headless mode, defaults to the Graph client id. |
| `-ExchangeOrganization` | Organization for `Connect-ExchangeOnline`. Defaults to `-TenantId`. |
| `-ExchangeCertificateThumbprint` | Certificate thumbprint for Exchange. |
| `-ExchangeCertificatePath` | PFX path for Exchange. |
| `-ExchangeCertificatePasswordEnvironmentVariable` | Environment variable name for the Exchange PFX password. |
| `-IppsAppId` | App id for `Connect-IPPSSession`. |
| `-IppsOrganization` | Organization for `Connect-IPPSSession`. Defaults to `-TenantId`. |
| `-IppsCertificateThumbprint` | Certificate thumbprint for Purview. |
| `-IppsCertificatePath` | PFX path for Purview. |
| `-IppsCertificatePasswordEnvironmentVariable` | Environment variable name for the Purview PFX password. |
| `-TeamsAppId` | App id for `Connect-MicrosoftTeams`. |
| `-TeamsOrganization` | Tenant id for Teams. Defaults to `-TenantId`. |
| `-TeamsCertificateThumbprint` | Certificate thumbprint for Teams. |
| `-TeamsCertificatePath` | PFX path for Teams. On Linux the certificate object is passed to `-Certificate`. |
| `-TeamsCertificatePasswordEnvironmentVariable` | Environment variable name for the Teams PFX password. |
| `-PnPCertificateThumbprint` | Certificate thumbprint for `Connect-PnPOnline`. |
| `-PnPCertificatePath` | PFX path for PnP. |
| `-PnPCertificatePasswordEnvironmentVariable` | Environment variable name for the PnP PFX password. |
| `-WhatIf` | Shows the report path and does not write the file. Collection still runs. |
| `-Confirm` | Prompts before the report file is written. |

Requires PowerShell 7.0 or later. Optional modules, each adding signals when present: Microsoft Graph PowerShell (session reuse), PnP.PowerShell (SharePoint sites; loaded only in the child process), ExchangeOnlineManagement (mailboxes and Purview), MicrosoftTeams (meeting policy).

## Fields left as "not collected"

Some fields are placeholders. They are `not collected` even when the surrounding section succeeds. A missing permission can also set other fields to `not collected`; those depend on the run and are listed in `PrerequisitesAndGaps`.

| Section | Field | Why it stays "not collected" |
| --- | --- | --- |
| SearchIndex | `RestrictedSearchEnabled` | Not read in this section. `Get-PnPTenant` does not return `RestrictedSharePointSearch`, so the SharePoint and readiness-flag copies stay `not collected` too. |
| SearchIndex | `SearchSchemaCustomization` | No schema read is implemented. |
| SharePointOneDrive | `RestrictedSearchEnabled` | `Get-PnPTenant` does not return `RestrictedSharePointSearch`. |
| ReadinessFlags | `RestrictedSearchEnabled` | Copied from `SharePointOneDrive.RestrictedSearchEnabled`, which stays `not collected`. |
| Apps | `BrowserSignals` | No browser inventory is implemented. |
| Apps | `EndpointSignals` | Device inventory is in `EndpointAppAdvanced`, not here. |
| DataProtectionAdvanced | `eDiscoverySignal` | No eDiscovery read is implemented. |
| DataProtectionAdvanced | `InsiderRiskSignal` | No insider-risk read is implemented. |
| SharePointExposureAdvanced | `UnlabeledContentSignal` | File and label content is not read. |
| TeamsAdvanced | `GuestAccessPolicySignal` | Teams guest policy is not read. |
| TeamsAdvanced | `ExternalAccessPolicySignal` | Teams external-access policy is not read. |
| TeamsAdvanced | `OwnerlessTeamsSignal` | Team owners are not read. |
| SearchSemanticAdvanced | `SharePointIndexabilitySignal` | No indexability read is implemented. |
| EndpointAppAdvanced | `BrowserReadinessSignal` | No browser inventory is implemented. |
| AppGovernanceAdvanced | `StaleGrantSignal` | Grant age is not scored. |
| AppGovernanceAdvanced | `OwnerlessAppSignal` | Service principal owners are not read. |

`SharePointOneDrive.OversharingSignals` link counters (`SampledAnyoneLinkCount`, `SampledOrgWideLinkCount`, `SitesWithAnyoneLinksCount`) are `not collected` unless the PnP site object exposes those properties. Absence is not evidence of low oversharing. The word "sampled" in those property names is historical. It does not mean the site list was sampled. The site list is sampled only with `-IncludeSampling`.

## For reviewers and MSPs

- Run it in a tenant you are allowed to read. The script will not grant consent and will not change settings. Granting the app registration is a separate admin step, done before the script runs.
- Prefer `-ClientId` and the twelve read permissions over the default public client. The default client's `.default` token can include write permissions that were consented earlier. The script will not use them, but the token still holds them.
- App-only is limited only by what you granted on the app registration. `.default` returns all of those application permissions.
- The JSON stays on disk. It is not sent anywhere by this script. Treat it as customer data. Use `-Anonymize` and, if you do not want site URLs at all, `-SiteCountsOnly`.
- OneDrive URLs contain the user name. They are in `SharePointOneDrive.Sites` unless you anonymize or drop site rows.
- No mail, file, or chat content is read. Usage reports and site metadata are.
- `-CoreOnly` skips PIM schedule collection along with the other advanced collectors. The SharePoint settings fallback still runs when PnP did not return a sharing level, and `SharePointTenantSettings.Read.All` is in the customer app list.
- A `-CoreOnly` `OverallScore` is not comparable to a full run. Skipped advanced collectors leave their score inputs `not collected`, and those inputs are omitted from the average. On one tenant a full run scored 42 and a `-CoreOnly` run scored 30.36. Compare scores only between runs with the same collector set: full with full, `-CoreOnly` with `-CoreOnly`, or the same `-IncludeCollector` and `-ExcludeCollector` choices. Use a full run for the baseline and for any score you show a customer. See [Comparing scores](#comparing-scores).
- `-Anonymize` and `-SiteCountsOnly` do not change the score.
- When those twelve permissions are granted, a `not collected` SharePoint settings fallback or PIM schedule is not a missing permission from this list. PIM schedules still need Entra ID P2. Site rows still need PnP.
- `foundational`, `TopRisks`, and `QuickWins` are discussion prompts for the customer meeting. They are not a finding that a previous control was wrong.
- `not collected` means unknown. Do not read it as compliant. `skipped` means the switch turned that collector off.
- Compare `Metadata.ScriptVersion` with this README. Version 1.4 added `-ClientId`, collector switches, and anonymizing. Version 1.5 adds `SharePointTenantSettings.Read.All` and `RoleManagement.Read.Directory` to the customer app list. Version 1.5.1 stops reporting `RoleManagement.Read.Directory` as missing when the two PIM schedule read permissions cover it, and leaves per-field `MissingGraphPermissions` empty unless that field is actually waiting on a Graph consent.

## Tests

Offline tests. They need PowerShell 7 and Pester 5, but no tenant or sign-in.

| File | Tests | Run |
| --- | --- | --- |
| `tests/m365-ai-ready-export.SecureScoreState.Tests.ps1` | 26. Latest-entry selection by `updatedDateTime`, Graph and legacy state names, a reverted control reopening, and the open, addressed, fully achieved, and not applicable counts. | `Invoke-Pester -Path ./tests/m365-ai-ready-export.SecureScoreState.Tests.ps1` |
| `tests/m365-ai-ready-export.Tests.ps1` | 38. Collectors, scoring, sharing, permissions, and output checks. | `pwsh -NoProfile -File ./tests/m365-ai-ready-export.Tests.ps1` |
